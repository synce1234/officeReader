package com.officeviewer.internal.pptx

import com.officeviewer.OfficeReadException
import com.officeviewer.internal.ColorResolver
import com.officeviewer.internal.Colors
import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.Theme
import com.officeviewer.internal.chart.ChartParts
import com.officeviewer.internal.docx.DocxParser
import com.officeviewer.internal.docx.Numbering
import com.officeviewer.internal.xml.XElement
import com.officeviewer.internal.xml.Xml
import com.officeviewer.model.LinkTarget
import com.officeviewer.model.BorderLine
import com.officeviewer.model.Borders
import com.officeviewer.model.Bullet
import com.officeviewer.model.Chart
import com.officeviewer.model.ChartElement
import com.officeviewer.model.Diagram
import com.officeviewer.model.Fill
import com.officeviewer.model.GeomPath
import com.officeviewer.model.Geometry
import com.officeviewer.model.HAlign
import com.officeviewer.model.ImageData
import com.officeviewer.model.LineStyle
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.PathCommand
import com.officeviewer.model.PictureElement
import com.officeviewer.model.Presentation
import com.officeviewer.model.ShapeElement
import com.officeviewer.model.Slide
import com.officeviewer.model.SlideElement
import com.officeviewer.model.SlideOrigin
import com.officeviewer.model.SlideSource
import com.officeviewer.model.SlideTableCell
import com.officeviewer.model.SlideTableRow
import com.officeviewer.model.Spacing
import com.officeviewer.model.TableElement
import com.officeviewer.model.TextBody
import com.officeviewer.model.TextParagraph
import com.officeviewer.model.TextRun
import com.officeviewer.model.Transform
import com.officeviewer.model.VAlign

/** Parses PresentationML (PPTX), resolving placeholders and text styles through layout and master. */
internal class PptxParser(
    private val pkg: OpcPackage,
    private val main: String,
    private val defaultTextPt: Float = 18f,
) {
    private val imageCache = HashMap<String, ImageData?>()

    /** A master or layout: its part, root element and placeholder shapes. */
    private class Template(val part: String, val root: XElement, val placeholders: List<XElement>) {
        val bg: XElement? get() = root.path("cSld", "bg")
        val showMasterSp: Boolean get() = root.attr("showMasterSp") != "0"
    }

    private class MasterInfo(val tpl: Template, val colors: ColorResolver, val theme: Theme) {
        val txStyles: XElement? = tpl.root.child("txStyles")
    }

    /** [index] is the slide's place among the slides shown, [slideNumber] its number among all slides. */
    private class Ctx(val master: MasterInfo, val layout: Template?, val colors: ColorResolver, val slideNumber: Int, val index: Int)

    /** Slides shown, by part name, so links to slides can find them. */
    private val slideIndex = HashMap<String, Int>()

    /** Maps child coordinates to slide coordinates (groups). */
    private class Xf(val sx: Float, val sy: Float, val dx: Float, val dy: Float) {
        fun x(v: Float) = v * sx + dx
        fun y(v: Float) = v * sy + dy
        fun then(inner: Xf) = Xf(inner.sx * sx, inner.sy * sy, inner.dx * sx + dx, inner.dy * sy + dy)

        companion object {
            val IDENTITY = Xf(1f, 1f, 0f, 0f)
        }
    }

    private val masterCache = HashMap<String, MasterInfo>()
    private val layoutCache = HashMap<String, Template>()
    private var defaultTextStyle: XElement? = null
    private var hasTableStyles = false

    /** Slides shown, in order: their part and their number among all slides. */
    private val shown = ArrayList<Pair<String, Int>>()

    fun parse(): Presentation {
        val pres = pkg.xml(main) ?: throw OfficeReadException("Missing $main")
        val sz = pres.child("sldSz")
        val w = sz?.floatAttr("cx") ?: 9144000f
        val h = sz?.floatAttr("cy") ?: 6858000f
        defaultTextStyle = pres.child("defaultTextStyle")
        hasTableStyles = pkg.relByType(main, "/tableStyles") != null
        val slides = ArrayList<Slide>()
        val roots = ArrayList<XElement>()
        shown.clear()
        slideIndex.clear()
        var number = 0
        pres.child("sldIdLst")?.children("sldId")?.forEach { s ->
            val part = pkg.relTarget(main, s.relAttr("id")) ?: return@forEach
            val root = pkg.xml(part) ?: return@forEach
            number++
            if (root.attr("show") == "0") return@forEach
            slideIndex[part.lowercase()] = shown.size
            shown.add(part to number)
            roots.add(root)
        }
        shown.forEachIndexed { i, (part, n) -> slides.add(readSlide(part, roots[i], n, i)) }
        return Presentation(OfficeFormat.PPTX, w, h, slides)
    }

    /** The part of the [index]th slide shown, after [parse]. */
    fun slidePart(index: Int): String? = shown.getOrNull(index)?.first

    /** Reads the [index]th slide shown again, as the package now holds it (see [OpcPackage.setOverlay]). */
    fun slide(index: Int): Slide? {
        val (part, n) = shown.getOrNull(index) ?: return null
        val root = pkg.xml(part) ?: return null
        return readSlide(part, root, n, index)
    }

    private fun placeholdersOf(root: XElement): List<XElement> =
        root.path("cSld", "spTree")?.children?.filter { phOf(it) != null } ?: emptyList()

    private fun master(part: String): MasterInfo = masterCache.getOrPut(part) {
        val root = pkg.xml(part) ?: XElement("", "sldMaster")
        val theme = Theme.parse(pkg.xml(pkg.relByType(part, "/theme")))
        val colors = ColorResolver(theme, ColorResolver.parseClrMap(root.child("clrMap")))
        MasterInfo(Template(part, root, placeholdersOf(root)), colors, theme)
    }

    private fun layout(part: String): Template = layoutCache.getOrPut(part) {
        val root = pkg.xml(part) ?: XElement("", "sldLayout")
        Template(part, root, placeholdersOf(root))
    }

    private fun readSlide(part: String, root: XElement, number: Int, index: Int): Slide {
        val layoutPart = pkg.relByType(part, "/slideLayout")
        val layout = layoutPart?.let { layout(it) }
        val masterPart = layoutPart?.let { pkg.relByType(it, "/slideMaster") }
        val master = master(masterPart ?: "")
        var colors = master.colors
        root.path("clrMapOvr", "overrideClrMapping")?.let { colors = colors.withMap(ColorResolver.parseClrMap(it)) }

        val ctx = Ctx(master, layout, colors, number, index)
        val elements = ArrayList<SlideElement>()
        val showMaster = root.attr("showMasterSp") != "0"
        if (showMaster && layout?.showMasterSp != false) {
            shapes(master.tpl.root.path("cSld", "spTree"), master.tpl.part, ctx, Xf.IDENTITY, elements, true, SlideOrigin.MASTER, null)
        }
        if (showMaster && layout != null) {
            shapes(layout.root.path("cSld", "spTree"), layout.part, ctx, Xf.IDENTITY, elements, true, SlideOrigin.LAYOUT, null)
        }
        shapes(root.path("cSld", "spTree"), part, ctx, Xf.IDENTITY, elements, false, SlideOrigin.SLIDE, emptyList())

        val bg = background(root.path("cSld", "bg"), part, colors)
            ?: layout?.let { background(it.bg, it.part, colors) }
            ?: background(master.tpl.bg, master.tpl.part, colors)
            ?: Fill.Solid(colors.scheme("bg1") ?: Colors.WHITE)
        return Slide(bg, elements, notes(part, ctx))
    }

    /** The text of the body placeholder on the slide's notes page, if it holds any. */
    private fun notes(slidePart: String, ctx: Ctx): TextBody? {
        val part = pkg.relByType(slidePart, "/notesSlide") ?: return null
        val tree = pkg.xml(part)?.path("cSld", "spTree") ?: return null
        val sp = tree.descendants("sp").firstOrNull { phOf(it)?.attr("type") == "body" } ?: return null
        val body = textBody(sp.child("txBody") ?: return null, null, null, null, ctx, null, part = part)
        return body.takeIf { b -> b.paragraphs.any { p -> p.runs.any { it.text.isNotBlank() } } }
    }

    private fun background(bg: XElement?, part: String, colors: ColorResolver): Fill? {
        bg ?: return null
        bg.child("bgPr")?.let { return fill(it, part, colors) }
        bg.child("bgRef")?.let { ref -> return colors.resolve(ref)?.let { Fill.Solid(it) } }
        return null
    }

    // ---------------------------------------------------------------- shapes

    private fun phOf(e: XElement): XElement? {
        val nv = e.children.firstOrNull { it.name.startsWith("nv") } ?: return null
        return nv.child("nvPr")?.child("ph")
    }

    private fun isHidden(e: XElement): Boolean {
        val nv = e.children.firstOrNull { it.name.startsWith("nv") } ?: return false
        return nv.child("cNvPr")?.attr("hidden").let { it == "1" || it == "true" }
    }

    private fun findPlaceholder(list: List<XElement>, ph: XElement, byIdx: Boolean): XElement? {
        val type = ph.attr("type") ?: "body"
        val idx = ph.attr("idx")
        if (byIdx && idx != null) {
            list.firstOrNull { phOf(it)?.attr("idx") == idx }?.let { return it }
        }
        fun norm(t: String) = when (t) {
            "ctrTitle" -> "title"
            "subTitle", "obj" -> "body"
            else -> t
        }
        list.firstOrNull { (phOf(it)?.attr("type") ?: "body") == type }?.let { return it }
        return list.firstOrNull { norm(phOf(it)?.attr("type") ?: "body") == norm(type) }
    }

    /**
     * Reads the shapes of [tree]. [origin] says which part drew them; [path] is the tree's place in
     * the slide's own shape tree (see [SlideSource]), null when the shapes cannot be edited.
     */
    private fun shapes(
        tree: XElement?,
        part: String,
        ctx: Ctx,
        xf: Xf,
        out: MutableList<SlideElement>,
        skipPlaceholders: Boolean,
        origin: SlideOrigin,
        path: List<Int>?,
    ) {
        tree ?: return
        tree.children.forEachIndexed { i, e ->
            if (isHidden(e)) return@forEachIndexed
            if (skipPlaceholders && phOf(e) != null) return@forEachIndexed
            val here = path?.plus(i)
            when (e.name) {
                "sp" -> addShape(e, part, ctx, xf, out, SlideSource(origin, here))
                "cxnSp" -> addShape(e, part, ctx, xf, out, SlideSource(origin, here))
                "pic" -> picture(e, part, ctx, xf)?.let { out.add(it.also { p -> p.source = SlideSource(origin, here) }) }
                "grpSp" -> shapes(e, part, ctx, xf.then(groupXf(e.path("grpSpPr", "xfrm"))), out, skipPlaceholders, origin, here)
                "graphicFrame" -> graphicFrame(e, part, ctx, xf, out, SlideSource(origin, here))
            }
        }
    }

    private fun groupXf(g: XElement?): Xf {
        g ?: return Xf.IDENTITY
        val off = g.child("off")
        val ext = g.child("ext")
        val chOff = g.child("chOff")
        val chExt = g.child("chExt")
        val cw = chExt?.floatAttr("cx")?.takeIf { it != 0f } ?: ext?.floatAttr("cx")?.takeIf { it != 0f } ?: 1f
        val ch = chExt?.floatAttr("cy")?.takeIf { it != 0f } ?: ext?.floatAttr("cy")?.takeIf { it != 0f } ?: 1f
        val sx = (ext?.floatAttr("cx") ?: cw) / cw
        val sy = (ext?.floatAttr("cy") ?: ch) / ch
        return Xf(
            sx, sy,
            (off?.floatAttr("x") ?: 0f) - (chOff?.floatAttr("x") ?: 0f) * sx,
            (off?.floatAttr("y") ?: 0f) - (chOff?.floatAttr("y") ?: 0f) * sy,
        )
    }

    private fun transform(xfrm: XElement?, xf: Xf): Transform? {
        xfrm ?: return null
        val off = xfrm.child("off") ?: return null
        val ext = xfrm.child("ext") ?: return null
        return Transform(
            x = xf.x(off.floatAttr("x") ?: 0f),
            y = xf.y(off.floatAttr("y") ?: 0f),
            w = (ext.floatAttr("cx") ?: 0f) * xf.sx,
            h = (ext.floatAttr("cy") ?: 0f) * xf.sy,
            rotation = (xfrm.floatAttr("rot") ?: 0f) / 60000f,
            flipH = xfrm.attr("flipH") == "1",
            flipV = xfrm.attr("flipV") == "1",
        )
    }

    /** The layout and master placeholder shapes this shape inherits from. */
    private fun inherited(e: XElement, ctx: Ctx): Pair<XElement?, XElement?> {
        val ph = phOf(e) ?: return null to null
        val lay = ctx.layout?.let { findPlaceholder(it.placeholders, ph, true) }
        val masterPh = lay?.let { phOf(it) } ?: ph
        val mas = findPlaceholder(ctx.master.tpl.placeholders, masterPh, false)
        return lay to mas
    }

    private fun hasFill(spPr: XElement?) = spPr?.children?.any { it.name in FILL_NAMES } == true

    private fun addShape(e: XElement, part: String, ctx: Ctx, xf: Xf, out: MutableList<SlideElement>, source: SlideSource) {
        val (lay, mas) = inherited(e, ctx)
        val spPr = e.child("spPr")
        val xfrm = spPr?.child("xfrm") ?: lay?.path("spPr", "xfrm") ?: mas?.path("spPr", "xfrm")
        val t = transform(xfrm, xf) ?: return
        val style = e.child("style")
        val colors = ctx.colors
        val fill = when {
            hasFill(spPr) -> fill(spPr!!, part, colors)
            hasFill(lay?.child("spPr")) -> fill(lay!!.child("spPr")!!, ctx.layout!!.part, colors)
            hasFill(mas?.child("spPr")) -> fill(mas!!.child("spPr")!!, ctx.master.tpl.part, colors)
            else -> styleFill(style, colors)
        }
        val line = lineOf(spPr?.child("ln") ?: lay?.path("spPr", "ln") ?: mas?.path("spPr", "ln"), style, colors)
        val geometry = geometry(spPr) ?: geometry(lay?.child("spPr")) ?: Geometry()
        val text = e.child("txBody")?.let { textBody(it, e, lay, mas, ctx, style, part = part) }
        // SmartArt shapes may place and rotate text independently via dsp:txXfrm.
        val txT = e.child("txXfrm")?.let { transform(it, xf) }
        if (txT != null && text != null) {
            out.add(ShapeElement(t, geometry, fill, line, null).also { it.source = source })
            out.add(ShapeElement(txT.copy(rotation = t.rotation + txT.rotation), Geometry(), null, null, text).also { it.source = source })
        } else {
            out.add(ShapeElement(t, geometry, fill, line, text).also { it.source = source })
        }
    }

    /** A shape in a Word document, without the text that [source] has for it. */
    class WordShape(val element: SlideElement, val source: XElement)

    /** Adds what [e] draws to [out]; [frame] is where it is when it does not say. */
    private fun wordShape(e: XElement, part: String, ctx: Ctx, xf: Xf, frame: Transform?, out: MutableList<WordShape>) {
        if (isHidden(e) || e.child("cNvPr")?.attr("hidden").let { it == "1" || it == "true" }) return
        when (e.name) {
            "wsp", "sp", "cxnSp" -> {
                val spPr = e.child("spPr")
                val style = e.child("style")
                val t = transform(spPr?.child("xfrm"), xf) ?: frame ?: return
                val fill = if (hasFill(spPr)) fill(spPr!!, part, ctx.colors) else styleFill(style, ctx.colors)
                out.add(WordShape(ShapeElement(t, geometry(spPr) ?: Geometry(), fill, lineOf(spPr?.child("ln"), style, ctx.colors), null), e))
            }
            "pic" -> picture(e, part, ctx, xf)?.let { out.add(WordShape(it, e)) }
            "wgp", "grpSp" -> {
                val xfrm = e.child("grpSpPr")?.child("xfrm")
                val group = transform(xfrm, xf)
                val inner = ArrayList<WordShape>()
                for (c in e.children) wordShape(c, part, ctx, xf.then(groupXf(xfrm)), null, inner)
                out.addAll(if (group == null) inner else inner.map { WordShape(it.element.turnedWith(group), it.source) })
            }
            "wpc" -> for (c in e.children) wordShape(c, part, ctx, xf, null, out)
        }
    }

    /** This element of a group that is itself turned or mirrored, as [group] says. */
    private fun SlideElement.turnedWith(group: Transform): SlideElement {
        if (group.rotation == 0f && !group.flipH && !group.flipV) return this
        val moved = xf.turnedWith(group)
        return when (this) {
            is ShapeElement -> ShapeElement(moved, geometry, fill, line, text)
            is PictureElement -> PictureElement(moved, image, cropLeft, cropTop, cropRight, cropBottom, line, geometry)
            is TableElement, is ChartElement -> this
        }
    }

    private fun picture(e: XElement, part: String, ctx: Ctx, xf: Xf): PictureElement? {
        val (lay, mas) = inherited(e, ctx)
        val spPr = e.child("spPr")
        val xfrm = spPr?.child("xfrm") ?: lay?.path("spPr", "xfrm") ?: mas?.path("spPr", "xfrm")
        val t = transform(xfrm, xf) ?: return null
        val blipFill = e.child("blipFill") ?: return null
        val img = image(part, blipFill.child("blip")?.relAttr("embed")) ?: return null
        val src = blipFill.child("srcRect")
        fun crop(n: String) = (src?.floatAttr(n) ?: 0f) / 100000f
        return PictureElement(
            xf = t,
            image = img,
            cropLeft = crop("l"),
            cropTop = crop("t"),
            cropRight = crop("r"),
            cropBottom = crop("b"),
            line = lineOf(spPr?.child("ln"), e.child("style"), ctx.colors),
            geometry = geometry(spPr) ?: Geometry(),
        )
    }

    private fun image(part: String, id: String?): ImageData? {
        val target = pkg.relTarget(part, id) ?: return null
        return imageCache.getOrPut(target) {
            pkg.bytes(target)?.let { ImageData(it, target.substringAfterLast('.', "").lowercase()) }
        }
    }

    // ---------------------------------------------------------------- graphic frames (tables, SmartArt, OLE)

    private fun graphicFrame(e: XElement, part: String, ctx: Ctx, xf: Xf, out: MutableList<SlideElement>, source: SlideSource) {
        val t = transform(e.child("xfrm"), xf) ?: return
        val data = e.path("graphic", "graphicData") ?: return
        val uri = data.attr("uri") ?: ""
        when {
            uri.endsWith("/table") -> data.child("tbl")?.let { out.add(table(it, t, part, ctx).also { tb -> tb.source = source }) }
            uri.endsWith("/diagram") -> smartArt(data, part, ctx, t, out, source.path)
            uri.endsWith("/chart") || uri.endsWith("/chartex") -> {
                val chart = ChartParts.read(pkg, pkg.relTarget(part, data.child("chart")?.relAttr("id")), ctx.colors, slides = true)
                // Office's own picture of a chart is better than only the name of its kind.
                val saved = if (chart != null && !ChartParts.isUnsupported(chart)) null
                else image(part, e.child(Xml.CHART_FALLBACK)?.descendants("blip")?.firstOrNull()?.relAttr("embed"))
                if (saved != null) out.add(PictureElement(t, saved).also { it.source = source })
                else chart?.let { out.add(ChartElement(t, it).also { c -> c.source = source }) }
            }
            else -> data.descendants("pic").firstOrNull()?.let { pic ->
                // OLE objects carry a preview picture.
                image(part, pic.descendants("blip").firstOrNull()?.relAttr("embed"))?.let {
                    out.add(PictureElement(t, it).also { p -> p.source = source })
                }
            }
        }
    }

    /** A SmartArt's shapes; [path] is its graphic frame's place in the slide's shape tree, if it is there. */
    private fun smartArt(data: XElement, part: String, ctx: Ctx, frame: Transform, out: MutableList<SlideElement>, path: List<Int>?) {
        val relIds = data.child("relIds") ?: return
        readSmartArt(relIds, part, ctx, frame, out, path)
    }

    private fun readSmartArt(
        relIds: XElement,
        part: String,
        ctx: Ctx,
        frame: Transform,
        out: MutableList<SlideElement>,
        path: List<Int>? = null,
    ) {
        val dm = pkg.relTarget(part, relIds.relAttr("dm"))
        val drawingRelId = dm?.let { pkg.xml(it) }?.descendants("dataModelExt")?.firstOrNull()?.attr("relId")
        val drawingPart = pkg.relTarget(part, drawingRelId)
            ?: dm?.let { pkg.relTarget(it, drawingRelId) }
            ?: pkg.rels(part).values.firstOrNull { it.type.endsWith("/diagramDrawing") }?.target
            ?: return
        val tree = pkg.xml(drawingPart)?.descendants("spTree")?.firstOrNull() ?: return
        val before = out.size
        shapes(tree, drawingPart, ctx, Xf(1f, 1f, frame.x, frame.y), out, false, SlideOrigin.SMARTART, null)
        // Its shapes move with the frame: they carry the frame's path.
        if (path != null) {
            val source = SlideSource(SlideOrigin.SMARTART, path)
            for (k in before until out.size) {
                when (val el = out[k]) {
                    is ShapeElement -> el.source = source
                    is PictureElement -> el.source = source
                    is TableElement -> el.source = source
                    is ChartElement -> el.source = source
                }
            }
        }
    }

    private fun table(tbl: XElement, t: Transform, part: String, ctx: Ctx): TableElement {
        val colors = ctx.colors
        val tblPr = tbl.child("tblPr")
        val firstRow = tblPr?.attr("firstRow") == "1"
        val bandRow = tblPr?.attr("bandRow") == "1"
        val styleId = tblPr?.child("tableStyleId")?.text?.trim()
        val noStyle = styleId == NO_STYLE_GRID || styleId == NO_STYLE_NO_GRID || (styleId == null && !hasTableStyles)
        val accent = colors.scheme("accent1") ?: 0xFF4472C4.toInt()
        val light = colors.scheme("lt1") ?: Colors.WHITE
        val dark = colors.scheme("dk1") ?: Colors.BLACK
        val widths = tbl.child("tblGrid")?.children("gridCol")?.map { it.floatAttr("w") ?: 0f } ?: emptyList()
        val rows = tbl.children("tr").mapIndexed { ri, tr ->
            val isHeader = firstRow && ri == 0
            val band = bandRow && !isHeader && ((ri - if (firstRow) 1 else 0) % 2 == 0)
            // Without an explicit fill, imitate PowerPoint's default "Medium Style 2 - Accent 1".
            val defFill = when {
                noStyle -> null
                isHeader -> accent
                band -> Colors.mix(accent, Colors.WHITE, 0.4f)
                else -> Colors.mix(accent, Colors.WHITE, 0.2f)
            }
            val cells = tr.children("tc").map { tc ->
                val tcPr = tc.child("tcPr")
                fun ln(name: String): BorderLine? {
                    val l = tcPr?.child(name)
                    if (l == null) {
                        return when {
                            styleId == NO_STYLE_GRID -> BorderLine(1f, dark)
                            noStyle -> null
                            else -> BorderLine(1f, light)
                        }
                    }
                    if (l.child("noFill") != null) return null
                    val c = colors.resolve(l.child("solidFill")) ?: return null
                    return BorderLine((l.floatAttr("w") ?: 12700f) / 12700f, c)
                }
                val headerStyled = isHeader && !noStyle
                val body = tc.child("txBody")?.let {
                    textBody(it, null, null, null, ctx, null, if (headerStyled) light else dark, headerStyled, part)
                }
                val text = TextBody(
                    body?.paragraphs ?: emptyList(),
                    insetLeft = tcPr?.floatAttr("marL") ?: 91440f,
                    insetRight = tcPr?.floatAttr("marR") ?: 91440f,
                    insetTop = tcPr?.floatAttr("marT") ?: 45720f,
                    insetBottom = tcPr?.floatAttr("marB") ?: 45720f,
                    anchor = when (tcPr?.attr("anchor")) {
                        "ctr" -> VAlign.CENTER
                        "b" -> VAlign.BOTTOM
                        else -> VAlign.TOP
                    },
                )
                val fill = when {
                    tcPr?.child("noFill") != null -> null
                    hasFill(tcPr) -> fill(tcPr!!, part, colors)
                    else -> defFill?.let { Fill.Solid(it) }
                }
                SlideTableCell(
                    text = text,
                    fill = fill,
                    borders = Borders(ln("lnT"), ln("lnL"), ln("lnB"), ln("lnR")),
                    gridSpan = tc.intAttr("gridSpan") ?: 1,
                    rowSpan = tc.intAttr("rowSpan") ?: 1,
                    merged = tc.attr("hMerge") == "1" || tc.attr("vMerge") == "1",
                )
            }
            SlideTableRow(tr.floatAttr("h") ?: 370840f, cells)
        }
        return TableElement(t, widths, rows)
    }

    // ---------------------------------------------------------------- fills, lines, geometry

    /** The first fill child (noFill, solidFill, gradFill, blipFill, pattFill) of [container]. */
    private fun fill(container: XElement, part: String, colors: ColorResolver): Fill? {
        for (c in container.children) {
            when (c.name) {
                "noFill" -> return null
                "solidFill" -> return colors.resolve(c)?.let { Fill.Solid(it) }
                "gradFill" -> {
                    val stops = c.child("gsLst")?.children("gs")?.mapNotNull { gs ->
                        val col = colors.resolve(gs) ?: return@mapNotNull null
                        ((gs.floatAttr("pos") ?: 0f) / 100000f) to col
                    }?.sortedBy { it.first } ?: emptyList()
                    if (stops.isEmpty()) return null
                    if (stops.size == 1) return Fill.Solid(stops[0].second)
                    val angle = (c.child("lin")?.floatAttr("ang") ?: 5400000f) / 60000f
                    return Fill.Gradient(stops, angle, c.child("path") != null)
                }
                "blipFill" -> return image(part, c.child("blip")?.relAttr("embed"))?.let { Fill.Picture(it) }
                "pattFill" -> return colors.resolve(c.child("fgClr"))?.let { Fill.Solid(it) }
            }
        }
        return null
    }

    private fun styleFill(style: XElement?, colors: ColorResolver): Fill? {
        val ref = style?.child("fillRef") ?: return null
        if ((ref.intAttr("idx") ?: 0) == 0) return null
        return colors.resolve(ref)?.let { Fill.Solid(it) }
    }

    private fun lineOf(ln: XElement?, style: XElement?, colors: ColorResolver): LineStyle? {
        val ref = style?.child("lnRef")
        val refIdx = ref?.intAttr("idx") ?: 0
        val refColor = if (refIdx > 0) colors.resolve(ref) else null
        if (ln != null) {
            if (ln.child("noFill") != null) return null
            val color = colors.resolve(ln.child("solidFill"))
                ?: ln.child("gradFill")?.let { colors.resolve(it.child("gsLst")?.children("gs")?.firstOrNull()) }
                ?: refColor
                ?: return null
            val dash = ln.child("prstDash")?.attr("val")
            return LineStyle(
                widthEmu = ln.floatAttr("w") ?: (if (refIdx > 0) 6350f * refIdx else 9525f),
                color = color,
                dashed = dash != null && dash != "solid",
                headArrow = ln.child("headEnd")?.attr("type").let { it != null && it != "none" },
                tailArrow = ln.child("tailEnd")?.attr("type").let { it != null && it != "none" },
            )
        }
        return refColor?.let { LineStyle(6350f * refIdx, it) }
    }

    private fun geometry(spPr: XElement?): Geometry? {
        spPr ?: return null
        spPr.child("prstGeom")?.let { pg ->
            val adj = HashMap<String, Float>()
            pg.child("avLst")?.children("gd")?.forEach { gd ->
                val f = gd.attr("fmla") ?: return@forEach
                if (f.startsWith("val ")) f.substring(4).trim().toFloatOrNull()?.let { adj[gd.attr("name") ?: ""] = it }
            }
            return Geometry(pg.attr("prst") ?: "rect", adj)
        }
        val cg = spPr.child("custGeom") ?: return null
        val paths = cg.child("pathLst")?.children("path")?.map { p ->
            fun num(e: XElement?, a: String) = e?.attr(a)?.toFloatOrNull() ?: 0f
            val cmds = ArrayList<PathCommand>()
            for (c in p.children) {
                val pts = c.children("pt")
                when (c.name) {
                    "moveTo" -> pts.firstOrNull()?.let { cmds.add(PathCommand.MoveTo(num(it, "x"), num(it, "y"))) }
                    "lnTo" -> pts.firstOrNull()?.let { cmds.add(PathCommand.LineTo(num(it, "x"), num(it, "y"))) }
                    "cubicBezTo" -> if (pts.size >= 3) {
                        cmds.add(
                            PathCommand.CubicTo(
                                num(pts[0], "x"), num(pts[0], "y"), num(pts[1], "x"), num(pts[1], "y"),
                                num(pts[2], "x"), num(pts[2], "y"),
                            ),
                        )
                    }
                    "quadBezTo" -> if (pts.size >= 2) {
                        cmds.add(PathCommand.QuadTo(num(pts[0], "x"), num(pts[0], "y"), num(pts[1], "x"), num(pts[1], "y")))
                    }
                    "arcTo" -> cmds.add(
                        PathCommand.ArcTo(num(c, "wR"), num(c, "hR"), num(c, "stAng") / 60000f, num(c, "swAng") / 60000f),
                    )
                    "close" -> cmds.add(PathCommand.Close)
                }
            }
            GeomPath(
                w = p.floatAttr("w") ?: 0f,
                h = p.floatAttr("h") ?: 0f,
                commands = cmds,
                filled = p.attr("fill") != "none",
                stroked = p.attr("stroke") != "0" && p.attr("stroke") != "false",
            )
        } ?: emptyList()
        return Geometry("custom", emptyMap(), paths)
    }

    // ---------------------------------------------------------------- text

    /** Paragraph-level and run-level properties merged along the inheritance chain. */
    private class Lvl {
        var marL: Float? = null
        var indent: Float? = null
        var algn: HAlign? = null
        var spcBef: Spacing? = null
        var spcAft: Spacing? = null
        var lnSpc: Spacing? = null
        var bullet: String? = null // "none", "char" or "auto"
        var buChar: String? = null
        var buAuto: String? = null
        var buStart: Int = 1
        var buFont: String? = null
        var buClr: Int? = null
        var buSz: Float? = null
        var sz: Float? = null
        var b: Boolean? = null
        var i: Boolean? = null
        var u: Boolean? = null
        var strike: Boolean? = null
        var color: Int? = null
        var font: String? = null
        var baseline: Float? = null
        var caps: Boolean? = null
        var highlight: Int? = null
        /** A hyperlink: its relationship id and its action, such as ppaction://hlinksldjump. */
        var linkId: String? = null
        var linkAction: String? = null

        fun copy(): Lvl = Lvl().also {
            it.marL = marL; it.indent = indent; it.algn = algn; it.spcBef = spcBef; it.spcAft = spcAft
            it.lnSpc = lnSpc; it.bullet = bullet; it.buChar = buChar; it.buAuto = buAuto; it.buStart = buStart
            it.buFont = buFont; it.buClr = buClr; it.buSz = buSz; it.sz = sz; it.b = b; it.i = i; it.u = u
            it.strike = strike; it.color = color; it.font = font; it.baseline = baseline; it.caps = caps
            it.highlight = highlight; it.linkId = linkId; it.linkAction = linkAction
        }
    }

    private fun spacing(e: XElement?): Spacing? {
        e ?: return null
        e.child("spcPct")?.let { return Spacing(percent = ColorResolver.pct(it.attr("val")) / 100000f) }
        e.child("spcPts")?.let { return Spacing(points = (it.floatAttr("val") ?: 0f) / 100f) }
        return null
    }

    private fun applyPPr(l: Lvl, p: XElement?, colors: ColorResolver, theme: Theme) {
        p ?: return
        p.floatAttr("marL")?.let { l.marL = it }
        p.floatAttr("indent")?.let { l.indent = it }
        p.attr("algn")?.let {
            l.algn = when (it) {
                "ctr" -> HAlign.CENTER
                "r" -> HAlign.RIGHT
                "just", "dist", "justLow", "thaiDist" -> HAlign.JUSTIFY
                else -> HAlign.LEFT
            }
        }
        for (c in p.children) {
            when (c.name) {
                "spcBef" -> l.spcBef = spacing(c)
                "spcAft" -> l.spcAft = spacing(c)
                "lnSpc" -> l.lnSpc = spacing(c)
                "buNone" -> l.bullet = "none"
                "buChar" -> { l.bullet = "char"; l.buChar = c.attr("char") }
                "buAutoNum" -> { l.bullet = "auto"; l.buAuto = c.attr("type"); l.buStart = c.intAttr("startAt") ?: 1 }
                "buFont" -> l.buFont = c.attr("typeface")
                "buFontTx" -> l.buFont = null
                "buClr" -> l.buClr = colors.resolve(c)
                "buClrTx" -> l.buClr = null
                "buSzPct" -> l.buSz = ColorResolver.pct(c.attr("val")) / 100000f
                "buSzTx" -> l.buSz = null
                "defRPr" -> applyRPr(l, c, colors, theme)
            }
        }
    }

    private fun applyRPr(l: Lvl, r: XElement?, colors: ColorResolver, theme: Theme) {
        r ?: return
        r.floatAttr("sz")?.let { l.sz = it / 100f }
        r.attr("b")?.let { l.b = it == "1" || it == "true" }
        r.attr("i")?.let { l.i = it == "1" || it == "true" }
        r.attr("u")?.let { l.u = it != "none" }
        r.attr("strike")?.let { l.strike = it != "noStrike" }
        r.attr("cap")?.let { l.caps = it == "all" }
        r.floatAttr("baseline")?.let { l.baseline = it / 100000f }
        for (c in r.children) {
            when (c.name) {
                "solidFill" -> colors.resolve(c)?.let { l.color = it }
                "gradFill" -> colors.resolve(c.child("gsLst")?.children("gs")?.firstOrNull())?.let { l.color = it }
                "latin" -> c.attr("typeface")?.let { l.font = fontName(it, theme) }
                "highlight" -> l.highlight = colors.resolve(c)
                "hlinkClick" -> {
                    l.linkId = c.relAttr("id")
                    l.linkAction = c.attr("action")
                    l.u = true
                    colors.scheme("hlink")?.let { l.color = it }
                }
            }
        }
    }

    private fun fontName(t: String, theme: Theme): String? = when {
        t.startsWith("+mj") -> theme.majorFont
        t.startsWith("+mn") -> theme.minorFont
        else -> t
    }

    private fun textBody(
        txBody: XElement,
        shape: XElement?,
        lay: XElement?,
        mas: XElement?,
        ctx: Ctx,
        style: XElement?,
        defaultColor: Int? = null,
        defaultBold: Boolean = false,
        /** The part the text is in; hyperlinks resolve against its relationships. */
        part: String? = null,
    ): TextBody {
        val colors = ctx.colors
        val theme = ctx.master.theme
        val ph = shape?.let { phOf(it) }
        val masterStyle = when (if (ph != null) ph.attr("type") ?: "body" else null) {
            null -> ctx.master.txStyles?.child("otherStyle")
            "title", "ctrTitle" -> ctx.master.txStyles?.child("titleStyle")
            "body", "subTitle", "obj" -> ctx.master.txStyles?.child("bodyStyle")
            else -> ctx.master.txStyles?.child("otherStyle")
        }
        // Lowest to highest priority; the shape style's font color sits between the two groups.
        val baseChain = listOfNotNull(defaultTextStyle, masterStyle)
        val topChain = listOfNotNull(mas?.path("txBody", "lstStyle"), lay?.path("txBody", "lstStyle"), txBody.child("lstStyle"))

        val bodyPrs = listOfNotNull(mas?.path("txBody", "bodyPr"), lay?.path("txBody", "bodyPr"), txBody.child("bodyPr"))
        fun bp(a: String): String? = bodyPrs.lastOrNull { it.attr(a) != null }?.attr(a)
        val autofit = txBody.child("bodyPr")?.child("normAutofit")
        val fontScale = autofit?.attr("fontScale")?.let { ColorResolver.pct(it) / 100000f } ?: 1f
        val lnRed = autofit?.attr("lnSpcReduction")?.let { ColorResolver.pct(it) / 100000f } ?: 0f
        val styleColor = style?.child("fontRef")?.let { colors.resolve(it) }

        val counters = IntArray(9)
        val autoActive = BooleanArray(9)
        val paragraphs = txBody.children("p").map { p ->
            val pPr = p.child("pPr")
            val level = (pPr?.intAttr("lvl") ?: 0).coerceIn(0, 8)
            val l = Lvl()
            for (list in baseChain) applyPPr(l, list.child("lvl${level + 1}pPr"), colors, theme)
            (styleColor ?: defaultColor)?.let { l.color = it }
            if (defaultBold) l.b = true
            for (list in topChain) applyPPr(l, list.child("lvl${level + 1}pPr"), colors, theme)
            applyPPr(l, pPr, colors, theme)

            val runs = ArrayList<TextRun>()
            for (c in p.children) {
                when (c.name) {
                    "r", "fld" -> {
                        val rl = l.copy()
                        applyRPr(rl, c.child("rPr"), colors, theme)
                        var text = c.child("t")?.text ?: ""
                        if (c.name == "fld" && c.attr("type") == "slidenum") text = ctx.slideNumber.toString()
                        if (rl.caps == true) text = text.uppercase()
                        runs.add(run(text, rl, fontScale, colors, theme).let { r -> link(rl, part, ctx)?.let { r.copy(link = it) } ?: r })
                    }
                    "br" -> {
                        val rl = l.copy()
                        applyRPr(rl, c.child("rPr"), colors, theme)
                        runs.add(run("\n", rl, fontScale, colors, theme))
                    }
                }
            }
            val endL = l.copy()
            applyRPr(endL, p.child("endParaRPr"), colors, theme)

            // Bullets are not drawn for empty paragraphs.
            val hasText = runs.any { it.text.isNotBlank() }
            if (l.bullet == "auto" && hasText) {
                if (!autoActive[level]) {
                    counters[level] = l.buStart
                    autoActive[level] = true
                } else {
                    counters[level]++
                }
            } else if (hasText) {
                autoActive[level] = false
            }
            for (k in level + 1 until 9) autoActive[k] = false
            var bullet: Bullet? = null
            if (hasText) {
                val firstColor = runs.firstOrNull()?.color
                when (l.bullet) {
                    "char" -> l.buChar?.let { ch ->
                        val symbolFont = l.buFont?.let { it.contains("Wingdings", true) || it == "Symbol" } == true
                        val text = if (symbolFont) ch.map { DocxParser.symbolChar(0xF000 + it.code) }.joinToString("") else ch
                        bullet = Bullet(text, l.buClr ?: firstColor, l.buSz ?: 1f, if (symbolFont) null else l.buFont)
                    }
                    "auto" -> bullet = Bullet(autoNumber(l.buAuto, counters[level]), l.buClr ?: firstColor, l.buSz ?: 1f)
                }
            }
            TextParagraph(
                runs = runs,
                align = l.algn ?: HAlign.LEFT,
                marginLeftEmu = l.marL ?: 0f,
                indentEmu = l.indent ?: 0f,
                spaceBefore = l.spcBef,
                spaceAfter = l.spcAft,
                lineSpacing = l.lnSpc,
                bullet = bullet,
                endSizePt = (endL.sz ?: defaultTextPt) * fontScale,
            )
        }
        fun ins(a: String, def: Float) = bp(a)?.toFloatOrNull() ?: def
        return TextBody(
            paragraphs = paragraphs,
            insetLeft = ins("lIns", 91440f),
            insetTop = ins("tIns", 45720f),
            insetRight = ins("rIns", 91440f),
            insetBottom = ins("bIns", 45720f),
            anchor = when (bp("anchor")) {
                "ctr" -> VAlign.CENTER
                "b" -> VAlign.BOTTOM
                else -> VAlign.TOP
            },
            wrap = bp("wrap") != "none",
            fontScale = fontScale,
            lineSpaceReduction = lnRed,
        )
    }

    /** Where a run's hyperlink goes: another slide, or an address outside the presentation. */
    private fun link(l: Lvl, part: String?, ctx: Ctx): LinkTarget? {
        val action = l.linkAction.orEmpty()
        val rel = if (part != null && !l.linkId.isNullOrEmpty()) pkg.rels(part)[l.linkId] else null
        return when {
            action.startsWith("ppaction://hlinkshowjump") -> {
                val jump = action.substringAfter("jump=", "").substringBefore('&').lowercase()
                val last = slideIndex.size - 1
                when (jump) {
                    "nextslide" -> ctx.index + 1
                    "previousslide" -> ctx.index - 1
                    "firstslide" -> 0
                    "lastslide" -> last
                    else -> null
                }?.takeIf { it in 0..last }?.let { LinkTarget.Slide(it) }
            }
            action.startsWith("ppaction://hlinksldjump") ->
                rel?.target?.let { slideIndex[it.lowercase()] }?.let { LinkTarget.Slide(it) }
            action.isNotEmpty() && !action.startsWith("ppaction://hlinkfile") -> null // macros, programs, sounds
            rel != null && rel.target.isNotBlank() -> LinkTarget.Url(rel.target)
            else -> null
        }
    }

    private fun run(text: String, l: Lvl, fontScale: Float, colors: ColorResolver, theme: Theme) = TextRun(
        text = text,
        sizePt = (l.sz ?: defaultTextPt) * fontScale,
        bold = l.b ?: false,
        italic = l.i ?: false,
        underline = l.u ?: false,
        strike = l.strike ?: false,
        color = l.color ?: colors.scheme("tx1") ?: Colors.BLACK,
        font = l.font ?: theme.minorFont,
        baseline = l.baseline ?: 0f,
        highlight = l.highlight,
    )

    private fun autoNumber(type: String?, n: Int): String {
        val t = type ?: "arabicPeriod"
        val body = when {
            t.startsWith("romanUc") -> Numbering.roman(n)
            t.startsWith("romanLc") -> Numbering.roman(n).lowercase()
            t.startsWith("alphaUc") -> Numbering.letter(n)
            t.startsWith("alphaLc") -> Numbering.letter(n).lowercase()
            else -> n.toString()
        }
        return when {
            t.endsWith("ParenBoth") -> "($body)"
            t.endsWith("ParenR") -> "$body)"
            t.endsWith("Period") -> "$body."
            t.endsWith("Minus") -> "- $body -"
            else -> body
        }
    }

    companion object {
        private val FILL_NAMES = setOf("noFill", "solidFill", "gradFill", "blipFill", "pattFill")
        private const val NO_STYLE_GRID = "{5940675A-B579-460E-94D1-54222C63F5DA}"
        private const val NO_STYLE_NO_GRID = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"

        /** The color text in shape [e] has where it says none; null when the shape does not say either. */
        fun textColor(e: XElement, theme: Theme): Int? = e.child("style")?.child("fontRef")?.let { ColorResolver(theme).resolve(it) }

        /**
         * Reads the shapes of a Word document in [root], a shape (wsp), a group (wgp) or a canvas (wpc) that fills a frame of
         * [widthEmu] by [heightEmu]. Their text is Word's, so it is left to the caller: [WordShape.source] is where it is.
         */
        fun wordShapes(pkg: OpcPackage, part: String, root: XElement, theme: Theme, widthEmu: Float, heightEmu: Float): List<WordShape> {
            val parser = PptxParser(pkg, part, defaultTextPt = 11f)
            val colors = ColorResolver(theme)
            val ctx = Ctx(MasterInfo(Template(part, XElement("", "sldMaster"), emptyList()), colors, theme), null, colors, 1, 0)
            val out = ArrayList<WordShape>()
            parser.wordShape(root, part, ctx, Xf.IDENTITY, Transform(0f, 0f, widthEmu, heightEmu), out)
            return out
        }

        /**
         * Reads a SmartArt diagram (from Office's precomputed diagrams/drawing*.xml) for Word or Excel,
         * its shapes placed from ([x], [y]).
         * Returns null when the file carries no drawing part or has no shapes.
         */
        fun parseDiagram(
            pkg: OpcPackage,
            part: String,
            relIds: XElement,
            theme: Theme,
            widthEmu: Float,
            heightEmu: Float,
            clrMap: Map<String, String> = ColorResolver.DEFAULT_MAP,
            x: Float = 0f,
            y: Float = 0f,
        ): Diagram? = runCatching {
            val parser = PptxParser(pkg, part, defaultTextPt = 11f)
            val colors = ColorResolver(theme, clrMap)
            val master = MasterInfo(Template(part, XElement("", "sldMaster"), emptyList()), colors, theme)
            val ctx = Ctx(master, null, colors, 1, 0)
            val elements = ArrayList<SlideElement>()
            parser.readSmartArt(relIds, part, ctx, Transform(x, y, widthEmu, heightEmu), elements)
            if (elements.isEmpty()) return null
            val maxX = elements.maxOf { it.xf.x + it.xf.w }
            val maxY = elements.maxOf { it.xf.y + it.xf.h }
            val w = if (widthEmu > 0f) widthEmu else maxX.coerceAtLeast(1f)
            val h = if (heightEmu > 0f) heightEmu else maxY.coerceAtLeast(1f)
            Diagram(w, h, elements)
        }.getOrNull()
    }
}
