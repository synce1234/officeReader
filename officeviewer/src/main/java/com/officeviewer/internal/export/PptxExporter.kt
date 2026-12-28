package com.officeviewer.internal.export

import com.officeviewer.internal.export.PackageWriter.Companion.esc
import com.officeviewer.internal.export.PackageWriter.Companion.hex
import com.officeviewer.internal.pptx.PptxEditSession
import com.officeviewer.internal.vba.VbaProject
import com.officeviewer.model.Bullet
import com.officeviewer.model.ChartElement
import com.officeviewer.model.Fill
import com.officeviewer.model.Geometry
import com.officeviewer.model.HAlign
import com.officeviewer.model.LineStyle
import com.officeviewer.model.PictureElement
import com.officeviewer.model.Presentation
import com.officeviewer.model.ShapeElement
import com.officeviewer.model.Slide
import com.officeviewer.model.SlideDiagram
import com.officeviewer.model.SlideElement
import com.officeviewer.model.Spacing
import com.officeviewer.model.TextBody
import com.officeviewer.model.TextParagraph
import com.officeviewer.model.TextRun
import com.officeviewer.model.Transform
import com.officeviewer.model.VAlign
import java.io.File
import java.util.IdentityHashMap
import kotlin.math.roundToInt
import kotlin.math.roundToLong

/**
 * Writes a [Presentation] as a new PPTX package with a plain master and the usual layouts. The model
 * holds each slide as it looks, so the slides say everything themselves: shapes with their text,
 * pictures, charts, SmartArt, backgrounds and speaker's notes. Tables are left out: the formats
 * converted have none that are read.
 */
internal class PptxExporter private constructor(private val doc: Presentation, private val blank: Boolean, private val pkg: PackageWriter, private val macros: VbaProject? = null) {
    private val width = size(doc.widthEmu)
    private val height = size(doc.heightEmu)

    /** The next free shape id of the slide being written. */
    private var nextId = 2

    private fun write() {
        pkg.rel("", "officeDocument", MAIN)
        val master = pkg.rel(MAIN, "slideMaster", MASTER)
        master()
        val slides = if (blank) listOf(blankSlide()) else doc.slides.indices.map { slide(it) }
        val withNotes = doc.slides.any { it.notes != null }
        pkg.part(MAIN, if (macros == null) "$TYPE.presentation.main+xml" else MACRO_TYPE) { w ->
            w.write("""<p:presentation $NS saveSubsetFonts="1"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="$master"/></p:sldMasterIdLst>""")
            if (withNotes) {
                w.write("""<p:notesMasterIdLst><p:notesMasterId r:id="${pkg.rel(MAIN, "notesMaster", NOTES_MASTER)}"/></p:notesMasterIdLst>""")
            }
            if (slides.isNotEmpty()) {
                w.write("<p:sldIdLst>")
                slides.forEachIndexed { i, part -> w.write("""<p:sldId id="${256 + i}" r:id="${pkg.rel(MAIN, "slide", part)}"/>""") }
                w.write("</p:sldIdLst>")
            }
            w.write("""<p:sldSz cx="$width" cy="$height"/><p:notesSz cx="6858000" cy="9144000"/><p:defaultTextStyle>${levels(18, 457200, null)}</p:defaultTextStyle></p:presentation>""")
        }
        macros?.let { pkg.macros(MAIN, it) }
        if (withNotes) {
            pkg.part(NOTES_MASTER, "$TYPE.notesMaster+xml", PptxEditSession.NOTES_MASTER_XML.substringAfter("?>"))
            pkg.rel(NOTES_MASTER, "theme", "ppt/theme/theme2.xml")
            pkg.part("ppt/theme/theme2.xml", THEME_TYPE, THEME)
        }
        pkg.finish()
    }

    // ------------------------------------------------------------------ master and layouts

    private fun master() {
        val layouts = Layout.entries.map { l ->
            val part = l.part
            pkg.part(part, "$TYPE.slideLayout+xml", layout(l))
            pkg.rel(part, "slideMaster", MASTER)
            pkg.rel(MASTER, "slideLayout", part)
        }
        pkg.rel(MASTER, "theme", "ppt/theme/theme1.xml")
        pkg.part("ppt/theme/theme1.xml", THEME_TYPE, THEME)
        pkg.part(MASTER, "$TYPE.slideMaster+xml") { w ->
            w.write("""<p:sldMaster $NS><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>$GROUP""")
            val title = """<a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0" anchor="ctr"><a:normAutofit/></a:bodyPr>"""
            val body = """<a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0"><a:normAutofit/></a:bodyPr>"""
            w.write(placeholder(2, "title", null, TITLE_BOX, title, "", TITLE_PROMPT))
            w.write(placeholder(3, "body", 1, BODY_BOX, body, "", TEXT_PROMPT))
            w.write("</p:spTree></p:cSld>")
            w.write("""<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst>""")
            layouts.forEachIndexed { i, id -> w.write("""<p:sldLayoutId id="${2147483649L + i}" r:id="$id"/>""") }
            w.write("""</p:sldLayoutIdLst><p:txStyles><p:titleStyle><a:lvl1pPr algn="l" defTabSz="914400"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPct val="0"/></a:spcBef><a:buNone/>${defaults(44, "+mj")}</a:lvl1pPr></p:titleStyle>""")
            w.write("<p:bodyStyle>${levels(28, 228600, "•")}</p:bodyStyle><p:otherStyle>${levels(18, 457200, null)}</p:otherStyle></p:txStyles></p:sldMaster>")
        }
    }

    private enum class Layout(val type: String, val title: String) {
        TITLE("title", "Title Slide"),
        CONTENT("obj", "Title and Content"),
        TITLE_ONLY("titleOnly", "Title Only"),
        BLANK("blank", "Blank"),
        ;

        val part = "ppt/slideLayouts/slideLayout${ordinal + 1}.xml"
    }

    private fun layout(l: Layout): String {
        val shapes = when (l) {
            Layout.TITLE ->
                placeholder(2, "ctrTitle", null, CENTER_TITLE_BOX, """<a:bodyPr anchor="b"/>""", """<a:lvl1pPr algn="ctr"><a:defRPr sz="6000"/></a:lvl1pPr>""", TITLE_PROMPT) +
                    placeholder(3, "subTitle", 1, SUBTITLE_BOX, "<a:bodyPr/>", """<a:lvl1pPr marL="0" indent="0" algn="ctr"><a:buNone/><a:defRPr sz="2400"/></a:lvl1pPr>""", "Click to edit Master subtitle style")
            Layout.CONTENT -> placeholder(2, "title", null, null, "<a:bodyPr/>", "", TITLE_PROMPT) + placeholder(3, null, 1, null, "<a:bodyPr/>", "", TEXT_PROMPT)
            Layout.TITLE_ONLY -> placeholder(2, "title", null, null, "<a:bodyPr/>", "", TITLE_PROMPT)
            Layout.BLANK -> ""
        }
        return """<p:sldLayout $NS type="${l.type}" preserve="1"><p:cSld name="${l.title}"><p:spTree>$GROUP$shapes</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>"""
    }

    /** A text placeholder; [box] is its left, top, width and height as shares of the slide. */
    private fun placeholder(id: Int, type: String?, idx: Int?, box: FloatArray?, bodyPr: String, listStyle: String, text: String): String {
        val name = if (type == null || type == "body") "Content Placeholder" else if (type == "subTitle") "Subtitle" else "Title"
        val spPr = box?.let { (x, y, w, h) ->
            """<a:xfrm><a:off x="${(x * width).toLong()}" y="${(y * height).toLong()}"/><a:ext cx="${(w * width).toLong()}" cy="${(h * height).toLong()}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>"""
        }.orEmpty()
        val paragraph = if (text.isEmpty()) "<a:p/>" else "<a:p><a:r><a:t>$text</a:t></a:r></a:p>"
        return """<p:sp><p:nvSpPr><p:cNvPr id="$id" name="$name ${id - 1}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph${type?.let { """ type="$it"""" }.orEmpty()}${idx?.let { """ idx="$it"""" }.orEmpty()}/></p:nvPr></p:nvSpPr>""" +
            """<p:spPr>$spPr</p:spPr><p:txBody>$bodyPr<a:lstStyle>$listStyle</a:lstStyle>$paragraph</p:txBody></p:sp>"""
    }

    /** The nine levels of a text style, each [step] further in, the first with text of [size] points. */
    private fun levels(size: Int, step: Int, bullet: String?): String = (0..8).joinToString("") { i ->
        val sz = if (bullet == null) size else intArrayOf(size, 24, 20).getOrElse(i) { 18 }
        val margin = if (bullet == null) step * i else step + 2 * step * i
        val look = if (bullet == null) {
            ""
        } else {
            """<a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPts val="${if (i == 0) 1000 else 500}"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="$bullet"/>"""
        }
        """<a:lvl${i + 1}pPr marL="$margin" indent="${if (bullet == null) 0 else -step}" algn="l" defTabSz="914400">$look${defaults(sz, "+mn")}</a:lvl${i + 1}pPr>"""
    }

    private fun defaults(size: Int, font: String) =
        """<a:defRPr sz="${size * 100}" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="$font-lt"/><a:ea typeface="$font-ea"/><a:cs typeface="$font-cs"/></a:defRPr>"""

    // ------------------------------------------------------------------ slides

    private fun blankSlide(): String {
        val part = "ppt/slides/slide1.xml"
        pkg.rel(part, "slideLayout", Layout.TITLE.part)
        val shapes = placeholder(2, "ctrTitle", null, null, "<a:bodyPr/>", "", "") + placeholder(3, "subTitle", 1, null, "<a:bodyPr/>", "", "")
        pkg.part(part, "$TYPE.slide+xml", """<p:sld $NS><p:cSld><p:spTree>$GROUP$shapes</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>""")
        return part
    }

    private fun slide(index: Int): String {
        val slide = doc.slides[index]
        val part = "ppt/slides/slide${index + 1}.xml"
        nextId = 2
        // A slide has one title.
        val title = slide.elements.firstOrNull { it is ShapeElement && it.isTitle }
        pkg.rel(part, "slideLayout", (if (title != null) Layout.TITLE_ONLY else Layout.BLANK).part)
        pkg.part(part, "$TYPE.slide+xml") { w ->
            w.write("<p:sld $NS><p:cSld>")
            slide.background?.let { w.write("<p:bg><p:bgPr>${fill(it, part)}<a:effectLst/></p:bgPr></p:bg>") }
            w.write("<p:spTree>$GROUP")
            val diagrams = IdentityHashMap<SlideElement, SlideDiagram>()
            for (d in slide.diagrams) for (e in d.elements) diagrams[e] = d
            for (e in slide.elements) when {
                // The whole of a SmartArt stands where its first shape does.
                e in diagrams -> diagrams[e]?.let { d -> if (e === d.elements.first()) w.write(diagram(d, part)) }
                else -> when (e) {
                    is ShapeElement -> w.write(shape(e, e === title, part))
                    is PictureElement -> w.write(picture(e, part))
                    is ChartElement -> w.write(chart(e, part))
                    else -> Unit
                }
            }
            w.write("</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>")
        }
        notes(slide, part, index)
        return part
    }

    private fun notes(slide: Slide, slidePart: String, index: Int) {
        val text = slide.notes ?: return
        val part = "ppt/notesSlides/notesSlide${index + 1}.xml"
        pkg.rel(slidePart, "notesSlide", part)
        pkg.rel(part, "notesMaster", NOTES_MASTER)
        pkg.rel(part, "slide", slidePart)
        // Notes keep the size and font of the notes master.
        val body = text.paragraphs.joinToString("") { paragraph(it, plain = true) }
        pkg.part(part, "$TYPE.notesSlide+xml", PptxEditSession.NOTES_SLIDE_XML.substringAfter("?>").replace("<a:p/>", body))
    }

    private fun shape(e: ShapeElement, title: Boolean, part: String): String {
        val id = nextId++
        val nv = if (title) "<p:cNvSpPr><a:spLocks noGrp=\"1\"/></p:cNvSpPr><p:nvPr><p:ph type=\"title\"/></p:nvPr>" else "<p:cNvSpPr/><p:nvPr/>"
        return """<p:sp><p:nvSpPr><p:cNvPr id="$id" name="${if (title) "Title" else "Shape"} ${id - 1}"/>$nv</p:nvSpPr>""" +
            "<p:spPr>${transform(e.xf)}${geometry(e.geometry)}${e.fill?.let { fill(it, part) } ?: "<a:noFill/>"}${line(e.line)}</p:spPr>" +
            "${text(e.text)}</p:sp>"
    }

    private fun picture(e: PictureElement, part: String): String {
        val rel = pkg.image(part, "ppt/media", e.image) ?: return ""
        val id = nextId++
        fun side(name: String, share: Float) = if (share == 0f) "" else """ $name="${(share * 100000).roundToInt()}""""
        val crop = side("l", e.cropLeft) + side("t", e.cropTop) + side("r", e.cropRight) + side("b", e.cropBottom)
        return """<p:pic><p:nvPicPr><p:cNvPr id="$id" name="Picture ${id - 1}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>""" +
            """<p:blipFill><a:blip r:embed="$rel"/>${if (crop.isEmpty()) "" else "<a:srcRect$crop/>"}<a:stretch><a:fillRect/></a:stretch></p:blipFill>""" +
            "<p:spPr>${transform(e.xf)}${geometry(e.geometry)}${line(e.line)}</p:spPr></p:pic>"
    }

    private fun diagram(d: SlideDiagram, part: String): String {
        val graphic = pkg.diagram(part, "ppt", d.copy)
        val id = nextId++
        return """<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="$id" name="Diagram ${id - 1}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>""" +
            transform(d.xf).replace("a:xfrm", "p:xfrm") + "$graphic</p:graphicFrame>"
    }

    private fun chart(e: ChartElement, part: String): String {
        val t = e.xf
        // PowerPoint does not turn charts.
        val turned = e.preview != null && (t.rotation != 0f || t.flipH || t.flipV)
        val copy = (if (turned) null else e.copy?.invoke()) ?: return e.preview?.let { picture(it, part) } ?: ""
        val rel = pkg.chart(part, "ppt", copy)
        val id = nextId++
        return """<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="$id" name="Chart ${id - 1}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>""" +
            transform(Transform(t.x, t.y, t.w, t.h, 0f, false, false)).replace("a:xfrm", "p:xfrm") +
            """<a:graphic><a:graphicData uri="$CHART_NS"><c:chart xmlns:c="$CHART_NS" r:id="$rel"/></a:graphicData></a:graphic></p:graphicFrame>"""
    }

    private fun transform(t: Transform): String {
        val rot = if (t.rotation != 0f) """ rot="${(t.rotation * 60000).roundToInt()}"""" else ""
        val flips = (if (t.flipH) """ flipH="1"""" else "") + if (t.flipV) """ flipV="1"""" else ""
        return """<a:xfrm$rot$flips><a:off x="${t.x.roundToLong()}" y="${t.y.roundToLong()}"/><a:ext cx="${t.w.roundToLong().coerceAtLeast(0)}" cy="${t.h.roundToLong().coerceAtLeast(0)}"/></a:xfrm>"""
    }

    private fun geometry(g: Geometry): String {
        val adjust = g.adjust.entries.joinToString("") { (name, v) -> """<a:gd name="$name" fmla="val ${v.roundToInt()}"/>""" }
        return """<a:prstGeom prst="${g.preset}"><a:avLst>$adjust</a:avLst></a:prstGeom>"""
    }

    private fun fill(f: Fill, part: String): String = when (f) {
        is Fill.Solid -> "<a:solidFill>${color(f.color)}</a:solidFill>"
        is Fill.Gradient -> {
            val stops = f.stops.joinToString("") { (at, c) -> """<a:gs pos="${(at * 100000).roundToInt().coerceIn(0, 100000)}">${color(c)}</a:gs>""" }
            val how = if (f.radial) {
                """<a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>"""
            } else {
                """<a:lin ang="${(((f.angle % 360 + 360) % 360) * 60000).roundToInt().coerceAtMost(21599999)}" scaled="0"/>"""
            }
            """<a:gradFill rotWithShape="1"><a:gsLst>$stops</a:gsLst>$how</a:gradFill>"""
        }
        is Fill.Picture -> pkg.image(part, "ppt/media", f.image)
            ?.let { """<a:blipFill><a:blip r:embed="$it"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>""" } ?: "<a:noFill/>"
    }

    private fun line(l: LineStyle?): String {
        l ?: return "<a:ln><a:noFill/></a:ln>"
        return """<a:ln w="${l.widthEmu.roundToInt().coerceIn(0, 20116800)}"><a:solidFill>${color(l.color)}</a:solidFill>""" +
            (if (l.dashed) """<a:prstDash val="dash"/>""" else "") +
            (if (l.headArrow) """<a:headEnd type="triangle"/>""" else "") +
            (if (l.tailArrow) """<a:tailEnd type="triangle"/>""" else "") + "</a:ln>"
    }

    private fun color(c: Int): String {
        val alpha = c ushr 24
        return if (alpha == 0xFF) """<a:srgbClr val="${hex(c)}"/>""" else """<a:srgbClr val="${hex(c)}"><a:alpha val="${alpha * 100000 / 255}"/></a:srgbClr>"""
    }

    // ------------------------------------------------------------------ text

    private fun text(t: TextBody?): String {
        t ?: return "<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>"
        val anchor = when (t.anchor) {
            VAlign.TOP -> "t"
            VAlign.CENTER -> "ctr"
            VAlign.BOTTOM -> "b"
        }
        fun inset(v: Float) = v.roundToInt().coerceAtLeast(0)
        return """<p:txBody><a:bodyPr wrap="${if (t.wrap) "square" else "none"}" lIns="${inset(t.insetLeft)}" tIns="${inset(t.insetTop)}" rIns="${inset(t.insetRight)}" bIns="${inset(t.insetBottom)}" anchor="$anchor"><a:noAutofit/></a:bodyPr><a:lstStyle/>""" +
            (if (t.paragraphs.isEmpty()) "<a:p/>" else t.paragraphs.joinToString("") { paragraph(it, plain = false) }) + "</p:txBody>"
    }

    /** [plain] text takes its size, font and color from where it is put. */
    private fun paragraph(p: TextParagraph, plain: Boolean): String = buildString {
        val align = when (p.align) {
            HAlign.LEFT -> "l"
            HAlign.CENTER -> "ctr"
            HAlign.RIGHT -> "r"
            HAlign.JUSTIFY -> "just"
        }
        append("<a:p>")
        append("""<a:pPr marL="${p.marginLeftEmu.roundToInt().coerceIn(0, MAX_MARGIN)}" indent="${p.indentEmu.roundToInt().coerceIn(-MAX_MARGIN, MAX_MARGIN)}" algn="$align">""")
        if (!plain) {
            append(spacing("lnSpc", p.lineSpacing ?: Spacing(percent = 1f)))
            append(spacing("spcBef", p.spaceBefore ?: Spacing(points = 0f)))
            append(spacing("spcAft", p.spaceAfter ?: Spacing(points = 0f)))
        }
        append(bullet(p.bullet))
        append("</a:pPr>")
        for (r in p.runs) {
            r.text.split('\n').forEachIndexed { i, line ->
                if (i > 0) append("<a:br>${run("rPr", r, plain)}</a:br>")
                if (line.isNotEmpty()) append("<a:r>${run("rPr", r, plain)}<a:t>${esc(line)}</a:t></a:r>")
            }
        }
        if (!plain) append("""<a:endParaRPr sz="${points(p.endSizePt)}"/>""")
        append("</a:p>")
    }

    private fun spacing(name: String, s: Spacing): String {
        val value = s.points?.let { """<a:spcPts val="${(it * 100).roundToInt().coerceIn(0, 158400)}"/>""" }
            ?: """<a:spcPct val="${((s.percent ?: 1f) * 100000).roundToInt().coerceIn(0, 13200000)}"/>"""
        return "<a:$name>$value</a:$name>"
    }

    private fun bullet(b: Bullet?): String {
        if (b == null || b.text.isEmpty()) return "<a:buNone/>"
        return b.color?.let { "<a:buClr>${color(it)}</a:buClr>" }.orEmpty() +
            """<a:buSzPct val="${(b.sizePct * 100000).roundToInt().coerceIn(25000, 400000)}"/>""" +
            b.font?.let { """<a:buFont typeface="${esc(it)}"/>""" }.orEmpty() + """<a:buChar char="${esc(b.text)}"/>"""
    }

    private fun run(name: String, r: TextRun, plain: Boolean): String {
        fun flag(name: String, on: Boolean) = if (on) """ $name="1"""" else if (plain) "" else """ $name="0""""
        val look = (if (plain) "" else """ sz="${points(r.sizePt)}"""") + flag("b", r.bold) + flag("i", r.italic) +
            (if (r.underline) """ u="sng"""" else "") + (if (r.strike) """ strike="sngStrike"""" else "") +
            if (r.baseline != 0f) """ baseline="${(r.baseline * 100000).roundToInt()}"""" else ""
        if (plain) return "<a:$name$look/>"
        val font = r.font?.let { f -> esc(f).let { """<a:latin typeface="$it"/><a:ea typeface="$it"/><a:cs typeface="$it"/>""" } }.orEmpty()
        return "<a:$name$look><a:solidFill>${color(r.color)}</a:solidFill>$font</a:$name>"
    }

    private fun points(pt: Float): Int = (pt * 100).roundToInt().coerceIn(100, 400000)

    private fun size(emu: Float): Long = emu.roundToLong().coerceIn(914400, 51206400)

    companion object {
        /** With [macros] the file is a .pptm. */
        fun write(doc: Presentation, target: File, macros: VbaProject? = null) = PackageWriter(target).use { PptxExporter(doc, false, it, macros).write() }

        /** A new wide presentation of one title slide with nothing written on it. */
        fun writeBlank(target: File) {
            val empty = Presentation(com.officeviewer.model.OfficeFormat.PPTX, 12192000f, 6858000f, emptyList())
            PackageWriter(target).use { PptxExporter(empty, true, it).write() }
        }

        private const val MAIN = "ppt/presentation.xml"
        private const val MASTER = "ppt/slideMasters/slideMaster1.xml"
        private const val NOTES_MASTER = "ppt/notesMasters/notesMaster1.xml"
        private const val MACRO_TYPE = "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml"
        private const val TYPE = "application/vnd.openxmlformats-officedocument.presentationml"
        private const val THEME_TYPE = "application/vnd.openxmlformats-officedocument.theme+xml"
        private const val CHART_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
        private const val NS = PptxEditSession.NS
        private const val GROUP = PptxEditSession.GROUP
        private const val MAX_MARGIN = 51206400
        private const val TITLE_PROMPT = "Click to edit Master title style"
        private const val TEXT_PROMPT = "Click to edit Master text styles"

        private val TITLE_BOX = floatArrayOf(0.06875f, 0.05324f, 0.8625f, 0.19329f)
        private val BODY_BOX = floatArrayOf(0.06875f, 0.26620f, 0.8625f, 0.63449f)
        private val CENTER_TITLE_BOX = floatArrayOf(0.125f, 0.16366f, 0.75f, 0.34815f)
        private val SUBTITLE_BOX = floatArrayOf(0.125f, 0.52523f, 0.75f, 0.24144f)

        private const val PH_FILL = """<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>"""
        private const val NO_EFFECT = "<a:effectStyle><a:effectLst/></a:effectStyle>"

        private const val THEME = """<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme"><a:themeElements>""" +
            """<a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>""" +
            """<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1>""" +
            """<a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>""" +
            """<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink>""" +
            """<a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>""" +
            """<a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>""" +
            """<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>""" +
            """<a:fmtScheme name="Office"><a:fillStyleLst>$PH_FILL$PH_FILL$PH_FILL</a:fillStyleLst><a:lnStyleLst><a:ln w="6350">$PH_FILL</a:ln>""" +
            """<a:ln w="12700">$PH_FILL</a:ln><a:ln w="19050">$PH_FILL</a:ln></a:lnStyleLst><a:effectStyleLst>$NO_EFFECT$NO_EFFECT$NO_EFFECT</a:effectStyleLst>""" +
            """<a:bgFillStyleLst>$PH_FILL$PH_FILL$PH_FILL</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>"""
    }
}
