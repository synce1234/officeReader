package com.officeviewer.internal.docx

import com.officeviewer.internal.Colors
import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.Theme
import com.officeviewer.internal.diagram.OfficeArt
import com.officeviewer.internal.pptx.PptxParser
import com.officeviewer.internal.shape.Arcs
import com.officeviewer.internal.shape.OldShapes
import com.officeviewer.internal.shape.OldSpace
import com.officeviewer.internal.shape.VmlPath
import com.officeviewer.internal.xml.XElement
import com.officeviewer.model.Diagram
import com.officeviewer.model.Fill
import com.officeviewer.model.GeomPath
import com.officeviewer.model.Geometry
import com.officeviewer.model.HAlign
import com.officeviewer.model.ImageData
import com.officeviewer.model.LineStyle
import com.officeviewer.model.ParagraphProps
import com.officeviewer.model.PathCommand
import com.officeviewer.model.PictureElement
import com.officeviewer.model.RunProps
import com.officeviewer.model.ShapeElement
import com.officeviewer.model.SlideElement
import com.officeviewer.model.TextEffect
import com.officeviewer.model.Transform
import com.officeviewer.model.VAlign
import com.officeviewer.model.WordArt
import com.officeviewer.model.WordBlock
import com.officeviewer.model.WordChain
import com.officeviewer.model.WordDrawing
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordLink
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.WordShapes
import com.officeviewer.model.WordTextBox
import com.officeviewer.model.at
import com.officeviewer.model.turnedWith
import kotlin.math.abs
import kotlin.math.cos
import kotlin.math.max
import kotlin.math.min
import kotlin.math.roundToInt
import kotlin.math.sin

/** A shape read, before what is in its text box: [text] is its number among the text boxes of the drawing. */
internal class DrawnShape(
    val element: SlideElement,
    val box: WordTextBox? = null,
    val text: Int? = null,
    val textColor: Int? = null,
    /** What is in [box] when that is not the text of a text box but said by the shape itself. */
    val own: List<WordBlock>? = null,
    val link: BoxLink? = null,
) {
    /** This shape in a group that is itself turned or mirrored, as [group] says. */
    fun turnedWith(group: Transform): DrawnShape {
        val now = element.turnedWith(group)
        val b = box ?: return DrawnShape(now)
        // Where the text is goes with the shape, and so do the turns; text is not mirrored, but a vertical flip turns it over.
        val was = element.xf
        val turn = b.rotation - was.rotation - (if (was.flipV) 180f else 0f) + now.xf.rotation + (if (now.xf.flipV) 180f else 0f)
        val dx = (now.xf.x + now.xf.w / 2 - was.x - was.w / 2) / DocxShapes.EMU
        val dy = (now.xf.y + now.xf.h / 2 - was.y - was.h / 2) / DocxShapes.EMU
        return DrawnShape(now, b.copy(xPt = b.xPt + dx, yPt = b.yPt + dy, rotation = turn), text, textColor, own, link)
    }
}

/** What a text box says of the boxes its text runs through. */
internal sealed interface BoxLink {
    /** The box is number [seq] of those with [id]; the first, which has the text, is 0. */
    data class Numbered(val id: String, val seq: Int) : BoxLink

    /** The text of the box, which has [name], goes on in that called [next]. */
    data class Named(val name: String, val next: String?) : BoxLink
}

/** What the shapes of drawings in Word documents have in common, in whatever way a file holds them. */
internal object DocxShapes {
    const val EMU = 12700f

    /** What is drawn without text between two text boxes, or up to one, with where that is among those of the drawing. */
    class Layer(val shapes: WordShapes, val text: Int?, val textColor: Int?, val own: List<WordBlock>? = null, val link: BoxLink? = null)

    /** Puts shapes with no text between them together. */
    fun layers(shapes: List<DrawnShape>): List<Layer> {
        val out = ArrayList<Layer>()
        val group = ArrayList<SlideElement>()
        fun end(last: DrawnShape?) {
            if (group.isEmpty()) return
            out.add(Layer(together(group.toList(), last?.box), last?.text, last?.textColor, last?.own, last?.link))
            group.clear()
        }
        for (s in shapes) {
            group.add(s.element)
            if (s.text != null || s.own != null) end(s)
        }
        end(null)
        return out
    }

    /** [layers] with the text that [blocks] gives for the number of a text box and the color its text usually has. */
    fun drawing(layers: List<Layer>, blocks: (Int, Int?) -> List<WordBlock>) = WordDrawing(
        layers.map { l ->
            val inside = l.own ?: l.text?.let { blocks(it, l.textColor) }
            if (inside == null) l.shapes else with(l.shapes) { WordShapes(xPt, yPt, this.shapes, box, inside) }
        },
    )

    /**
     * Links the boxes in [found], those of one part in the order of the file, that text runs through. A box that should go on
     * from another but has text of its own keeps that.
     */
    fun link(found: List<Pair<BoxLink, WordShapes>>) {
        fun chain(shapes: List<WordShapes>) {
            if (shapes.size < 2 || shapes.any { it.box == null } || shapes.drop(1).any { s -> !isEmpty(s.blocks) }) return
            val chain = WordChain(shapes[0].blocks, shapes.map { it.box!! })
            shapes.forEachIndexed { i, s -> s.link = WordLink(chain, i) }
        }
        val numbered = LinkedHashMap<String, MutableMap<Int, WordShapes>>()
        val named = LinkedHashMap<String, Pair<String?, WordShapes>>()
        for ((link, shapes) in found) when (link) {
            is BoxLink.Numbered -> numbered.getOrPut(link.id) { HashMap() }.putIfAbsent(link.seq, shapes)
            is BoxLink.Named -> named.putIfAbsent(link.name, link.next to shapes)
        }
        for (boxes in numbered.values) if (0 in boxes) chain(boxes.toSortedMap().values.toList())
        val later = named.values.mapNotNullTo(HashSet()) { it.first }
        for ((name, start) in named) {
            if (name in later || start.first == null) continue
            val seen = LinkedHashSet<String>()
            var at: String? = name
            while (at != null && at in named && seen.add(at)) at = named.getValue(at).first
            chain(seen.map { named.getValue(it).second })
        }
    }

    private fun isEmpty(blocks: List<WordBlock>) = blocks.all { b -> b is WordParagraph && b.inlines.all { it is WordInline.Text && it.text.isBlank() } }

    /** What shapes of old files that are letters themselves say. */
    @Suppress("LongParameterList")
    class Letters(val text: String, val font: String?, val bold: Boolean, val italic: Boolean, val align: HAlign, val fill: Fill?, val line: LineStyle?)

    /** The shape at [t] that is [letters], bent as [art] says. */
    fun wordArt(t: Transform, art: WordArt, letters: Letters): DrawnShape {
        val lines = letters.text.trimEnd('\r', '\n').split("\r\n", "\r", "\n", "\u000B").take(MAX_LINES)
        // They fill their frame whatever size is said, which is often 1 point.
        val size = (t.h / EMU / lines.size * LETTER_PART).coerceIn(1f, 400f)
        val plain = RunProps(letters.font, size, letters.bold, letters.italic, effect = TextEffect(outline = letters.line, hollow = letters.fill == null).orNull())
        val run = when (val f = letters.fill) {
            is Fill.Solid -> plain.copy(color = f.color)
            is Fill.Gradient -> TextEffects.gradient(plain, f)
            is Fill.Picture, null -> plain
        }
        val props = ParagraphProps(alignment = letters.align, markRun = run)
        val blocks = lines.map { WordParagraph(listOf(WordInline.Text(it, run)), props) }
        val box = box(t, Geometry(), List(4) { 0f }, VAlign.CENTER).copy(art = art)
        return DrawnShape(ShapeElement(t, Geometry(), null, null, null), box, own = blocks)
    }

    private const val MAX_LINES = 100

    /** How much of the height of a line letters take. */
    private const val LETTER_PART = 0.8f

    /** One picture of [elements], with room around them for lines, arrowheads and what turning them moves out of their boxes. */
    private fun together(elements: List<SlideElement>, box: WordTextBox?): WordShapes {
        var left = Float.MAX_VALUE
        var top = Float.MAX_VALUE
        var right = -Float.MAX_VALUE
        var bottom = -Float.MAX_VALUE
        for (e in elements) {
            val t = e.xf
            val line = (e as? ShapeElement)?.line ?: (e as? PictureElement)?.line
            val room = max(EMU, (line?.widthEmu ?: 0f) * 5)
            val a = Math.toRadians(t.rotation.toDouble())
            val w = (abs(t.w * cos(a)) + abs(t.h * sin(a))).toFloat() / 2 + room
            val h = (abs(t.w * sin(a)) + abs(t.h * cos(a))).toFloat() / 2 + room
            left = min(left, t.x + t.w / 2 - w)
            right = max(right, t.x + t.w / 2 + w)
            top = min(top, t.y + t.h / 2 - h)
            bottom = max(bottom, t.y + t.h / 2 + h)
        }
        val moved = elements.map { e ->
            e.at(e.xf.copy(x = e.xf.x - left, y = e.xf.y - top))
        }
        return WordShapes(left / EMU, top / EMU, Diagram(right - left, bottom - top, moved), box)
    }

    /**
     * Where the text of a shape at [t] (EMU) is. [insets] are on the left, top, right and bottom, in points. Text that is
     * [turned] a quarter runs down (1) or up (-1).
     */
    fun box(t: Transform, geometry: Geometry, insets: List<Float>, anchor: VAlign, turned: Int = 0): WordTextBox {
        val w = t.w / EMU
        val h = t.h / EMU
        // Text keeps inside the outline of the shape.
        val (inX, inY) = inside(geometry, w, h)
        val (l, top, r, b) = insets
        val sides = listOf(l + inX, top + inY, r + inX, b + inY)
        // Text is never mirrored; a vertical flip turns it upside down.
        val rotation = t.rotation + (if (t.flipV) 180f else 0f) + turned * 90f
        val cx = t.x / EMU + w / 2
        val cy = t.y / EMU + h / 2
        return if (turned == 0) {
            WordTextBox(cx - w / 2, cy - h / 2, w, h, rotation, sides[0], sides[1], sides[2], sides[3], anchor)
        } else {
            val (a, c, d, e) = if (turned > 0) listOf(sides[1], sides[2], sides[3], sides[0]) else listOf(sides[3], sides[0], sides[1], sides[2])
            WordTextBox(cx - h / 2, cy - w / 2, h, w, rotation, a, c, d, e, anchor)
        }
    }

    /** How far text in a shape of [w] by [h] is from its sides at least, for it to be inside the outline. */
    private fun inside(geometry: Geometry, w: Float, h: Float): Pair<Float, Float> = when (geometry.preset) {
        "ellipse", "flowChartConnector" -> w * ROUND to h * ROUND
        "diamond", "flowChartDecision" -> w / 4 to h / 4
        "roundRect", "flowChartAlternateProcess" -> (min(w, h) * (geometry.adjust["adj"] ?: 16667f) / 100000f * 2 * ROUND).let { it to it }
        else -> 0f to 0f
    }

    /** What makes [box] in [shape] what it is: the insets and the turn that [box] was given. */
    fun said(box: WordTextBox, shape: ShapeElement): Pair<List<Float>, Int> {
        val t = shape.xf
        val turned = when ((((box.rotation - t.rotation - (if (t.flipV) 180f else 0f)) % 360 + 360) % 360).roundToInt()) {
            90 -> 1
            270 -> -1
            else -> 0
        }
        val sides = listOf(box.insetLeftPt, box.insetTopPt, box.insetRightPt, box.insetBottomPt)
        val own = if (turned == 0) sides else List(4) { sides[(it - turned + 4) % 4] }
        val (inX, inY) = inside(shape.geometry, t.w / EMU, t.h / EMU)
        return listOf(own[0] - inX, own[1] - inY, own[2] - inX, own[3] - inY) to turned
    }

    /** How far the box in a circle is from its sides, in parts of its size. */
    private const val ROUND = 0.14645f

    /** The texts in the text boxes of [e], in the order of the file, but not of boxes in that text. */
    fun texts(e: XElement): List<XElement> {
        val out = ArrayList<XElement>()
        fun walk(x: XElement) {
            for (c in x.children) if (c.name == TEXT) out.add(c) else walk(c)
        }
        walk(e)
        return out
    }

    const val TEXT = "txbxContent"

    /** The shapes of [root], a shape, a group of them or a canvas, in a frame of [w] by [h] EMU. */
    fun read(pkg: OpcPackage, part: String, root: XElement, theme: Theme, w: Float, h: Float): List<DrawnShape> {
        val texts = texts(root)
        return PptxParser.wordShapes(pkg, part, root, theme, w, h).map { s ->
            val text = s.source.child("txbx")?.child(TEXT)?.let { t -> texts.indexOfFirst { it === t } }
            val next = s.source.child("linkedTxbx")
            if (text == null && next == null) return@map DrawnShape(s.element)
            val body = s.source.child("bodyPr")
            fun inset(name: String, usual: Float) = (body?.floatAttr(name) ?: usual) / EMU
            val anchor = when (body?.attr("anchor")) {
                "ctr" -> VAlign.CENTER
                "b" -> VAlign.BOTTOM
                else -> VAlign.TOP
            }
            val turned = when (body?.attr("vert")) {
                "vert", "eaVert", "wordArtVert" -> 1
                "vert270" -> -1
                else -> 0
            }
            val geometry = (s.element as? ShapeElement)?.geometry ?: Geometry()
            val box = box(s.element.xf, geometry, listOf(inset("lIns", 91440f), inset("tIns", 45720f), inset("rIns", 91440f), inset("bIns", 45720f)), anchor, turned).copy(art = art(body?.child("prstTxWarp")))
            val link = (next ?: s.source.child("txbx"))?.attr("id")?.let { id -> BoxLink.Numbered(id, if (next == null) 0 else next.intAttr("seq") ?: 1) }
            DrawnShape(s.element, box, text, PptxParser.textColor(s.source, theme), emptyList<WordBlock>().takeIf { text == null }, link)
        }
    }

    private fun art(warp: XElement?): WordArt? {
        val name = warp?.attr("prst")?.takeIf { it != "textNoShape" } ?: return null
        val adjust = warp.child("avLst")?.children("gd").orEmpty().mapNotNull { gd ->
            gd.attr("fmla")?.trim()?.takeIf { it.startsWith("val ") }?.substring(4)?.trim()?.toFloatOrNull()?.let { gd.attr("name").orEmpty() to it }
        }
        return WordArt(name, adjust.toMap())
    }
}

/** Reads shapes in the older way of saying them, VML. [image] finds a picture by its relationship, [kind] a shape type by its id. */
internal class VmlShapes(private val kind: (String) -> XElement?, private val image: (String?) -> ImageData?) {
    private lateinit var texts: List<XElement>
    private val out = ArrayList<DrawnShape>()

    /** The shapes of [shape], a VML shape or group, with their places from its own top left; null when it does not say its size. */
    fun read(shape: XElement): Drawn? {
        texts = DocxShapes.texts(shape)
        val style = DocxParser.parseCssStyle(shape.attr("style"))
        fun length(vararg names: String) = names.firstNotNullOfOrNull { style[it] }?.let { DocxParser.cssLength(it) }
        var x = length("margin-left", "left") ?: 0f
        var y = length("margin-top", "top") ?: 0f
        var w = length("width")
        var h = length("height")
        if (shape.name == "line") {
            val (x1, y1) = point(shape.attr("from"))
            val (x2, y2) = point(shape.attr("to"))
            x += min(x1, x2)
            y += min(y1, y2)
            w = abs(x2 - x1)
            h = abs(y2 - y1)
            add(shape, Transform(0f, 0f, w * EMU, h * EMU, flipH = x2 < x1, flipV = y2 < y1))
        } else if (shape.name in OPEN) {
            val points = points(shape) { DocxParser.cssLength(it) }
            if (points.size < 2) return null
            val b = bounds(points)
            x += b.x
            y += b.y
            w = b.w
            h = b.h
            add(shape, Transform(0f, 0f, w * EMU, h * EMU), points)
        } else {
            if (w == null || h == null || w <= 0f || h <= 0f) return null
            add(shape, place(style, 0f, 0f, w * EMU, h * EMU))
        }
        return Drawn(out, x, y, w, h)
    }

    class Drawn(val shapes: List<DrawnShape>, val x: Float, val y: Float, val w: Float, val h: Float)

    private fun point(s: String?): Pair<Float, Float> {
        val parts = s.orEmpty().split(',')
        fun at(i: Int) = parts.getOrNull(i)?.trim()?.let { DocxParser.cssLength(it) } ?: 0f
        return at(0) to at(1)
    }

    private fun place(style: Map<String, String>, x: Float, y: Float, w: Float, h: Float): Transform {
        val flip = style["flip"].orEmpty()
        val r = style["rotation"]?.trim().orEmpty()
        // In degrees, or in 65536ths of one.
        val rotation = if (r.endsWith("fd")) (r.dropLast(2).toFloatOrNull() ?: 0f) / 65536f else r.toFloatOrNull() ?: 0f
        return Transform(x, y, w, h, rotation, 'x' in flip, 'y' in flip)
    }

    /** The points of [e], a curve or lines from one point to the next; [length] reads their numbers. */
    private fun points(e: XElement, length: (String) -> Float?): List<Pair<Float, Float>> =
        (if (e.name == "curve") listOf("from", "control1", "control2", "to").joinToString(",") { e.attr(it) ?: "0,0" } else e.attr("points").orEmpty())
            .split(',', ' ').filter { it.isNotBlank() }.map { length(it.trim()) ?: 0f }.chunked(2).filter { it.size == 2 }.take(MAX_POINTS).map { it[0] to it[1] }

    private fun bounds(points: List<Pair<Float, Float>>): Transform {
        val x = points.minOf { it.first }
        val y = points.minOf { it.second }
        return Transform(x, y, points.maxOf { it.first } - x, points.maxOf { it.second } - y)
    }

    /** The path through [points], as [e] says. */
    private fun through(e: XElement, points: List<Pair<Float, Float>>): GeomPath {
        val b = bounds(points)
        val p = points.map { (x, y) -> x - b.x to y - b.y }
        val commands = ArrayList<PathCommand>()
        commands.add(PathCommand.MoveTo(p[0].first, p[0].second))
        if (e.name == "curve") {
            commands.add(PathCommand.CubicTo(p[1].first, p[1].second, p[2].first, p[2].second, p[3].first, p[3].second))
        } else {
            for (i in 1 until p.size) commands.add(PathCommand.LineTo(p[i].first, p[i].second))
        }
        return GeomPath(b.w, b.h, commands)
    }

    /** The outline of [e], of type [spt], at [t]; null when it is not known. [points] are those it has when it goes from one to the next. */
    private fun geometry(e: XElement, spt: Int?, t: Transform, points: List<Pair<Float, Float>>?): Geometry? {
        when (e.name) {
            "roundrect" -> return Geometry("roundRect", e.attr("arcsize")?.let { mapOf("adj" to fraction(it) * 100000f) }.orEmpty())
            "oval" -> return Geometry("ellipse")
            "line" -> return Geometry("line")
            "rect" -> return Geometry("rect")
            "arc" -> return arc(e)
        }
        if (points != null) return Geometry("custom", paths = listOf(through(e, points)))
        val type = e.attr("type")?.removePrefix("#")?.let(kind)
        fun said(name: String) = e.attr(name) ?: type?.attr(name)
        fun inner(name: String) = e.child(name) ?: type?.child(name)
        val own = e.attr("path") ?: e.child("path")?.attr("v")
        val adjust = adjust(e)
        val usual = spt != null && OldShapes.isUsual(spt)
        // One of the usual shapes, unless it is adjusted in a way only its path tells.
        if (own == null && usual && (adjust.all { it == null } || OldShapes.isAdjusted(spt!!))) return OldShapes.geometry(spt!!, adjust, t.w, t.h)
        val path = (own ?: type?.attr("path") ?: type?.child("path")?.attr("v")).takeUnless { spt != null && OldShapes.isWordArt(spt) }
        val (left, top) = numbers(said("coordorigin"), 0f)
        val (w, h) = numbers(said("coordsize"), 1000f)
        val paths = if (path == null || w <= 0f || h <= 0f) {
            emptyList()
        } else {
            val limo = inner("path")?.attr("limo")?.let { numbers(it, 0f) }?.let { (x, y) -> x.toDouble() to y.toDouble() }
            val space = OldSpace(left.toDouble(), top.toDouble(), w.toDouble(), h.toDouble(), t.w.toDouble(), t.h.toDouble(), limo)
            val typeAdjust = type?.let { adjust(it) }.orEmpty()
            val values = List(max(adjust.size, typeAdjust.size)) { adjust.getOrNull(it) ?: typeAdjust.getOrNull(it) }
            runCatching { VmlPath.read(path, space, inner("formulas")?.children("f")?.map { it.attr("eqn").orEmpty() }.orEmpty(), values) }.getOrDefault(emptyList())
        }
        if (paths.isEmpty()) return if (usual) OldShapes.geometry(spt!!, emptyList(), t.w, t.h) else null
        val filled = !isOff(inner("path")?.attr("fillok"))
        val stroked = !isOff(inner("path")?.attr("strokeok"))
        return Geometry("custom", paths = paths.map { GeomPath(it.w, it.h, it.commands, it.filled && filled, it.stroked && stroked) })
    }

    private fun adjust(e: XElement): List<Int?> = e.attr("adj")?.split(',')?.map { it.trim().toFloatOrNull()?.roundToInt() }.orEmpty()

    /** A part of an oval; its angles start at the top. */
    private fun arc(e: XElement): Geometry {
        fun angle(name: String, usual: Float) = (e.attr(name)?.trim()?.let { if (it.endsWith("fd")) it.dropLast(2).toFloatOrNull()?.div(65536) else it.toFloatOrNull() } ?: usual)
        val from = angle("startangle", 0f)
        val sweep = ((angle("endangle", 90f) - from) % 360 + 360) % 360
        val a = Math.toRadians(from - 90.0)
        val x = 50 + 50 * cos(a)
        val y = 50 + 50 * sin(a)
        val curves = Arcs.curves(50.0, 50.0, 50.0, 50.0, from - 90.0, if (sweep == 0f) 360.0 else sweep.toDouble())
        return Geometry(
            "custom",
            paths = listOf(GeomPath(100f, 100f, listOf(PathCommand.MoveTo(x.toFloat(), y.toFloat())) + curves.map { c -> PathCommand.CubicTo(c[0].toFloat(), c[1].toFloat(), c[2].toFloat(), c[3].toFloat(), c[4].toFloat(), c[5].toFloat()) })),
        )
    }

    /** A part of something: a number up to 1, percents, or 65536ths. */
    private fun fraction(s: String): Float {
        val v = s.trim()
        return when {
            v.endsWith("f") -> (v.dropLast(1).toFloatOrNull() ?: 0f) / 65536f
            v.endsWith("%") -> (v.dropLast(1).toFloatOrNull() ?: 0f) / 100f
            else -> v.toFloatOrNull() ?: 0f
        }
    }

    private fun add(e: XElement, t: Transform, points: List<Pair<Float, Float>>? = null) {
        if (DocxParser.parseCssStyle(e.attr("style"))["visibility"] == "hidden") return
        if (e.name == "group") {
            val (ox, oy) = numbers(e.attr("coordorigin"), 0f)
            val (cw, ch) = numbers(e.attr("coordsize"), 1000f)
            val sx = t.w / (cw.takeIf { it != 0f } ?: 1000f)
            val sy = t.h / (ch.takeIf { it != 0f } ?: 1000f)
            for (c in e.children) {
                if (c.name !in SHAPES) continue
                if (c.name in OPEN) {
                    val own = points(c) { it.toFloatOrNull() }
                    if (own.size < 2) continue
                    val b = bounds(own)
                    val inner = Transform((b.x - ox) * sx + t.x, (b.y - oy) * sy + t.y, b.w * sx, b.h * sy)
                    add(c, if (t.rotation == 0f && !t.flipH && !t.flipV) inner else inner.turnedWith(t), own)
                    continue
                }
                val style = DocxParser.parseCssStyle(c.attr("style"))
                fun at(name: String) = style[name]?.takeWhile { it.isDigit() || it == '.' || it == '-' }?.toFloatOrNull() ?: 0f
                val inner = if (c.name == "line") {
                    val (x1, y1) = numbers(c.attr("from"), 0f)
                    val (x2, y2) = numbers(c.attr("to"), 0f)
                    Transform((min(x1, x2) - ox) * sx + t.x, (min(y1, y2) - oy) * sy + t.y, abs(x2 - x1) * sx, abs(y2 - y1) * sy, flipH = x2 < x1, flipV = y2 < y1)
                } else {
                    place(style, (at("left") - ox) * sx + t.x, (at("top") - oy) * sy + t.y, at("width") * sx, at("height") * sy)
                }
                add(c, if (t.rotation == 0f && !t.flipH && !t.flipV) inner else inner.turnedWith(t))
            }
            return
        }
        val type = e.attr("type")?.substringAfter("_t", "")?.toIntOrNull()
        letters(e, type)?.let {
            out.add(DocxShapes.wordArt(t, OldShapes.wordArt(type ?: 0, adjust(e)), it))
            return
        }
        val outline = geometry(e, type, t, points)
        val geometry = outline ?: Geometry()
        val picture = e.child("imagedata")?.let { image(it.relAttr("id") ?: it.attr("id")) }
        // Of a shape without an outline only the text is shown.
        val plain = type == PICTURE || outline == null
        val line = if (plain) null else line(e)
        val fill = if (plain || OfficeArt.isLine(geometry.preset) || isOff(e.attr("filled")) || isOff(e.child("fill")?.attr("on"))) null else Fill.Solid(color(e.attr("fillcolor")) ?: Colors.WHITE)
        val element = if (picture != null) picture(e, t, picture) else ShapeElement(t, geometry, fill, line, null)
        val box = e.child("textbox")
        val text = box?.child(DocxShapes.TEXT)?.let { x -> texts.indexOfFirst { it === x } }
        if (text == null) {
            out.add(DrawnShape(element))
            return
        }
        val insets = box.attr("inset").orEmpty().split(',')
        fun inset(i: Int, usual: Float) = insets.getOrNull(i)?.trim()?.takeIf { it.isNotEmpty() }?.let { DocxParser.cssLength(it) } ?: usual
        val style = DocxParser.parseCssStyle(box.attr("style"))
        val link = e.attr("id")?.let { BoxLink.Named(it, style["mso-next-textbox"]?.removePrefix("#")) }
        val turned = if (style["layout-flow"]?.startsWith("vertical") != true) 0 else if (style["mso-layout-flow-alt"] == "bottom-to-top") -1 else 1
        val anchor = DocxParser.parseCssStyle(e.attr("style"))["v-text-anchor"].orEmpty().let {
            if (it.startsWith("middle")) VAlign.CENTER else if (it.startsWith("bottom")) VAlign.BOTTOM else VAlign.TOP
        }
        out.add(DrawnShape(element, DocxShapes.box(t, geometry, listOf(inset(0, 7.2f), inset(1, 3.6f), inset(2, 7.2f), inset(3, 3.6f)), anchor, turned), text, link = link))
    }

    private fun line(e: XElement): LineStyle? = if (isOff(e.attr("stroked")) || isOff(e.child("stroke")?.attr("on"))) null else LineStyle(
        (e.attr("strokeweight")?.let { DocxParser.cssLength(it) } ?: 0.75f) * EMU, color(e.attr("strokecolor")) ?: Colors.BLACK,
        dashed = e.child("stroke")?.attr("dashstyle").let { it != null && it != "solid" },
        headArrow = e.child("stroke")?.attr("startarrow").let { it != null && it != "none" },
        tailArrow = e.child("stroke")?.attr("endarrow").let { it != null && it != "none" },
    )

    /** What [e] says when it is letters itself, as WordArt and watermarks are. */
    private fun letters(e: XElement, type: Int?): DocxShapes.Letters? {
        val path = e.child("textpath") ?: return null
        val on = path.attr("on") ?: e.attr("type")?.removePrefix("#")?.let(kind)?.child("textpath")?.attr("on")
        if (isOff(on) || on == null && (type == null || !OldShapes.isWordArt(type))) return null
        val text = path.attr("string")?.takeIf { it.isNotBlank() } ?: return null
        val style = DocxParser.parseCssStyle(path.attr("style"))
        val font = style["font-family"]?.substringBefore(',')?.trim(' ', '"', '\'')?.takeIf { it.isNotEmpty() }
        val bold = style["font-weight"].let { it == "bold" || it == "bolder" || (it?.toIntOrNull() ?: 0) >= 600 }
        val align = when (style["v-text-align"]) {
            "left" -> HAlign.LEFT
            "right" -> HAlign.RIGHT
            else -> HAlign.CENTER
        }
        return DocxShapes.Letters(text, font, bold, style["font-style"] == "italic" || style["font-style"] == "oblique", align, lettersFill(e), line(e))
    }

    private fun lettersFill(e: XElement): Fill? {
        val fill = e.child("fill")
        if (isOff(e.attr("filled")) || isOff(fill?.attr("on"))) return null
        fun seen(c: Int, name: String) = fill?.attr(name)?.let { Colors.withAlpha(c, fraction(it)) } ?: c
        val c = seen(color(e.attr("fillcolor")) ?: Colors.WHITE, "opacity")
        val back = color(fill?.attr("color2"))
        val kind = fill?.attr("type").orEmpty()
        if (back == null || !kind.startsWith("gradient")) return Fill.Solid(c)
        val focus = fill?.attr("focus")?.let { (fraction(it) * 100).roundToInt() } ?: 0
        val angle = fill?.attr("angle")?.toFloatOrNull() ?: 0f
        return Fill.Gradient(OfficeArt.stops(focus, c, seen(back, "opacity2")), 90f - angle, radial = kind == "gradientRadial")
    }

    /** The picture [image] of [e] at [t], without what is cut off it. */
    private fun picture(e: XElement, t: Transform, image: ImageData): PictureElement {
        fun crop(side: String) = fraction(e.child("imagedata")?.attr("crop$side").orEmpty())
        return PictureElement(t, image, crop("left"), crop("top"), crop("right"), crop("bottom"))
    }

    private fun numbers(s: String?, usual: Float): Pair<Float, Float> {
        val parts = s.orEmpty().split(',').map { it.trim().toFloatOrNull() }
        return (parts.getOrNull(0) ?: usual) to (parts.getOrNull(1) ?: usual)
    }

    private fun isOff(v: String?) = v == "f" || v == "false"

    /** A color such as "#4472c4 [3204]", "#fff" or "red". */
    private fun color(s: String?): Int? {
        val name = s?.trim()?.substringBefore(' ')?.lowercase()?.takeIf { it.isNotEmpty() } ?: return null
        if (!name.startsWith("#")) return Colors.PRESET[name]
        val hex = name.drop(1)
        return Colors.parseHex(if (hex.length == 3) hex.map { "$it$it" }.joinToString("") else hex)
    }

    companion object {
        private const val EMU = DocxShapes.EMU

        /** The types of shapes that are a picture, and of those that have a path of their own. */
        private const val PICTURE = 75
        private const val OWN = 0

        /** Shapes that go through points, which say where they are. */
        private val OPEN = setOf("polyline", "curve")
        private const val MAX_POINTS = 10_000

        val SHAPES = setOf("shape", "rect", "roundrect", "oval", "line", "group", "arc") + OPEN
    }
}
