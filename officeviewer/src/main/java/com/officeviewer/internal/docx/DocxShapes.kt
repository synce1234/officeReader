package com.officeviewer.internal.docx

import com.officeviewer.internal.Colors
import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.Theme
import com.officeviewer.internal.diagram.OfficeArt
import com.officeviewer.internal.pptx.PptxParser
import com.officeviewer.internal.xml.XElement
import com.officeviewer.model.Diagram
import com.officeviewer.model.Fill
import com.officeviewer.model.Geometry
import com.officeviewer.model.ImageData
import com.officeviewer.model.LineStyle
import com.officeviewer.model.PictureElement
import com.officeviewer.model.ShapeElement
import com.officeviewer.model.SlideElement
import com.officeviewer.model.Transform
import com.officeviewer.model.VAlign
import com.officeviewer.model.WordBlock
import com.officeviewer.model.WordDrawing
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
internal class DrawnShape(val element: SlideElement, val box: WordTextBox? = null, val text: Int? = null, val textColor: Int? = null) {
    /** This shape in a group that is itself turned or mirrored, as [group] says. */
    fun turnedWith(group: Transform): DrawnShape {
        val now = element.turnedWith(group)
        val b = box ?: return DrawnShape(now)
        // Where the text is goes with the shape, and so do the turns; text is not mirrored, but a vertical flip turns it over.
        val was = element.xf
        val turn = b.rotation - was.rotation - (if (was.flipV) 180f else 0f) + now.xf.rotation + (if (now.xf.flipV) 180f else 0f)
        val dx = (now.xf.x + now.xf.w / 2 - was.x - was.w / 2) / DocxShapes.EMU
        val dy = (now.xf.y + now.xf.h / 2 - was.y - was.h / 2) / DocxShapes.EMU
        return DrawnShape(now, b.copy(xPt = b.xPt + dx, yPt = b.yPt + dy, rotation = turn), text, textColor)
    }
}

/** What the shapes of drawings in Word documents have in common, in whatever way a file holds them. */
internal object DocxShapes {
    const val EMU = 12700f

    /** What is drawn without text between two text boxes, or up to one, with where that is among those of the drawing. */
    class Layer(val shapes: WordShapes, val text: Int?, val textColor: Int?)

    /** Puts shapes with no text between them together. */
    fun layers(shapes: List<DrawnShape>): List<Layer> {
        val out = ArrayList<Layer>()
        val group = ArrayList<SlideElement>()
        fun end(last: DrawnShape?) {
            if (group.isEmpty()) return
            out.add(Layer(together(group.toList(), last?.box), last?.text, last?.textColor))
            group.clear()
        }
        for (s in shapes) {
            group.add(s.element)
            if (s.text != null) end(s)
        }
        end(null)
        return out
    }

    /** [layers] with the text that [blocks] gives for the number of a text box and the color its text usually has. */
    fun drawing(layers: List<Layer>, blocks: (Int, Int?) -> List<WordBlock>) = WordDrawing(
        layers.map { l -> if (l.text == null) l.shapes else with(l.shapes) { WordShapes(xPt, yPt, this.shapes, box, blocks(l.text, l.textColor)) } },
    )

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
            if (text == null) return@map DrawnShape(s.element)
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
            val box = box(s.element.xf, geometry, listOf(inset("lIns", 91440f), inset("tIns", 45720f), inset("rIns", 91440f), inset("bIns", 45720f)), anchor, turned)
            DrawnShape(s.element, box, text, PptxParser.textColor(s.source, theme))
        }
    }
}

/** Reads shapes in the older way of saying them, VML. [image] finds a picture by its relationship. */
internal class VmlShapes(private val image: (String?) -> ImageData?) {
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

    private fun add(e: XElement, t: Transform) {
        if (DocxParser.parseCssStyle(e.attr("style"))["visibility"] == "hidden") return
        if (e.name == "group") {
            val (ox, oy) = numbers(e.attr("coordorigin"), 0f)
            val (cw, ch) = numbers(e.attr("coordsize"), 1000f)
            val sx = t.w / (cw.takeIf { it != 0f } ?: 1000f)
            val sy = t.h / (ch.takeIf { it != 0f } ?: 1000f)
            for (c in e.children) {
                if (c.name !in SHAPES) continue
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
        val geometry = Geometry(
            when {
                e.name == "roundrect" -> "roundRect"
                e.name == "oval" -> "ellipse"
                e.name == "line" -> "line"
                type != null -> OfficeArt.preset(type)
                else -> "rect"
            },
        )
        val picture = e.child("imagedata")?.let { image(it.relAttr("id") ?: it.attr("id")) }
        // The path of a shape of its own kind is not read: only its text is shown.
        val known = e.name != "shape" || (type != null && type != OWN && !OfficeArt.isWordArt(type))
        val plain = type == PICTURE || !known
        val line = if (plain || isOff(e.attr("stroked")) || isOff(e.child("stroke")?.attr("on"))) null else LineStyle(
            (e.attr("strokeweight")?.let { DocxParser.cssLength(it) } ?: 0.75f) * EMU, color(e.attr("strokecolor")) ?: Colors.BLACK,
            dashed = e.child("stroke")?.attr("dashstyle").let { it != null && it != "solid" },
            headArrow = e.child("stroke")?.attr("startarrow").let { it != null && it != "none" },
            tailArrow = e.child("stroke")?.attr("endarrow").let { it != null && it != "none" },
        )
        val fill = if (plain || geometry.preset == "line" || isOff(e.attr("filled")) || isOff(e.child("fill")?.attr("on"))) null else Fill.Solid(color(e.attr("fillcolor")) ?: Colors.WHITE)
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
        val turned = if (style["layout-flow"]?.startsWith("vertical") != true) 0 else if (style["mso-layout-flow-alt"] == "bottom-to-top") -1 else 1
        val anchor = DocxParser.parseCssStyle(e.attr("style"))["v-text-anchor"].orEmpty().let {
            if (it.startsWith("middle")) VAlign.CENTER else if (it.startsWith("bottom")) VAlign.BOTTOM else VAlign.TOP
        }
        out.add(DrawnShape(element, DocxShapes.box(t, geometry, listOf(inset(0, 7.2f), inset(1, 3.6f), inset(2, 7.2f), inset(3, 3.6f)), anchor, turned), text))
    }

    /** The picture [image] of [e] at [t], without what is cut off it. */
    private fun picture(e: XElement, t: Transform, image: ImageData): PictureElement {
        // In parts of the picture, or in 65536ths of it.
        fun crop(side: String) = e.child("imagedata")?.attr("crop$side")?.trim().orEmpty()
            .let { if (it.endsWith("f")) (it.dropLast(1).toFloatOrNull() ?: 0f) / 65536f else it.toFloatOrNull() ?: 0f }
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

        val SHAPES = setOf("shape", "rect", "roundrect", "oval", "line", "group")
    }
}
