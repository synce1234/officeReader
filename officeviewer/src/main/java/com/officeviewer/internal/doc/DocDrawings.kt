package com.officeviewer.internal.doc

import com.officeviewer.internal.Colors
import com.officeviewer.internal.diagram.OfficeArt
import com.officeviewer.internal.docx.DocxShapes
import com.officeviewer.internal.docx.DrawnShape
import com.officeviewer.internal.ole.LE
import com.officeviewer.internal.shape.OldShapes
import com.officeviewer.model.Geometry
import com.officeviewer.model.ImageData
import com.officeviewer.model.PageSetup
import com.officeviewer.model.PictureElement
import com.officeviewer.model.ShapeElement
import com.officeviewer.model.Transform
import com.officeviewer.model.HAlign
import com.officeviewer.model.VAlign
import com.officeviewer.model.WordPlacement
import com.officeviewer.model.WordPlacement.Wrap

/**
 * The shapes of a DOC file that are not in a line of text. A character of the text is where each is anchored: [anchors]
 * says where that is, and by which number the shape is known among the drawings, at [drawings] in [table].
 */
internal class DocDrawings(
    private val wd: ByteArray,
    private val table: ByteArray,
    drawings: Pair<Int, Int>,
    /** The tables of anchors, each with where the text that its positions count from starts. */
    anchors: List<Pair<Pair<Int, Int>, Int>>,
    private val page: PageSetup,
) {
    /** A picture or other shape anchored in the text; [image] is null when there is none to show. */
    class Placed(
        val shape: OfficeArt.Shape,
        val image: ImageData?,
        val widthPt: Float,
        val heightPt: Float,
        val placement: WordPlacement,
        /** Shapes to draw instead of a picture; [texts] are what they have for text, by the numbers the shapes give. */
        val drawn: List<DrawnShape>? = null,
        val texts: List<Int> = emptyList(),
    )

    private class Anchor(val shape: Int, val left: Int, val top: Int, val right: Int, val bottom: Int, val flags: Int)

    /** A shape or, with [children], a group of them that are measured in [area]. */
    private class Node(val shape: OfficeArt.Shape, val area: IntArray?, val children: List<Node>, val order: Int)

    /** A rectangle in points. */
    private class Box(val x: Float, val y: Float, val w: Float, val h: Float)

    private val byPosition = HashMap<Int, Anchor>()
    private val nodes = HashMap<Int, Node>()

    /** The shapes read so far: later ones lie over earlier ones. */
    private var count = 0

    /** Where the entry of each picture of the file is. */
    private val store = ArrayList<Int>()
    private val images = HashMap<Int, ImageData?>()

    /** The properties shapes of the file have that do not say otherwise. */
    private var usual: Map<Int, Int> = emptyMap()

    init {
        for ((at, base) in anchors) readAnchors(at, base)
        if (byPosition.isNotEmpty()) readDrawings(drawings)
    }

    private fun readAnchors(at: Pair<Int, Int>, base: Int) {
        val (fc, lcb) = at
        if (fc < 0 || lcb < 4 + ENTRY || lcb > table.size - fc) return
        val n = (lcb - 4) / ENTRY
        for (i in 0 until n) {
            val p = fc + (n + 1) * 4 + i * ANCHOR
            byPosition[base + LE.i32(table, fc + i * 4)] =
                Anchor(LE.i32(table, p), LE.i32(table, p + 4), LE.i32(table, p + 8), LE.i32(table, p + 12), LE.i32(table, p + 16), LE.u16(table, p + 20))
        }
    }

    private fun readDrawings(at: Pair<Int, Int>) {
        val (fc, lcb) = at
        if (fc < 0 || lcb < 8 || lcb > table.size - fc) return
        val end = fc + lcb
        val shared = OfficeArt.records(table, fc, end).firstOrNull() ?: return
        usual = shared.children().firstOrNull { it.type == PROPERTIES }?.let { OfficeArt.Shape(table, shared.from, shared.end).properties() }.orEmpty()
        for (r in shared.children()) if (r.type == STORE) r.children().filter { it.type == ENTRY_OF_STORE }.forEach { store.add(it.start) }
        // A drawing for the text and one for the headers, each after a byte that says which.
        var p = shared.end + 1
        while (p < end) {
            val drawing = OfficeArt.records(table, p, end).firstOrNull() ?: break
            for (r in drawing.children()) if (r.type == GROUP) node(r, 0)?.children?.forEach { nodes[it.shape.id] = it }
            p = drawing.end + 1
        }
    }

    private fun node(r: OfficeArt.Record, depth: Int): Node? {
        if (r.type == OfficeArt.SHAPE) return Node(OfficeArt.Shape(table, r.from, r.end), null, emptyList(), count++)
        if (r.type != GROUP || depth > MAX_DEPTH) return null
        val parts = r.children().mapNotNull { node(it, depth + 1) }
        // The first says what the group is.
        val own = parts.firstOrNull()?.shape ?: return null
        return Node(own, own.groupArea, parts.drop(1), parts.first().order)
    }

    /** What is anchored at [position] in the text: a shape, or the pictures of a group. */
    fun at(position: Int): List<Placed> {
        val a = byPosition[position] ?: return emptyList()
        val node = nodes[a.shape] ?: return emptyList()
        val box = Box(a.left / 20f, a.top / 20f, (a.right - a.left) / 20f, (a.bottom - a.top) / 20f)
        // What the shape says itself goes before its anchor, made for older versions.
        val hRelative = (node.shape.property(H_RELATIVE) ?: (a.flags shr 1 and 3)).let { H_RELATIVES.getOrNull(it) } ?: "column"
        val vRelative = (node.shape.property(V_RELATIVE) ?: (a.flags shr 3 and 3)).let { V_RELATIVES.getOrNull(it) } ?: "paragraph"
        val hAlign = node.shape.property(H_ALIGN)?.let { H_ALIGNS.getOrNull(it) }
        val vAlign = node.shape.property(V_ALIGN)?.let { V_ALIGNS.getOrNull(it) }
        val grouped = node.children.isNotEmpty()
        if (!node.shape.hidden && (hasShapes(node, 0) || grouped && isTurned(node))) {
            val texts = ArrayList<Int>()
            val drawn = ArrayList<DrawnShape>()
            val frame = OfficeArt.upright(turned(node.shape, box))
            draw(node, frame.copy(x = 0f, y = 0f), null, drawn, texts)
            return listOf(Placed(node.shape, null, frame.w / EMU, frame.h / EMU, placement(node, a, Box(frame.x / EMU, frame.y / EMU, 0f, 0f), hRelative, vRelative, hAlign, vAlign), drawn, texts))
        }
        val whole = if (grouped) aligned(box, hRelative, vRelative, hAlign, vAlign) else box
        val found = ArrayList<Pair<Node, Box>>()
        collect(node, whole, found)
        return found.map { (n, anchored) ->
            // Its anchor is where it is once turned.
            val b = if (n.shape.picture == 0) anchored else OfficeArt.upright(turned(n.shape, anchored)).let { Box(it.x / EMU, it.y / EMU, it.w / EMU, it.h / EMU) }
            Placed(
                n.shape, image(n.shape.picture), b.w, b.h,
                placement(n, a, b, hRelative, vRelative, hAlign.takeUnless { grouped }, vAlign.takeUnless { grouped }, node),
            )
        }
    }

    @Suppress("LongParameterList")
    private fun placement(n: Node, a: Anchor, b: Box, hRelative: String, vRelative: String, hAlign: String?, vAlign: String?, whole: Node = n) = WordPlacement(
        b.x, b.y, hRelative, vRelative, hAlign, vAlign,
        behindText = a.flags and 0x4000 != 0,
        wrap = WRAPS.getOrNull(a.flags shr 5 and 0xF) ?: Wrap.SQUARE,
        wrapText = WRAP_TEXTS.getOrNull(a.flags shr 9 and 0xF) ?: "bothSides",
        distances = DISTANCES.map { (id, usual) -> whole.shape.property(id)?.coerceIn(0, MAX_DISTANCE) ?: usual },
        order = n.order,
        outline = n.shape.wrapOutline,
        // The high half says which bits of the low one count.
        inCell = (whole.shape.property(GROUP_FLAGS) ?: 0) and IN_CELL != IN_CELL_GIVEN,
    )

    // ---------------------------------------------------------------- shapes

    /** Whether there is more to show of [n] than pictures. */
    private fun hasShapes(n: Node, depth: Int): Boolean =
        if (n.area != null) depth <= MAX_DEPTH && n.children.any { hasShapes(it, depth + 1) } else !n.shape.hidden && n.shape.picture == 0 && !isLeftOut(n.shape)

    /** Whether [n] or a group in it is turned or mirrored with all that is in it. */
    private fun isTurned(n: Node): Boolean =
        n.area != null && (n.shape.rotation != 0f || n.shape.flips.first || n.shape.flips.second || n.children.any { isTurned(it) })

    private fun isLeftOut(s: OfficeArt.Shape) = s.type == PICTURE_FRAME || OldShapes.isWordArt(s.type) && s.letters == null

    /** [shape] at [box] in EMU, as its file says. */
    private fun turned(shape: OfficeArt.Shape, box: Box) = Transform(box.x * EMU, box.y * EMU, box.w * EMU, box.h * EMU, shape.rotation, shape.flips.first, shape.flips.second)

    /** Adds what is in [n], which is at [at], in a group that is turned or mirrored as [group] says. */
    private fun draw(n: Node, at: Transform, group: Transform?, out: MutableList<DrawnShape>, texts: MutableList<Int>) {
        if (n.shape.hidden) return
        val area = n.area
        if (area != null) {
            val w = area[2].toFloat() - area[0]
            val h = area[3].toFloat() - area[1]
            if (w <= 0 || h <= 0) return
            val inner = ArrayList<DrawnShape>()
            for (c in n.children) {
                val r = c.shape.groupAnchor ?: continue
                val x = at.x + (r[0].toFloat() - area[0]) / w * at.w
                val y = at.y + (r[1].toFloat() - area[1]) / h * at.h
                val own = Transform(x, y, (r[2].toFloat() - r[0]) / w * at.w, (r[3].toFloat() - r[1]) / h * at.h, c.shape.rotation, c.shape.flips.first, c.shape.flips.second)
                draw(c, OfficeArt.upright(own), at.takeIf { it.rotation != 0f || it.flipH || it.flipV }, inner, texts)
            }
            out.addAll(if (group == null) inner else inner.map { it.turnedWith(group) })
            return
        }
        val s = n.shape
        val drawn = shape(s, at, texts) ?: return
        out.add(if (group == null) drawn else drawn.turnedWith(group))
    }

    private fun shape(s: OfficeArt.Shape, at: Transform, texts: MutableList<Int>): DrawnShape? {
        if (s.picture > 0) {
            val (left, top, right, bottom) = s.crops
            return image(s.picture)?.let { DrawnShape(PictureElement(at, it, left, top, right, bottom)) }
        }
        if (isLeftOut(s)) return null
        val own = s.properties()
        val all = usual + own
        s.letters?.let { text ->
            val look = DocxShapes.Letters(
                text, s.lettersFont, s.lettersBold, s.lettersItalic, LETTERS_ALIGNS[all[0x00C2] ?: 1] ?: HAlign.CENTER,
                OfficeArt.fill(own, all, usual[0x01BF], SCHEME, true, ::image), OfficeArt.line(own, all, usual[0x01FF], SCHEME, true),
            )
            return DocxShapes.wordArt(at, OldShapes.wordArt(s.type, s.adjust), look)
        }
        val paths = s.paths(at.w, at.h)
        val geometry = if (paths.isNotEmpty()) Geometry("custom", paths = paths) else OldShapes.geometry(s.type, s.adjust, at.w, at.h)
        val preset = geometry.preset
        // Of a shape of its own kind whose path is not read only the text is shown.
        val known = paths.isNotEmpty() || s.type != 0
        val fill = if (!known || OfficeArt.isLine(preset)) null else OfficeArt.fill(own, all, usual[0x01BF], SCHEME, true, ::image)
        val line = if (!known) null else OfficeArt.line(own, all, usual[0x01FF], SCHEME, true)
        val element = ShapeElement(at, geometry, fill, line, null)
        if (s.text ushr 16 == 0) return DrawnShape(element)
        fun inset(id: Int, usual: Float) = (all[id]?.toFloat() ?: usual) / EMU
        val insets = listOf(inset(0x0081, 91440f), inset(0x0082, 45720f), inset(0x0083, 91440f), inset(0x0084, 45720f))
        val anchor = when (all[0x0087] ?: 0) {
            1, 4 -> VAlign.CENTER
            2, 5, 7, 9 -> VAlign.BOTTOM
            else -> VAlign.TOP
        }
        val turned = when (all[0x0088] ?: 0) {
            1, 3, 5 -> 1
            2 -> -1
            else -> 0
        }
        texts.add(s.text)
        return DrawnShape(element, DocxShapes.box(at, geometry, insets, anchor, turned), texts.size - 1)
    }

    /** A group is aligned as a whole: where that puts it. */
    private fun aligned(b: Box, hRelative: String, vRelative: String, hAlign: String?, vAlign: String?): Box {
        val width = if (hRelative == "page") page.widthPt else page.contentWidthPt
        val height = when (vRelative) {
            "page" -> page.heightPt
            "margin" -> page.contentHeightPt
            else -> 0f
        }
        val x = when (hAlign) {
            "left" -> 0f
            "center" -> (width - b.w) / 2
            "right" -> width - b.w
            else -> b.x
        }
        val y = when (vAlign) {
            "top" -> 0f
            "center" -> (height - b.h) / 2
            "bottom" -> height - b.h
            else -> b.y
        }
        return Box(x, y, b.w, b.h)
    }

    private fun collect(n: Node, box: Box, out: MutableList<Pair<Node, Box>>, inGroup: Boolean = false) {
        if (n.shape.hidden) return
        val area = n.area
        if (area == null) {
            // One that is not in a group may be an object without its picture.
            if ((n.shape.picture > 0 || !inGroup) && box.w > 0 && box.h > 0) out.add(n to box)
            return
        }
        val w = area[2].toFloat() - area[0]
        val h = area[3].toFloat() - area[1]
        if (w <= 0 || h <= 0) return
        for (c in n.children) {
            val r = c.shape.groupAnchor ?: continue
            val x = box.x + (r[0].toFloat() - area[0]) / w * box.w
            val y = box.y + (r[1].toFloat() - area[1]) / h * box.h
            collect(c, Box(x, y, (r[2].toFloat() - r[0]) / w * box.w, (r[3].toFloat() - r[1]) / h * box.h), out, inGroup = true)
        }
    }

    /** Picture [number]: in its entry, or in the main stream where that says. */
    private fun image(number: Int): ImageData? = images.getOrPut(number) {
        val p = store.getOrNull(number - 1) ?: return@getOrPut null
        val header = 36 + LE.u8(table, p + 8 + 33)
        if (LE.i32(table, p + 4) > header) return@getOrPut Blip.decode(table, p + 8 + header)
        val at = LE.i32(table, p + 8 + 28)
        if (at < 0) null else Blip.decode(wd, at)
    }

    private companion object {
        private const val GROUP_FLAGS = 0x03BF

        /** Whether a shape is placed in its table cell, and whether it says so; it is when it does not. */
        private const val IN_CELL = 0x80008000.toInt()
        private const val IN_CELL_GIVEN = 0x80000000.toInt()

        const val ANCHOR = 26
        const val ENTRY = 4 + ANCHOR
        const val MAX_DEPTH = 32

        /** How WordArt is aligned when it is not in the middle, by number. */
        val LETTERS_ALIGNS = mapOf(2 to HAlign.LEFT, 3 to HAlign.RIGHT)

        const val STORE = 0xF001
        const val ENTRY_OF_STORE = 0xF007
        const val GROUP = 0xF003
        const val PROPERTIES = 0xF00B
        const val PICTURE_FRAME = 75
        const val EMU = 12700f

        /** What the numbered colors are: those of the paper, the text, a shadow, a title and a fill. */
        val SCHEME = intArrayOf(Colors.WHITE, Colors.BLACK, Colors.rgb(0x80, 0x80, 0x80), Colors.BLACK, Colors.WHITE)

        const val H_ALIGN = 0x038F
        const val H_RELATIVE = 0x0390
        const val V_ALIGN = 0x0391
        const val V_RELATIVE = 0x0392

        // Inside and outside are the left and the right of odd pages.
        val H_ALIGNS = listOf(null, "left", "center", "right", "left", "right")
        val V_ALIGNS = listOf(null, "top", "center", "bottom", "top", "bottom")
        val H_RELATIVES = listOf("margin", "page", "column", "character")
        val V_RELATIVES = listOf("margin", "page", "paragraph", "line")

        val WRAPS = listOf(Wrap.SQUARE, Wrap.TOP_AND_BOTTOM, Wrap.SQUARE, Wrap.NONE, Wrap.TIGHT, Wrap.THROUGH)
        val WRAP_TEXTS = listOf("bothSides", "left", "right", "largest")

        /** The properties for the distances of text on the left, top, right and bottom, and what they usually are. */
        val DISTANCES = listOf(0x0384 to 114300, 0x0385 to 0, 0x0386 to 114300, 0x0387 to 0)

        /** 22 inches, the most Word allows. */
        const val MAX_DISTANCE = 22 * 914400
    }
}
