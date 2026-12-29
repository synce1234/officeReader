package com.officeviewer

import com.officeviewer.DocDrawing.Anchor
import com.officeviewer.DocDrawing.Companion.PICTURE_FRAME
import com.officeviewer.DocDrawing.Companion.RECTANGLE
import com.officeviewer.DocDrawing.Companion.container
import com.officeviewer.DocDrawing.Companion.flags
import com.officeviewer.DocDrawing.Companion.group
import com.officeviewer.DocDrawing.Companion.ints
import com.officeviewer.DocDrawing.Companion.shape
import com.officeviewer.DocDrawing.Companion.shorts
import com.officeviewer.model.Fill
import com.officeviewer.model.LineStyle
import com.officeviewer.model.PathCommand
import com.officeviewer.model.PictureElement
import com.officeviewer.model.ShapeElement
import com.officeviewer.model.TextWrap
import com.officeviewer.model.VAlign
import com.officeviewer.model.WordBlock
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordDrawing
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.withTextBoxes
import org.junit.Assert.assertEquals
import org.junit.Assert.assertNull
import org.junit.Assert.assertTrue
import org.junit.Rule
import org.junit.Test
import org.junit.rules.TemporaryFolder
import java.io.File
import java.util.Base64
import kotlin.random.Random

/** Shapes and text boxes of DOC files. The files are put together by [DocDrawing] as [MS-DOC] says, not by Word. */
class DocShapeTest {
    @get:Rule
    val tmp = TemporaryFolder()

    private val png = Base64.getDecoder().decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==")

    private fun resource(name: String): File = File(javaClass.classLoader!!.getResource(name)!!.toURI())

    // The text is "Nội dung chính.", with a space at 3 and at 8. Its header is "Đầu trang Báo cáo", with one at 3.
    private fun drawing() = DocDrawing(resource("header_footer97.doc"))
    private fun DocDrawing.read() = OfficeReader.read(write(tmp.root.resolve("shapes.doc"))) as WordDocument
    private fun floats(blocks: List<WordBlock>) = blocks.filterIsInstance<WordParagraph>().flatMap { it.inlines }.filterIsInstance<WordInline.Floating>()
    private fun DocDrawing.float() = floats(read().blocks).single()
    private fun plain(b: WordBlock) = (b as WordParagraph).inlines.filterIsInstance<WordInline.Text>().joinToString("") { it.text }
    private fun WordDrawing.elements() = layers.flatMap { l -> l.shapes.elements }
    private fun WordDrawing.texts() = layers.filter { it.box != null }.map { l -> l.blocks.map(::plain) }

    /** The places of the shapes in the drawing, in points: left, top, width and height. */
    private fun WordDrawing.boxes() = layers.flatMap { l -> l.shapes.elements.map { e -> listOf(l.xPt + e.xf.x / 12700, l.yPt + e.xf.y / 12700, e.xf.w / 12700, e.xf.h / 12700).map { Math.round(it * 100) / 100f } } }

    private companion object {
        const val TEXT_BOX = 202
        const val TEXT = 0x0080
        const val FILL = 0x0181
        const val LINE = 0x01C0
    }

    @Test
    fun textBoxHasItsTextAndLook() {
        val d = drawing()
        val text = d.text("Dòng một\rDòng hai")
        val f = d.place(
            Anchor(3, 1026, 200, 400, 4200, 2400, flags(wrap = 2)),
            shape(1026, TEXT_BOX, TEXT to text, 0x0081 to 127000, 0x0087 to 1, FILL to 0xCCFFFF, LINE to 0x0000FF, 0x01CB to 25400),
        ).float()
        assertEquals(listOf(10f, 20f, 200f, 100f), listOf(f.xPt, f.yPt, f.widthPt, f.heightPt))
        assertEquals(TextWrap.Kind.SQUARE, f.wrap!!.kind)
        val s = f.drawing!!.elements().single() as ShapeElement
        assertEquals(0xFFFFFFCC.toInt(), (s.fill as Fill.Solid).color)
        assertEquals(0xFFFF0000.toInt() to 25400f, s.line!!.color to s.line!!.widthEmu)
        assertEquals(listOf(listOf("Dòng một", "Dòng hai")), f.drawing!!.texts())
        val box = f.drawing!!.layers.single().box!!
        assertEquals(listOf(10f, 3.6f, 7.2f, 3.6f), listOf(box.insetLeftPt, box.insetTopPt, box.insetRightPt, box.insetBottomPt))
        assertEquals(VAlign.CENTER, box.anchor)
        assertEquals("the text is in the box only", listOf("Nộidung chính.", "Dòng một", "Dòng hai"), d.read().blocks.withTextBoxes().map(::plain))
    }

    @Test
    fun textKeepsItsFormat() {
        val d = DocDrawing(resource("mau_word97.doc"))
        val body = (OfficeReader.read(resource("mau_word97.doc")) as WordDocument).blocks.filterIsInstance<WordParagraph>()
        val bold = body.flatMap { it.inlines }.filterIsInstance<WordInline.Text>().first { it.props.bold && it.text.length > 2 }
        val at = d.text.indexOf(bold.text)
        val text = d.text("", same = at until at + bold.text.length)
        val f = d.place(Anchor(d.text.lastIndexOf(' '), 1026, 0, 0, 4000, 2000, flags()), shape(1026, TEXT_BOX, TEXT to text)).float()
        val shown = (f.drawing!!.layers.single().blocks.single() as WordParagraph).inlines.filterIsInstance<WordInline.Text>().first()
        assertEquals(bold.text, shown.text)
        assertTrue(shown.props.bold)
        assertEquals(bold.props.sizePt, shown.props.sizePt)
    }

    @Test
    fun shapesLookAsUsualWhereTheyDoNotSay() {
        val d = drawing()
        d.place(Anchor(3, 1026, 0, 0, 2000, 1000, flags()), shape(1026, 3))
        d.place(Anchor(8, 1027, 0, 0, 2000, 0, flags()), shape(1027, 20, 0x01D1 to 1, 0x01CE to 6, flags = 0xA00 or 0x80))
        val (oval, line) = floats(d.read().blocks).map { it.drawing!!.elements().single() as ShapeElement }
        assertEquals("ellipse", oval.geometry.preset)
        assertEquals(0xFFFFFFFF.toInt(), (oval.fill as Fill.Solid).color)
        assertEquals(0xFF000000.toInt() to 9525f, oval.line!!.color to oval.line!!.widthEmu)
        assertEquals("line", line.geometry.preset)
        assertNull(line.fill)
        assertTrue(line.line!!.tailArrow && line.line!!.dashed && line.xf.flipV)
        val none = drawing()
        val bare = none.place(Anchor(3, 1026, 0, 0, 2000, 1000, flags()), shape(1026, 1, 0x01BF to 0x100000, 0x01FF to 0x80000)).float().drawing!!.elements().single() as ShapeElement
        assertNull(bare.fill)
        assertNull(bare.line)
    }

    @Test
    fun textRunsOnFromBoxToBox() {
        val d = drawing()
        val text = d.text("Phần đầu phần sau", breaks = listOf(9))
        d.place(Anchor(3, 1026, 0, 0, 2000, 1000, flags()), shape(1026, TEXT_BOX, TEXT to text))
        d.place(Anchor(8, 1027, 0, 0, 2000, 1000, flags()), shape(1027, TEXT_BOX, TEXT to text + 1))
        val texts = listOf(listOf(listOf("Phần đầu ")), listOf(listOf("phần sau")))
        assertEquals(texts, floats(d.read().blocks).map { it.drawing!!.texts() })
        assertEquals("in a converted copy", texts, floats((OfficeReader.read(d.converted()) as WordDocument).blocks).map { it.drawing!!.texts() })
    }

    @Test
    fun textBoxesOfHeadersHaveTextsOfTheirOwn() {
        val d = drawing()
        val body = d.text("Trong thân")
        val head = d.text("Trong đầu trang", header = true)
        assertEquals(body, head)
        d.place(Anchor(3, 1026, 0, 0, 2000, 1000, flags()), shape(1026, TEXT_BOX, TEXT to body))
        d.place(Anchor(3, 2050, 0, 0, 2000, 1000, flags(), header = true), shape(2050, TEXT_BOX, TEXT to head))
        val doc = d.read()
        assertEquals(listOf(listOf("Trong thân")), floats(doc.blocks).single().drawing!!.texts())
        assertEquals(listOf(listOf("Trong đầu trang")), floats(doc.header).single().drawing!!.texts())
    }

    @Test
    fun groupsKeepTheirLayout() {
        val d = drawing()
        val n = d.picture(png)
        val text = d.text("Nhóm")
        fun whole(vararg properties: Pair<Int, Int>) = container(
            0xF003,
            group(1026, intArrayOf(0, 0, 1000, 1000), properties = properties) + shape(1027, RECTANGLE, child = intArrayOf(0, 0, 500, 500)) +
                shape(1028, PICTURE_FRAME, 0x4104 to n, child = intArrayOf(500, 500, 1000, 1000)) + shape(1029, 3, TEXT to text, child = intArrayOf(500, 0, 1000, 500)),
        )
        val f = d.place(Anchor(3, 1026, 200, 400, 4200, 2400, flags()), whole()).float()
        assertEquals(listOf(200f, 100f), listOf(f.widthPt, f.heightPt))
        assertEquals(listOf(listOf(0f, 0f, 100f, 50f), listOf(100f, 50f, 100f, 50f), listOf(100f, 0f, 100f, 50f)), f.drawing!!.boxes())
        assertTrue(f.drawing!!.elements()[1] is PictureElement)
        assertEquals(listOf(listOf("Nhóm")), f.drawing!!.texts())

        // Turned upside down, what was at the left top is at the right bottom.
        val t = drawing()
        t.picture(png)
        t.text("Nhóm")
        val turned = t.place(Anchor(3, 1026, 200, 400, 4200, 2400, flags()), whole(0x0004 to (180 shl 16))).float().drawing!!
        assertEquals(listOf(100f, 50f, 100f, 50f), turned.boxes()[0])
        assertEquals(180f, turned.layers.last().box!!.rotation)
    }

    @Test
    fun shapesOnTheirSideAreKeptAsTheyStand() {
        val f = drawing().let { d -> d.place(Anchor(3, 1026, 0, 0, 1000, 4000, flags()), shape(1026, 13, 0x0004 to (90 shl 16))).float() }
        val e = f.drawing!!.elements().single()
        assertEquals("rightArrow", (e as ShapeElement).geometry.preset)
        assertEquals(90f, e.xf.rotation)
        assertEquals(listOf(200f, 50f), listOf(f.widthPt, f.heightPt))
        assertEquals(listOf(-75f, 75f), listOf(f.xPt, f.yPt))
    }

    @Test
    fun pathsOfOwnShapesAreRead() {
        fun f(segments: IntArray): ShapeElement {
            val points = shorts(4, 4, 8) + ints(0, 0, 100, 0, 100, 50, 0, 50)
            val kinds = shorts(segments.size, segments.size, 2) + shorts(*segments)
            return drawing().let { d ->
                d.place(
                    Anchor(3, 1026, 0, 0, 2000, 1000, flags()),
                    shape(1026, 0, 0x0142 to 100, 0x0143 to 50, 0xC145 to points.size, 0xC146 to kinds.size, complex = points + kinds),
                ).float().drawing!!.elements().single() as ShapeElement
            }
        }
        // To the first point, a line to the second, a curve would need three more; here two lines and the end.
        val path = f(intArrayOf(0x4000, 0x0003, 0x6001, 0x8000)).geometry.paths.single()
        assertEquals(100f to 50f, path.w to path.h)
        assertEquals(
            listOf(PathCommand.MoveTo(0f, 0f), PathCommand.LineTo(100f, 0f), PathCommand.LineTo(100f, 50f), PathCommand.LineTo(0f, 50f), PathCommand.Close),
            path.commands,
        )
        // Points that are not there: nothing is drawn rather than something else.
        val broken = f(intArrayOf(0x4000, 0x2005, 0x8000))
        assertTrue(broken.geometry.paths.isEmpty() && broken.fill == null && broken.line == null)
    }

    /** The shape of [type] with [properties], 100 by 50 points. */
    private fun DocDrawing.one(type: Int, vararg properties: Pair<Int, Int>, complex: ByteArray = ByteArray(0)): ShapeElement =
        place(Anchor(3, 1026, 0, 0, 2000, 1000, flags()), shape(1026, type, *properties, complex = complex)).float().drawing!!.elements().single() as ShapeElement

    private fun formula(kind: Int, a: Int, b: Int, c: Int, calculated: Int = 0) = shorts(kind or (calculated shl 13), a, b, c)

    /** A quarter of a circle from a formula, and lines to points from formulas of the adjust value. */
    private fun ownShape(vararg adjust: Pair<Int, Int>): ShapeElement {
        val points = shorts(6, 6, 8) + ints(0x80000000.toInt(), 0, 100, 0x80000001.toInt(), 50, 50, 50, 50, 0, 90 * 65536, 0, 0)
        val kinds = shorts(7, 7, 2) + shorts(0x4000, 0x0001, 0x8000, 0xA203, 0xAA00, 0x8000, 0x8000)
        // The adjust value, and the width without the value of the first formula.
        val guides = shorts(2, 2, 8) + formula(0, 0x0147, 0, 0, calculated = 1) + formula(0, 0x0142, 0, 0x0400, calculated = 5)
        return drawing().one(
            0, 0x0142 to 100, 0x0143 to 100, *adjust, 0xC145 to points.size, 0xC146 to kinds.size, 0xC156 to guides.size, complex = points + kinds + guides,
        )
    }

    @Test
    fun ownShapesWithFormulasAndArcsAreRead() {
        val (lines, arc) = ownShape(0x0147 to 30).geometry.paths
        assertEquals(listOf(PathCommand.MoveTo(30f, 0f), PathCommand.LineTo(100f, 70f)), lines.commands)
        assertEquals(PathCommand.MoveTo(100f, 50f), arc.commands[0])
        val end = arc.commands[1] as PathCommand.CubicTo
        assertEquals("against the clock, to the top", 50 to 0, Math.round(end.x3) to Math.round(end.y3))
        assertEquals(listOf(true, false), listOf(lines.filled, arc.filled))
        // Without a value of its own it is 0.
        assertEquals(PathCommand.MoveTo(0f, 0f), ownShape().geometry.paths[0].commands[0])
    }

    @Test
    fun usualShapesAreAdjusted() {
        fun g(type: Int, vararg adjust: Int) = drawing().one(type, *adjust.mapIndexed { i, v -> 0x0147 + i to v }.toTypedArray()).geometry
        // The numbers of MSOSPT in MS-ODRAW.
        assertEquals(listOf("callout1", "leftRightUpArrow", "actionButtonBlank", "actionButtonMovie"), listOf(178, 182, 189, 200).map { g(it).preset })
        // Of a shape twice as wide as high a quarter of the width is half the shorter side.
        assertEquals(mapOf("adj" to 50000f), g(7, 5400).adjust)
        assertEquals(mapOf("adj1" to 50000f, "adj2" to 100000f), g(13, 10800, 5400).adjust)
        // The tip of a balloon is measured from the middle.
        assertEquals(mapOf("adj1" to -50000f, "adj2" to 100000f), g(61, 0, 32400).adjust)
        // Half a ring, a quarter of the size thick.
        assertEquals(mapOf("adj1" to 180 * 60000f, "adj2" to 0f, "adj3" to 25000f), g(95, 180 * 65536, 5400).adjust)
        // The long side is at the top.
        assertEquals(listOf(PathCommand.MoveTo(0f, 0f), PathCommand.LineTo(21600f, 0f), PathCommand.LineTo(16200f, 21600f)), g(8, 5400).paths.single().commands.take(3))
    }

    @Test
    fun convertedOwnShapesKeepTheirPaths() {
        val d = drawing()
        val points = shorts(3, 3, 8) + ints(0, 0, 100, 0x80000000.toInt(), 0, 100)
        val guides = shorts(1, 1, 8) + formula(1, 0x0147, 1, 3, calculated = 1)
        d.place(
            Anchor(3, 1026, 0, 0, 2000, 1000, flags()),
            shape(1026, 0, 0x0142 to 100, 0x0143 to 100, 0x0147 to 100, 0xC145 to points.size, 0xC156 to guides.size, complex = points + guides),
        )
        val path = (floats((OfficeReader.read(d.converted()) as WordDocument).blocks).single().drawing!!.elements().single() as ShapeElement).geometry.paths.single()
        val to = path.commands[1] as PathCommand.LineTo
        // A third of the way down, though the numbers of the file are whole ones.
        assertEquals(1f / 3, to.y / path.h, 0.001f)
        assertEquals(1f, to.x / path.w, 0.001f)
    }

    @Test
    fun wordArtIsReadAndConverted() {
        fun utf16(s: String) = (s + "\u0000").toByteArray(Charsets.UTF_16LE)
        val text = utf16("Xin chào\r\nbạn")
        val font = utf16("Impact")
        val d = drawing()
        d.place(
            Anchor(3, 1026, 0, 0, 4000, 1600, flags()),
            shape(
                1026, 156, 0xC0C0 to text.size, 0xC0C5 to font.size, 0x00FF to 0x00200020, 0x0147 to 2000, 0x0180 to 7, FILL to 0x0000FF, 0x0183 to 0xFF0000,
                LINE to 0x00FF00, 0x01CB to 19050, complex = text + font,
            ),
        )
        for (doc in listOf(d.read(), OfficeReader.read(d.converted()) as WordDocument)) {
            val layer = floats(doc.blocks).single().drawing!!.layers.single()
            assertEquals("textWave1", layer.box!!.art!!.warp)
            assertEquals(2000 / 21600f * 100000, layer.box!!.art!!.adjust.getValue("adj1"), 1f)
            assertEquals(listOf(200f, 80f), listOf(layer.box!!.widthPt, layer.box!!.heightPt))
            assertEquals(listOf("Xin chào", "bạn"), layer.blocks.map(::plain))
            val look = ((layer.blocks[0] as WordParagraph).inlines.single() as WordInline.Text).props
            assertEquals(listOf("Impact", true, false), listOf(look.fontFamily, look.bold, look.italic))
            assertEquals(LineStyle(19050f, 0xFF00FF00.toInt()), look.effect!!.outline)
            assertEquals(listOf(0f to 0xFFFF0000.toInt(), 1f to 0xFF0000FF.toInt()), look.effect!!.fill!!.stops)
        }
    }

    private fun DocDrawing.converted(): File =
        tmp.root.resolve("shapes.docx").also { OfficeWriter.convert(write(tmp.root.resolve("shapes.doc")), it) }

    /** All there is to see of [f]. */
    private fun look(f: WordInline.Floating): List<Any?> = listOf(f.xPt, f.yPt, f.widthPt, f.heightPt, f.hRelative, f.vRelative, f.hAlign, f.vAlign, f.behindText, f.wrap) +
        f.drawing!!.boxes() + f.drawing!!.texts() + f.drawing!!.layers.map { l -> l.box?.let { b -> listOf(b.insetLeftPt, b.insetTopPt, b.insetRightPt, b.insetBottomPt, b.rotation).map { Math.round(it * 100) } + b.anchor } } +
        f.drawing!!.elements().map { e ->
            val turns = listOf(e.xf.rotation, e.xf.flipH, e.xf.flipV)
            if (e is ShapeElement) {
                listOf(turns, e.geometry.preset, e.geometry.paths.map { it.commands }, e.fill, e.line)
            } else {
                listOf(turns, (e as PictureElement).image.bytes.toList())
            }
        }

    @Test
    fun convertedShapesLookTheSame() {
        val d = drawing()
        val n = d.picture(png)
        val one = d.text("Hộp chữ\rDòng hai")
        val two = d.text("Trong nhóm")
        val head = d.text("Đầu trang", header = true)
        d.place(
            Anchor(3, 1026, 200, 400, 4200, 2400, flags(h = 1, v = 1, wrap = 2)),
            shape(1026, 3, TEXT to one, 0x0081 to 127000, 0x0087 to 2, 0x0088 to 2, FILL to 0xCCFFFF, LINE to 0xFF, 0x01CB to 25400, 0x01CE to 6, 0x0004 to (30 shl 16)),
        )
        val points = shorts(3, 3, 8) + ints(0, 0, 100, 25, 0, 50)
        val kinds = shorts(4, 4, 2) + shorts(0x4000, 0x0002, 0x6001, 0x8000)
        d.place(
            Anchor(8, 1030, 0, 0, 4000, 2000, flags(behind = true)),
            container(
                0xF003,
                group(1030, intArrayOf(0, 0, 1000, 1000), properties = arrayOf(0x0004 to (90 shl 16))) + shape(1031, 20, 0x01D1 to 1, child = intArrayOf(0, 0, 500, 500), flags = 0xA40) +
                    shape(1032, PICTURE_FRAME, 0x4104 to n, child = intArrayOf(500, 500, 1000, 1000)) + shape(1033, 2, TEXT to two, child = intArrayOf(500, 0, 1000, 500)) +
                    shape(1034, 0, 0x0142 to 100, 0x0143 to 50, 0xC145 to points.size, 0xC146 to kinds.size, child = intArrayOf(0, 500, 500, 1000), complex = points + kinds),
            ),
        )
        d.place(Anchor(3, 2050, 0, 0, 2000, 1000, flags(), header = true), shape(2050, TEXT_BOX, TEXT to head))
        val old = d.read()
        val new = OfficeReader.read(d.converted()) as WordDocument
        assertEquals(2, floats(new.blocks).size)
        floats(old.blocks).zip(floats(new.blocks)).forEach { (a, b) -> look(a).zip(look(b)).forEach { (x, y) -> assertEquals(x, y) } }
        assertEquals(look(floats(old.header).single()), look(floats(new.header).single()))
    }

    @Test
    fun damagedFilesStillOpen() {
        val d = drawing()
        val text = d.text("Chữ trong hộp", breaks = listOf(4))
        d.place(Anchor(3, 1026, 0, 0, 2000, 1000, flags()), container(0xF003, group(1026, intArrayOf(0, 0, 10, 10)) + shape(1027, TEXT_BOX, TEXT to text, child = intArrayOf(0, 0, 10, 10))))
        d.place(Anchor(8, 1028, 0, 0, 2000, 1000, flags()), shape(1028, TEXT_BOX, TEXT to 0x7FFF0000))
        assertEquals(listOf(listOf(emptyList<String>())), floats(d.read().blocks).drop(1).map { it.drawing!!.texts() })
        val good = tmp.root.resolve("shapes.doc").readBytes()
        val rnd = Random(7)
        // Where what is added ends up is in the later part of the file.
        repeat(400) {
            val bad = good.copyOf()
            repeat(rnd.nextInt(1, 12)) { bad[rnd.nextInt(bad.size / 3, bad.size)] = rnd.nextInt(256).toByte() }
            val file = tmp.root.resolve("bad.doc").also { it.writeBytes(bad) }
            try {
                OfficeReader.read(file)
            } catch (_: OfficeReadException) {
                // Said to be damaged.
            }
        }
    }
}
