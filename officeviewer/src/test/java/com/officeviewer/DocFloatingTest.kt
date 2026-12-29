package com.officeviewer

import com.officeviewer.DocDrawing.Anchor
import com.officeviewer.DocDrawing.Companion.PICTURE_FRAME
import com.officeviewer.DocDrawing.Companion.RECTANGLE
import com.officeviewer.DocDrawing.Companion.container
import com.officeviewer.DocDrawing.Companion.flags
import com.officeviewer.DocDrawing.Companion.group
import com.officeviewer.DocDrawing.Companion.shape
import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.diagram.OfficeArt
import com.officeviewer.internal.ole.CompoundFile
import com.officeviewer.internal.ole.LE
import com.officeviewer.model.TextWrap
import com.officeviewer.model.WordBlock
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.WrapPoint
import org.junit.Assert.assertArrayEquals
import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertNotNull
import org.junit.Assert.assertNull
import org.junit.Assert.assertTrue
import org.junit.Rule
import org.junit.Test
import org.junit.rules.TemporaryFolder
import java.io.File
import java.util.Base64
import kotlin.random.Random

/** Pictures floating over or under the text of DOC files. The files are put together by [DocDrawing], not by Word. */
class DocFloatingTest {
    @get:Rule
    val tmp = TemporaryFolder()

    private val png = Base64.getDecoder().decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==")

    private fun resource(name: String): File = File(javaClass.classLoader!!.getResource(name)!!.toURI())

    // The text is "Nội dung chính.", with a space at 3 and at 8. Its header is "Đầu trang Báo cáo", with one at 3.
    private fun drawing() = DocDrawing(resource("header_footer97.doc"))
    private fun DocDrawing.read() = OfficeReader.read(write(tmp.root.resolve("floating.doc"))) as WordDocument

    private fun objects(blocks: List<WordBlock>) = blocks.filterIsInstance<WordParagraph>().flatMap { it.inlines }
        .filter { it !is WordInline.Text && it !is WordInline.Field }

    private fun DocDrawing.floats() = objects(read().blocks).map { it as WordInline.Floating }

    private fun box(f: WordInline.Floating) = listOf(f.xPt, f.yPt, f.widthPt, f.heightPt)

    @Test
    fun pictureIsWhereItsAnchorSays() {
        for ((flags, relative) in listOf(
            flags(h = 0, v = 0) to ("margin" to "margin"),
            flags(h = 1, v = 1) to ("page" to "page"),
            flags(h = 2, v = 2) to ("column" to "paragraph"),
        )) {
            val d = drawing()
            val f = d.place(Anchor(3, 1026, 200, -400, 2200, 600, flags), shape(1026, PICTURE_FRAME, 0x4104 to d.picture(png))).floats().single()
            assertArrayEquals(png, f.image!!.bytes)
            assertEquals(listOf(10f, -20f, 100f, 50f), box(f))
            assertEquals(relative, f.hRelative to f.vRelative)
            assertNull(f.hAlign)
            assertNull(f.vAlign)
            assertFalse(f.behindText)
        }
    }

    @Test
    fun whatTheShapeSaysOfItsPlaceWins() {
        val d = drawing()
        val n = d.picture(png)
        d.place(Anchor(3, 1026, 0, 0, 2000, 1000, flags()), shape(1026, PICTURE_FRAME, 0x4104 to n, 0x038F to 2, 0x0390 to 0, 0x0391 to 3, 0x0392 to 1))
        d.place(Anchor(8, 1027, 0, 0, 2000, 1000, flags(behind = true)), shape(1027, PICTURE_FRAME, 0x4104 to n, 0x038F to 3, 0x0390 to 1, 0x0391 to 2, 0x0392 to 0))
        val (a, b) = d.floats()
        assertEquals(listOf("center", "margin", "bottom", "page"), listOf(a.hAlign, a.hRelative, a.vAlign, a.vRelative))
        assertEquals(listOf("right", "page", "center", "margin"), listOf(b.hAlign, b.hRelative, b.vAlign, b.vRelative))
        assertEquals(listOf(false, true), listOf(a.behindText, b.behindText))
    }

    @Test
    fun textGoesAroundPictures() {
        val kinds = listOf(1 to TextWrap.Kind.TOP_AND_BOTTOM, 2 to TextWrap.Kind.SQUARE)
        for ((wrap, kind) in kinds) for ((side, sides) in TextWrap.Sides.entries.withIndex()) {
            val d = drawing()
            // 5 points away on the left, and as far as is usual on the other sides.
            val s = shape(1026, PICTURE_FRAME, 0x4104 to d.picture(png), 0x0384 to 63500)
            val f = d.place(Anchor(3, 1026, 200, 0, 2200, 1000, flags(wrap = wrap) or (side shl 9)), s).floats().single()
            assertEquals(listOf(10f, 0f, 100f, 50f), box(f))
            assertEquals(TextWrap(kind, sides, 5f, 0f, 9f, 0f), f.wrap)
            assertEquals(f.wrap, (objects((OfficeReader.read(d.converted()) as WordDocument).blocks).single() as WordInline.Floating).wrap.let { if (kind == TextWrap.Kind.SQUARE) it else it!!.copy(sides = sides) })
        }
        val d = drawing()
        assertNull(d.place(Anchor(3, 1026, 0, 0, 2000, 1000, flags()), shape(1026, PICTURE_FRAME, 0x4104 to d.picture(png))).floats().single().wrap)
    }

    @Test
    fun pictureOfTheHeaderIsShown() {
        val d = drawing()
        d.place(Anchor(3, 2050, 0, 0, 2000, 1000, flags(h = 1, v = 1, behind = true), header = true), shape(2050, PICTURE_FRAME, 0x4104 to d.picture(png)))
        val doc = d.read()
        assertTrue(objects(doc.blocks).isEmpty())
        val f = objects(doc.header).single() as WordInline.Floating
        assertEquals(listOf(0f, 0f, 100f, 50f), box(f))
        assertTrue(f.behindText)
    }

    @Test
    fun picturesOfAGroupAreWhereTheyAreInIt() {
        val d = drawing()
        val n = d.picture(png)
        val inner = container(0xF003, group(1030, intArrayOf(0, 0, 10, 10), child = intArrayOf(500, 0, 1000, 500)) + shape(1031, PICTURE_FRAME, 0x4104 to n, child = intArrayOf(5, 5, 10, 10)))
        val whole = container(
            0xF003,
            group(1026, intArrayOf(0, 0, 1000, 1000)) + shape(1027, PICTURE_FRAME, 0x4104 to n, child = intArrayOf(0, 500, 500, 1000)) +
                shape(1028, PICTURE_FRAME, child = intArrayOf(0, 0, 1000, 1000)) + inner,
        )
        val floats = d.place(Anchor(3, 1026, 200, 400, 4200, 2400, flags(h = 1, v = 1)), whole).floats()
        assertEquals(listOf(listOf(10f, 70f, 100f, 50f), listOf(160f, 45f, 50f, 25f)), floats.map { box(it) })
    }

    /** The page is 612 by 792 points; the group, of 200 by 100, is centered on it. */
    @Test
    fun picturesOfAnAlignedGroupStayTogether() {
        val d = drawing()
        val page = (OfficeReader.read(resource("header_footer97.doc")) as WordDocument).page
        val whole = container(
            0xF003,
            group(1026, intArrayOf(0, 0, 200, 100), properties = arrayOf(0x038F to 2, 0x0390 to 1, 0x0391 to 3, 0x0392 to 1)) +
                shape(1027, PICTURE_FRAME, 0x4104 to d.picture(png), child = intArrayOf(150, 50, 200, 100)),
        )
        val f = d.place(Anchor(3, 1026, 0, 0, 4000, 2000, flags()), whole).floats().single()
        assertEquals(listOf(page.widthPt / 2 + 50, page.heightPt - 50, 50f, 50f), box(f))
        assertEquals(listOf("page", "page", null, null), listOf(f.hRelative, f.vRelative, f.hAlign, f.vAlign))
    }

    @Test
    fun hiddenShapesAreLeftOut() {
        val d = drawing()
        val n = d.picture(png)
        d.place(Anchor(3, 1026, 0, 0, 2000, 1000, flags()), shape(1026, RECTANGLE, 0x0181 to 0xFF, 0x03BF to 0x20002))
        d.place(Anchor(8, 1027, 0, 0, 2000, 1000, flags()), shape(1027, PICTURE_FRAME, 0x4104 to n, 0x03BF to 0x20002))
        val doc = d.read()
        assertTrue(objects(doc.blocks).isEmpty())
        assertEquals("Nộidungchính.", (doc.blocks.first() as WordParagraph).inlines.joinToString("") { (it as WordInline.Text).text })
    }

    /** embedded97.doc has a chart in its line at each 0x01: the first of Microsoft Graph, the third of Excel, the fifth damaged. */
    @Test
    fun chartsFloatWhereTheirPicturesDo() {
        val d = DocDrawing(resource("embedded97.doc"))
        val n = d.picture(png)
        val places = d.text.indices.filter { d.text[it] == '\u0001' }
        d.place(Anchor(places[0], 1026, 200, 400, 6200, 4400, flags(h = 1, v = 1)), shape(1026, PICTURE_FRAME, 0x4104 to n))
        d.place(Anchor(places[2], 1027, 0, 0, 6000, 4000, flags(behind = true)), shape(1027, PICTURE_FRAME))
        d.place(Anchor(places[3], 1028, 0, 0, 6000, 4000, flags()), shape(1028, PICTURE_FRAME, 0x4104 to n))
        d.place(Anchor(places[4], 1029, 0, 0, 6000, 4000, flags()), shape(1029, PICTURE_FRAME, 0x4104 to n))
        val old = objects((OfficeReader.read(resource("embedded97.doc")) as WordDocument).blocks)
        val new = objects(d.read().blocks)
        assertEquals(old.size, new.size)
        val graph = new[0] as WordInline.Floating
        assertEquals(listOf(10f, 20f, 300f, 200f), box(graph))
        assertNull(graph.image)
        assertEquals((old[0] as WordInline.ChartObject).chart.plots.single().series.map { it.values }, graph.chart!!.plots.single().series.map { it.values })
        // Its picture is missing, its data is not.
        val excel = new[2] as WordInline.Floating
        assertEquals(listOf(11.0, 22.0, 33.0), excel.chart!!.plots.single().series.single().values)
        assertTrue(excel.behindText)
        // Cells of Excel, and a chart that cannot be read: their pictures.
        for (i in 3..4) (new[i] as WordInline.Floating).let {
            assertNull(it.chart)
            assertArrayEquals(png, it.image!!.bytes)
        }
        assertTrue(new[1] is WordInline.ChartObject)
    }

    @Test
    fun textGoesAroundCharts() {
        val d = DocDrawing(resource("embedded97.doc"))
        d.place(Anchor(d.text.indexOf('\u0001'), 1026, 0, 0, 4000, 3000, flags(wrap = 2)), shape(1026, PICTURE_FRAME, 0x4104 to d.picture(png)))
        val c = objects(d.read().blocks).first() as WordInline.Floating
        assertNotNull(c.chart)
        assertEquals(listOf(200f, 150f), listOf(c.widthPt, c.heightPt))
        assertEquals(TextWrap.Kind.SQUARE, c.wrap!!.kind)
    }

    /** The first picture of smartart97.doc is SmartArt of 363 by 123 points; here its shape floats. */
    private fun smartArt(): DocDrawing {
        val source = resource("smartart97.doc")
        val data = CompoundFile(source.readBytes()).stream("Data")!!
        val saved = OfficeArt.lastShape(data.copyOfRange(LE.u16(data, 4), LE.i32(data, 0)))!!.savedPackage!!
        val d = DocDrawing(source)
        val shape = shape(1026, PICTURE_FRAME, 0x4104 to d.picture(png), 0xC3A9 to saved.size, complex = saved)
        return d.place(Anchor(d.text.indexOf('\u0001'), 1026, 100, 200, 7360, 2660, flags(h = 0, v = 0)), shape)
    }

    @Test
    fun smartArtFloatsAsShapes() {
        val old = objects((OfficeReader.read(resource("smartart97.doc")) as WordDocument).blocks)
        val new = objects(smartArt().read().blocks)
        val f = new[0] as WordInline.Floating
        assertNull(f.image)
        assertEquals(listOf(5f, 10f, 363f, 123f), box(f))
        assertEquals((old[0] as WordInline.DiagramObject).diagram.elements.map { it.xf }, f.diagram!!.elements.map { it.xf })
        assertEquals(old.size, new.size)
    }

    private fun DocDrawing.converted(): File =
        tmp.root.resolve("floating.docx").also { OfficeWriter.convert(write(tmp.root.resolve("floating.doc")), it) }

    private fun anchors(f: File, part: String = "word/document.xml") = OpcPackage(f).use { pkg -> pkg.xml(part)!!.descendants("anchor").toList() }

    private fun place(f: WordInline.Floating) = listOf(f.hRelative, f.vRelative, f.hAlign, f.vAlign, f.behindText)

    @Test
    fun convertedPicturesFloatWhereTheyDid() {
        val d = drawing()
        val n = d.picture(png)
        d.place(Anchor(3, 1026, 200, -400, 2200, 600, flags(h = 1, v = 2, behind = true)), shape(1026, PICTURE_FRAME, 0x4104 to n))
        d.place(Anchor(8, 1027, 0, 0, 2000, 1000, flags()), shape(1027, PICTURE_FRAME, 0x4104 to n, 0x038F to 2, 0x0390 to 0, 0x0391 to 3, 0x0392 to 1))
        d.place(Anchor(3, 2050, 20, 40, 2020, 1040, flags(h = 0, v = 1), header = true), shape(2050, PICTURE_FRAME, 0x4104 to n))
        val new = OfficeReader.read(d.converted()) as WordDocument
        val old = d.read()
        for ((a, b) in listOf(old.blocks to new.blocks, old.header to new.header)) {
            val was = objects(a).map { it as WordInline.Floating }
            val now = objects(b).map { it as WordInline.Floating }
            assertEquals(was.map { place(it) }, now.map { place(it) })
            assertEquals(was.map { box(it) }, now.map { box(it) })
            now.forEach { assertArrayEquals(png, it.image!!.bytes) }
        }
        assertEquals(2, objects(new.blocks).size)
    }

    @Test
    fun convertedPictureKeepsHowTextGoesAroundIt() {
        val kinds = listOf(1 to "wrapTopAndBottom", 2 to "wrapSquare", 4 to "wrapTight", 5 to "wrapThrough")
        for ((wrap, element) in kinds) {
            val d = drawing()
            // Text on the right only (2), and 5 points away from the left side.
            val s = shape(1026, PICTURE_FRAME, 0x4104 to d.picture(png), 0x0384 to 63500)
            val a = anchors(d.place(Anchor(3, 1026, 200, 400, 2200, 1400, flags(wrap = wrap) or (2 shl 9)), s).converted()).single()
            val around = a.child(element)!!
            if (wrap != 1) assertEquals("right", around.attr("wrapText"))
            assertEquals("63500", a.attr("distL"))
            assertEquals("114300", a.attr("distR"))
            assertEquals(listOf("127000", "254000"), listOf("positionH", "positionV").map { a.child(it)!!.child("posOffset")!!.text })
        }
    }

    /** [points] as a shape keeps them: how many, how much room for them, the size of one, and their places in 21600ths of the frame. */
    private fun outline(vararg points: Pair<Int, Int>, short: Boolean = false): ByteArray =
        DocDrawing.shorts(points.size, points.size, if (short) 0xFFF0 else 8) +
            points.map { (x, y) -> if (short) DocDrawing.shorts(x, y) else DocDrawing.ints(x, y) }.fold(ByteArray(0)) { a, b -> a + b }

    private fun outlined(wrap: Int, saved: ByteArray): DocDrawing {
        val d = drawing()
        val s = shape(1026, PICTURE_FRAME, 0x4104 to d.picture(png), 0xC383 to saved.size, complex = saved)
        return d.place(Anchor(3, 1026, 0, 0, 2000, 1000, flags(wrap = wrap)), s)
    }

    @Test
    fun outlineTextFollowsIsReadAndConverted() {
        val points = arrayOf(0 to 0, 10800 to 21600, 21600 to -5400)
        for ((wrap, kind) in listOf(4 to TextWrap.Kind.TIGHT, 5 to TextWrap.Kind.THROUGH)) for (short in listOf(false, true)) {
            val d = outlined(wrap, outline(*points, short = short))
            val new = objects((OfficeReader.read(d.converted()) as WordDocument).blocks).single() as WordInline.Floating
            for (w in listOf(d.floats().single().wrap!!, new.wrap!!)) {
                assertEquals(kind, w.kind)
                assertEquals(listOf(WrapPoint(0f, 0f), WrapPoint(0.5f, 1f), WrapPoint(1f, -0.25f)), w.outline)
            }
        }
    }

    @Test
    fun damagedOutlineIsTheFrame() {
        val whole = outline(0 to 0, 0 to 21600, 21600 to 21600)
        for (bad in listOf(outline(), outline(1 to 1, 5 to 5), outline(0 to 0, 0 to 9, 0 to 21600), whole.copyOf(20), byteArrayOf(-1, -1, -1, -1, 8, 0), byteArrayOf(3))) {
            val w = outlined(4, bad).floats().single().wrap!!
            assertEquals(TextWrap.Kind.TIGHT, w.kind)
            assertNull(w.outline)
        }
        val many = outlined(5, outline(*Array(60000) { (it * 7919 % 21600) to (it * 104729 % 21600) })).floats().single().wrap!!
        assertTrue(many.outline!!.size in 3..500)
    }

    @Test
    fun convertedPicturesLieOverEachOtherAsBefore() {
        val d = drawing()
        val n = d.picture(png)
        // The first in the text is over the second: it comes later among the drawings.
        d.place(Anchor(8, 1027, 0, 0, 2000, 1000, flags()), shape(1027, PICTURE_FRAME, 0x4104 to n))
        d.place(Anchor(3, 1026, 0, 0, 2000, 1000, flags()), shape(1026, PICTURE_FRAME, 0x4104 to n))
        val (first, second) = anchors(d.converted()).map { it.attr("relativeHeight")!!.toLong() }
        assertTrue(first > second)
    }

    @Test
    fun convertedChartStaysAChartAndFloats() {
        val d = DocDrawing(resource("embedded97.doc"))
        d.place(Anchor(d.text.indexOf('\u0001'), 1026, 200, 400, 6200, 4400, flags(h = 1, v = 1)), shape(1026, PICTURE_FRAME, 0x4104 to d.picture(png)))
        val docx = d.converted()
        val old = objects(d.read().blocks).first() as WordInline.Floating
        val new = objects((OfficeReader.read(docx) as WordDocument).blocks).first() as WordInline.Floating
        assertEquals(box(old), box(new))
        assertEquals(old.chart!!.plots.single().series.map { it.values }, new.chart!!.plots.single().series.map { it.values })
        OpcPackage(docx).use { pkg -> assertTrue(pkg.partNames().any { it.startsWith("word/embeddings/") }) }
    }

    /** Its picture also shows what sticks out of the SmartArt, a point on the left: the frame starts there. */
    @Test
    fun convertedSmartArtStaysSmartArtAndFloats() {
        val new = objects((OfficeReader.read(smartArt().converted()) as WordDocument).blocks).first() as WordInline.Floating
        assertEquals(4, new.diagram!!.elements.size)
        assertEquals(listOf(6f, 10f), listOf(new.xPt, new.yPt))
    }

    @Test
    fun damagedDrawingDoesNotKeepAFileFromOpening() {
        val d = drawing()
        val n = d.picture(png)
        val whole = container(0xF003, group(1026, intArrayOf(0, 0, 0, 0)) + shape(1027, PICTURE_FRAME, 0x4104 to n, child = intArrayOf(0, 0, 5, 5)))
        d.place(Anchor(3, 1026, 0, 0, 2000, 1000, flags()), whole)
        d.place(Anchor(8, 1028, 0, 0, 2000, 1000, flags()), shape(1028, PICTURE_FRAME, 0x4104 to 99))
        val f = d.write(tmp.root.resolve("floating.doc"))
        assertNotNull(OfficeReader.read(f))
        val bytes = f.readBytes()
        val random = Random(1)
        // From where the drawings are: the tables of the file end with them.
        repeat(300) {
            val b = bytes.copyOf()
            repeat(20) { b[random.nextInt(b.size / 4, b.size)] = random.nextInt().toByte() }
            f.writeBytes(b)
            try {
                assertNotNull(OfficeReader.read(f))
            } catch (_: OfficeReadException) {
            }
        }
    }

    /** 100 by 50 points once turned a quarter: before that it is 50 wide and 100 high, about the same middle. */
    @Test
    fun turnedMirroredAndCutPicturesStaySoInTheCopy() {
        val d = drawing()
        val s = shape(1026, PICTURE_FRAME, 0x4104 to d.picture(png), 0x0004 to (90 shl 16), 0x0100 to 6554, 0x0102 to 16384, 0x0103 to 32768, flags = 0xA40)
        d.place(Anchor(3, 1026, 200, 0, 2200, 1000, flags(wrap = 2)), s)
        for (f in d.floats() + objects((OfficeReader.read(d.converted()) as WordDocument).blocks).map { it as WordInline.Floating }) {
            assertEquals(listOf(35f, -25f, 50f, 100f), box(f))
            with(f.look) {
                assertEquals(listOf(0.25f, 0.1f, 0.5f, 0f), listOf(cropLeft, cropTop, cropRight, cropBottom).map { Math.round(it * 1000) / 1000f })
                assertEquals(listOf(90f, true, false), listOf(rotation, flipH, flipV))
                assertEquals("text goes around it as it lies", listOf(100f, 50f), listOf(roomWidth(f.widthPt), roomHeight(f.heightPt)))
            }
            assertArrayEquals("all of the picture is kept", png, f.image!!.bytes)
        }
    }

    @Test
    fun picturesOfATurnedGroupTurnWithIt() {
        val d = drawing()
        val whole = container(
            0xF003,
            group(1026, intArrayOf(0, 0, 100, 100), properties = arrayOf(0x0004 to (180 shl 16))) +
                shape(1027, PICTURE_FRAME, 0x4104 to d.picture(png), child = intArrayOf(0, 0, 50, 50)),
        )
        val f = d.place(Anchor(3, 1026, 0, 0, 2000, 2000, flags()), whole).floats().single()
        val layer = f.drawing!!.layers.single()
        val e = layer.shapes.elements.single()
        assertEquals(180f, e.xf.rotation)
        assertEquals("at the other end of the group", listOf(75, 75), listOf(layer.xPt + (e.xf.x + e.xf.w / 2) / 12700, layer.yPt + (e.xf.y + e.xf.h / 2) / 12700).map { Math.round(it) })
    }

    @Test
    fun saysWhetherItIsPlacedInItsCell() {
        for ((flags, inCell) in listOf(null to true, 0x80008000.toInt() to true, 0x80000000.toInt() to false, 0x8000 to true)) {
            val d = drawing()
            val more = listOfNotNull(flags?.let { 0x03BF to it }).toTypedArray()
            val f = d.place(Anchor(3, 1026, 0, 0, 2000, 1000, flags()), shape(1026, PICTURE_FRAME, 0x4104 to d.picture(png), *more)).floats().single()
            assertEquals(inCell, f.inCell)
        }
    }
}
