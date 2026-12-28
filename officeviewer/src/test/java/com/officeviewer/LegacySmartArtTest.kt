package com.officeviewer

import com.officeviewer.internal.OpcPackage
import com.officeviewer.model.Diagram
import com.officeviewer.model.Fill
import com.officeviewer.model.PictureElement
import com.officeviewer.model.Presentation
import com.officeviewer.model.ShapeElement
import com.officeviewer.model.SlideElement
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.Workbook
import org.junit.Assert.assertArrayEquals
import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertNotNull
import org.junit.Assert.assertTrue
import org.junit.Test
import java.io.File
import kotlin.random.Random

/**
 * SmartArt in DOC, XLS and PPT files. smartart97.* each hold one of 360 by 120 points that is kept with its picture,
 * and one whose shapes were not saved; the DOC and the PPT also one whose picture was resized later, and the XLS a
 * picture that is no SmartArt. The files have a theme of their own: accent 1 is C00000, the font Verdana.
 */
class LegacySmartArtTest {
    private fun resource(name: String): File = File(javaClass.classLoader!!.getResource(name)!!.toURI())

    private fun converted(name: String): File =
        File("build/office-writer").apply { mkdirs() }.resolve(name + "x").also { OfficeWriter.convert(resource(name), it) }

    private fun word(f: File) = (OfficeReader.read(f) as WordDocument).blocks.filterIsInstance<WordParagraph>().flatMap { it.inlines }.filter { it !is WordInline.Text }
    private fun sheet(f: File) = (OfficeReader.read(f) as Workbook).sheets.single()
    private fun slides(f: File) = (OfficeReader.read(f) as Presentation).slides

    private fun text(e: SlideElement) = (e as? ShapeElement)?.text?.paragraphs?.joinToString("\n") { p -> p.runs.joinToString("") { it.text } }.orEmpty()

    /** What a shape shows, to compare two of them. */
    private fun shown(e: SlideElement): List<Any?> = when (e) {
        is ShapeElement -> {
            val run = e.text?.paragraphs?.firstOrNull()?.runs?.firstOrNull()
            val fill = when (val f = e.fill) {
                is Fill.Solid -> f.color
                is Fill.Picture -> f.image.bytes.toList()
                else -> f
            }
            listOf(e.xf, e.geometry.preset, fill, text(e), run?.color, run?.sizePt, run?.font)
        }
        is PictureElement -> listOf(e.xf, e.image.bytes.toList())
        else -> listOf(e.xf)
    }

    private fun assertIsTheDiagram(elements: List<SlideElement>, x: Float, y: Float) {
        assertEquals(listOf("Phân tích", "Thiết kế"), elements.map { text(it) }.filter { it.isNotEmpty() })
        assertEquals(4, elements.size)
        val first = elements[0] as ShapeElement
        assertEquals("roundRect", first.geometry.preset)
        assertEquals(0xFFC00000.toInt(), (first.fill as Fill.Solid).color)
        assertEquals(listOf(x, y + 152400, 1270000f, 1219200f), listOf(first.xf.x, first.xf.y, first.xf.w, first.xf.h))
        val run = first.text!!.paragraphs.single().runs.single()
        assertEquals(0xFFFFFFFF.toInt(), run.color)
        assertEquals("Verdana", run.font)
    }

    private fun assertSame(a: Diagram, b: Diagram) {
        assertEquals(a.elements.map { shown(it) }, b.elements.map { shown(it) })
    }

    @Test
    fun smartArtOfADocumentIsShownAsShapes() {
        val (a, b, c) = word(resource("smartart97.doc"))
        a as WordInline.DiagramObject
        assertEquals(363f, a.widthPt, 0.01f)
        assertEquals(123f, a.heightPt, 0.01f)
        // Its picture also shows what sticks out of it: a point on the left.
        assertIsTheDiagram(a.diagram.elements, 12700f, 0f)
        assertTrue(b is WordInline.Image)
        assertTrue(c is WordInline.Image)
    }

    @Test
    fun smartArtOfASheetIsShownAsShapes() {
        val sheet = sheet(resource("smartart97.xls"))
        val d = sheet.diagrams.single()
        assertEquals(listOf(4, 3), listOf(d.row, d.col))
        assertIsTheDiagram(d.diagram.elements, 0f, 0f)
        // The rows are a little too low for it: all of it is shown, but smaller. The columns are just right.
        assertEquals(1371600f, d.diagram.heightEmu, 1f)
        assertEquals(d.widthPt * 12700, d.diagram.widthEmu, 1f)
        val picture = sheet.images.single()
        assertEquals(listOf(14, 3), listOf(picture.row, picture.col))
    }

    @Test
    fun smartArtOfASlideIsShownAsShapes() {
        val (one, two) = slides(resource("smartart97.ppt"))
        // In place of the picture, between what is below and above it.
        assertEquals(listOf("Quy trình", "Phân tích", "", "Thiết kế", "", "Sau SmartArt"), one.elements.map { text(it) })
        assertIsTheDiagram(one.elements.subList(1, 5), 600 * 1587.5f, 600 * 1587.5f)
        assertEquals(2, two.elements.count { it is PictureElement })
        assertEquals(3, two.elements.size)
    }

    @Test
    fun convertedDocumentKeepsSmartArt() {
        val old = word(resource("smartart97.doc"))
        val new = word(converted("smartart97.doc"))
        assertEquals(old.map { it.javaClass }, new.map { it.javaClass })
        assertSame((old[0] as WordInline.DiagramObject).diagram.moved(-12700f), (new[0] as WordInline.DiagramObject).diagram)
        for (i in 1..2) assertArrayEquals((old[i] as WordInline.Image).image.bytes, (new[i] as WordInline.Image).image.bytes)
    }

    /** The frame of the copy starts where the SmartArt does, not its picture. */
    private fun Diagram.moved(dx: Float) = Diagram(
        widthEmu, heightEmu,
        elements.map { e -> (e as ShapeElement).let { ShapeElement(it.xf.copy(x = it.xf.x + dx), it.geometry, it.fill, it.line, it.text) } },
    )

    @Test
    fun convertedWorkbookKeepsSmartArt() {
        val old = sheet(resource("smartart97.xls"))
        val new = sheet(converted("smartart97.xls"))
        val (a, b) = old.diagrams.single() to new.diagrams.single()
        assertSame(a.diagram, b.diagram)
        assertEquals(listOf(a.row, a.col), listOf(b.row, b.col))
        assertEquals(a.widthPt, b.widthPt, 0.1f)
        assertEquals(a.heightPt, b.heightPt, 0.1f)
        val (p, q) = old.images.single() to new.images.single()
        assertArrayEquals(p.image.bytes, q.image.bytes)
        assertEquals(listOf(p.row, p.col), listOf(q.row, q.col))
        assertEquals(p.widthPt, q.widthPt, 0.1f)
    }

    @Test
    fun convertedPresentationKeepsSmartArt() {
        val old = slides(resource("smartart97.ppt"))
        val new = slides(converted("smartart97.ppt"))
        assertEquals(old[0].elements.subList(1, 5).map { shown(it) }, new[0].elements.subList(1, 5).map { shown(it) })
        for ((a, b) in old.zip(new)) {
            assertEquals(a.elements.map { it.xf to text(it) }, b.elements.map { it.xf to text(it) })
            assertEquals(a.elements.filterIsInstance<PictureElement>().map { shown(it) }, b.elements.filterIsInstance<PictureElement>().map { shown(it) })
        }
    }

    @Test
    fun copiesHoldSmartArtThatCanBeEdited() {
        for ((name, dir) in listOf("smartart97.doc" to "word", "smartart97.xls" to "xl", "smartart97.ppt" to "ppt")) {
            OpcPackage(converted(name)).use { pkg ->
                val parts = pkg.partNames().filter { it.startsWith("$dir/diagrams/") && !it.contains("_rels") }.toSet()
                assertEquals(setOf("data", "layout", "quickStyle", "colors", "drawing").map { "$dir/diagrams/${it}1.xml" }.toSet(), parts)
                val data = pkg.xml("$dir/diagrams/data1.xml")!!
                assertTrue(data.descendants("t").any { it.text == "Thiết kế" })
                // The copy has a theme of its own: colors must not depend on it.
                for (part in parts) assertFalse("$part of $name", pkg.xml(part)!!.descendants("schemeClr").any { it.attr("val") != "phClr" })
                val image = pkg.xml("$dir/diagrams/drawing1.xml")!!.descendants("blip").single().relAttr("embed")
                assertNotNull(pkg.bytes(pkg.relTarget("$dir/diagrams/drawing1.xml", image)!!))
            }
        }
    }

    @Test
    fun damagedSmartArtDoesNotKeepAFileFromOpening() {
        val random = Random(18)
        for (name in listOf("smartart97.doc", "smartart97.xls", "smartart97.ppt")) {
            val bytes = resource(name).readBytes()
            val f = File.createTempFile("damaged", name.takeLast(4))
            try {
                repeat(100) {
                    val b = bytes.copyOf()
                    repeat(20) { b[random.nextInt(b.size / 8, b.size)] = random.nextInt().toByte() }
                    f.writeBytes(b)
                    try {
                        assertNotNull(OfficeReader.read(f))
                    } catch (_: OfficeReadException) {
                        // The file around the SmartArt may be hit too.
                    }
                }
            } finally {
                f.delete()
            }
        }
    }
}
