package com.officeviewer

import com.officeviewer.model.Presentation
import com.officeviewer.model.ShapeElement
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.Workbook
import org.junit.Assert.assertEquals
import org.junit.Assert.assertTrue
import org.junit.Test
import java.io.File

class SmartArtTest {
    private fun resource(name: String): File = File(javaClass.classLoader!!.getResource(name)!!.toURI())

    private fun textsOf(shapes: List<ShapeElement>) = shapes.mapNotNull { s ->
        s.text?.paragraphs?.joinToString("\n") { p -> p.runs.joinToString("") { it.text } }?.takeIf { it.isNotEmpty() }
    }

    @Test
    fun docxSmartArt() {
        val doc = OfficeReader.read(resource("smartart_word.docx")) as WordDocument
        val diagram = doc.blocks.filterIsInstance<WordParagraph>()
            .flatMap { it.inlines.filterIsInstance<WordInline.DiagramObject>() }
            .single().diagram
        val shapes = diagram.elements.filterIsInstance<ShapeElement>()
        assertEquals(listOf("Phân tích", "Thiết kế", "Triển khai"), textsOf(shapes))
        assertTrue(shapes.any { it.geometry.preset == "roundRect" })
        assertTrue(shapes.any { it.geometry.preset == "rightArrow" })
        assertTrue(shapes.any { it.geometry.preset == "hexagon" && it.xf.rotation == 90f })
        // txXfrm combines shape rotation (+90) and text rotation (-90) -> upright (0).
        val hexText = shapes.single { it.text?.paragraphs?.any { p -> p.runs.any { r -> r.text == "Triển khai" } } == true }
        assertEquals(0f, hexText.xf.rotation, 0.01f)
    }

    @Test
    fun xlsxSmartArt() {
        val wb = OfficeReader.read(resource("smartart_excel.xlsx")) as Workbook
        val sd = wb.sheets.single().diagrams.single()
        assertEquals(2, sd.row)
        assertEquals(0, sd.col)
        val shapes = sd.diagram.elements.filterIsInstance<ShapeElement>()
        assertEquals(listOf("Phân tích", "Thiết kế", "Triển khai"), textsOf(shapes))
    }

    @Test
    fun pptxSmartArtTxXfrm() {
        val pres = OfficeReader.read(resource("smartart_slides.pptx")) as Presentation
        val shapes = pres.slides.single().elements.filterIsInstance<ShapeElement>()
        assertEquals(listOf("Phân tích", "Thiết kế", "Triển khai"), textsOf(shapes))
        // First box text uses txXfrm offset (63500 EMU inside frame.x = 2286000).
        val firstText = shapes.single { it.text?.paragraphs?.any { p -> p.runs.any { r -> r.text == "Phân tích" } } == true }
        assertEquals(2286000f + 63500f, firstText.xf.x, 1f)
        // Hexagon rotated +90 deg has txXfrm -90 deg -> upright text (0 deg).
        val lastText = shapes.single { it.text?.paragraphs?.any { p -> p.runs.any { r -> r.text == "Triển khai" } } == true }
        assertEquals(0f, lastText.xf.rotation, 0.01f)
    }
}
