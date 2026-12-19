package com.officeviewer

import com.officeviewer.model.CellKind
import com.officeviewer.model.FieldType
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.Presentation
import com.officeviewer.model.ShapeElement
import com.officeviewer.model.TableElement
import com.officeviewer.model.Workbook
import com.officeviewer.model.WordBlock
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.WordTable
import org.junit.Assert.assertEquals
import org.junit.Assert.assertTrue
import org.junit.Test
import java.io.File

class OfficeReaderTest {
    private fun resource(name: String): File = File(javaClass.classLoader!!.getResource(name)!!.toURI())

    private fun wordText(blocks: List<WordBlock>): String = buildString {
        for (b in blocks) {
            when (b) {
                is WordParagraph -> {
                    b.inlines.filterIsInstance<WordInline.Text>().forEach { append(it.text) }
                    append('\n')
                }
                is WordTable -> b.rows.forEach { r -> r.cells.forEach { c -> append(wordText(c.blocks)) } }
                else -> Unit
            }
        }
    }

    private fun slideText(p: Presentation, slide: Int): String = buildString {
        for (el in p.slides[slide].elements) {
            when (el) {
                is ShapeElement -> el.text?.paragraphs?.forEach { para ->
                    para.runs.forEach { append(it.text) }
                    append('\n')
                }
                is TableElement -> el.rows.forEach { r ->
                    r.cells.forEach { c ->
                        c.text.paragraphs.forEach { para -> para.runs.forEach { append(it.text) } }
                        append('|')
                    }
                }
                else -> Unit
            }
        }
    }

    @Test
    fun docx() {
        val doc = OfficeReader.read(resource("mau_word.docx")) as WordDocument
        assertEquals(OfficeFormat.DOCX, doc.format)
        assertEquals(595.3f, doc.page.widthPt, 1f)
        val text = wordText(doc.blocks)
        assertTrue(text, "Báo cáo kết quả kinh doanh quý III" in text)
        assertTrue(text, "Miền Trung" in text)
        assertTrue(doc.blocks.any { it is WordTable })
        assertTrue(doc.footer.isNotEmpty())
    }

    @Test
    fun xlsx() {
        val book = OfficeReader.read(resource("mau_excel.xlsx")) as Workbook
        assertEquals(listOf("Doanh thu", "Lịch"), book.sheets.map { it.name })
        val s = book.sheets[0]
        assertEquals("BÁO CÁO DOANH THU 2026", s.cell(0, 0)?.text)
        assertEquals("01/03/2026", s.cell(3, 0)?.text)
        assertEquals("5,000 ₫", s.cell(3, 3)?.text)
        assertEquals(CellKind.NUMBER, s.cell(3, 2)?.kind)
        assertTrue(s.merges.any { it.firstRow == 0 && it.lastCol == 5 })
        assertEquals("-1,234.50", s.cell(13, 0)?.text)
        assertEquals(false, book.sheets[1].showGridLines)
    }

    @Test
    fun pptx() {
        val p = OfficeReader.read(resource("mau_powerpoint.pptx")) as Presentation
        assertEquals(4, p.slides.size)
        assertTrue(slideText(p, 0).contains("Thư viện Office Viewer"))
        assertTrue(slideText(p, 1).contains("Phân trang giống Word"))
        assertTrue(slideText(p, 3).contains("Doanh thu|"))
    }

    @Test
    fun doc() {
        val doc = OfficeReader.read(resource("mau_word97.doc")) as WordDocument
        assertEquals(OfficeFormat.DOC, doc.format)
        val text = wordText(doc.blocks)
        assertTrue(text, "Tài liệu Word 97" in text)
        assertTrue(text, "gạch chân" in text)
        assertTrue(text, doc.blocks.any { it is WordTable })
    }

    @Test
    fun xls() {
        val book = OfficeReader.read(resource("mau_excel97.xls")) as Workbook
        assertEquals(OfficeFormat.XLS, book.format)
        assertEquals(listOf("Bán hàng", "Trống"), book.sheets.map { it.name })
        val s = book.sheets[0]
        assertEquals("Ngày", s.cell(0, 0)?.text)
        assertEquals("01/03/2026", s.cell(1, 0)?.text)
        assertEquals("600,000", s.cell(1, 3)?.text)
        assertEquals("Ô gộp căn giữa", s.cell(6, 0)?.text)
        assertTrue(s.merges.any { it.firstRow == 6 && it.lastCol == 3 })
        assertEquals("12.5%", s.cell(7, 0)?.text)
        assertEquals("TRUE", s.cell(7, 1)?.text)
    }

    @Test
    fun ppt() {
        // Written with Apache POI (HSLF); POI is not a dependency of the library.
        val p = OfficeReader.read(resource("mau_powerpoint97.ppt")) as Presentation
        assertEquals(OfficeFormat.PPT, p.format)
        assertEquals(2, p.slides.size)
        assertEquals(720f * 12700f, p.widthEmu.toFloat(), 12700f)
        val t1 = slideText(p, 0)
        assertTrue(t1, "Bản trình chiếu PPT 97" in t1)
        assertTrue(t1, "Dòng thứ hai" in t1)
        val t2 = slideText(p, 1)
        assertTrue(t2, "Hình elip" in t2)
        assertTrue(t2, "A" in t2 && "2" in t2)
    }

    /**
     * "Table Grid" sets spacing after=0 and single line spacing for paragraphs in the table,
     * and a Word 2010 (compatibilityMode 14) file places the table border one cell margin
     * left of the text margin.
     */
    @Test
    fun docxTableStyleParagraphSpacingAndIndent() {
        val doc = OfficeReader.read(resource("fmt_table_grid.docx")) as WordDocument
        val table = doc.blocks.filterIsInstance<WordTable>().single()
        val para = table.rows[0].cells[0].blocks.filterIsInstance<WordParagraph>().first()
        assertEquals(0f, para.props.spaceAfterPt, 0.01f)
        assertEquals(1f, para.props.lineSpacing, 0.01f)
        assertEquals(-5.4f, table.indentPt, 0.01f)

        // Paragraphs outside the table keep the document defaults (after=10pt, 1.15 lines).
        val body = doc.blocks.filterIsInstance<WordParagraph>()
            .first { p -> p.inlines.any { it is WordInline.Text && it.text.startsWith("This is a format") } }
        assertEquals(10f, body.props.spaceAfterPt, 0.01f)
    }

    @Test
    fun docHeaderFooter() {
        val doc = OfficeReader.read(resource("header_footer97.doc")) as WordDocument
        assertEquals(OfficeFormat.DOC, doc.format)
        assertEquals("Nội dung chính.", wordText(doc.blocks).trim())
        assertEquals("Đầu trang Báo cáo", wordText(doc.header).trim())
        val footerPara = doc.footer.filterIsInstance<WordParagraph>().single()
        assertEquals("Trang  / ", footerPara.inlines.filterIsInstance<WordInline.Text>().joinToString("") { it.text })
        assertEquals(
            listOf(FieldType.PAGE, FieldType.NUM_PAGES),
            footerPara.inlines.filterIsInstance<WordInline.Field>().map { it.type },
        )
        assertEquals(40f, doc.page.headerDistancePt, 0.01f)
        assertEquals(28f, doc.page.footerDistancePt, 0.01f)
    }
}
