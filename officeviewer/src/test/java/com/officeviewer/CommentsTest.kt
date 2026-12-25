package com.officeviewer

import com.officeviewer.model.WordBlock
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.WordTable
import com.officeviewer.model.Workbook
import com.officeviewer.ui.VietnameseOfficeStrings
import com.officeviewer.ui.formatCommentDate
import org.junit.Assert.assertEquals
import org.junit.Assert.assertNull
import org.junit.Assert.assertTrue
import org.junit.Test
import java.io.File

class CommentsTest {
    private fun resource(name: String): File = File(javaClass.classLoader!!.getResource(name)!!.toURI())

    private fun paragraphs(blocks: List<WordBlock>): List<WordParagraph> = blocks.flatMap { b ->
        when (b) {
            is WordParagraph -> listOf(b)
            is WordTable -> b.rows.flatMap { r -> r.cells.flatMap { paragraphs(it.blocks) } }
        }
    }

    private fun runs(blocks: List<WordBlock>) = paragraphs(blocks).flatMap { it.inlines.filterIsInstance<WordInline.Text>() }

    @Test
    fun docxComments() {
        val doc = OfficeReader.read(resource("comments.docx")) as WordDocument
        assertEquals(4, doc.comments.size)
        assertEquals("Nguyễn An", doc.comments[0].author)
        assertEquals("2026-12-18T09:30:00Z", doc.comments[0].date)
        assertEquals("Cần kiểm tra lại số liệu quý 4.\nĐã đối chiếu với kế toán.", doc.comments[0].text)
        assertEquals("Trần Bình", doc.comments[1].author)
        assertEquals("Lê Chi", doc.comments[2].author)
        assertEquals("Phạm Dũng", doc.comments[3].author)
        assertNull(doc.comments[3].date)

        val textRuns = runs(doc.blocks)
        assertTrue(textRuns.any { it.text == "12,5 tỷ đồng " && it.props.comments == listOf(0) })
        // Overlapping comment range carries both comments in order.
        assertTrue(textRuns.any { it.text == "tăng 18%" && it.props.comments == listOf(0, 1) })
        // Comment inside a table cell.
        val tableRuns = runs(doc.blocks.filterIsInstance<WordTable>())
        assertTrue(tableRuns.any { it.text == "3,2 tỷ" && it.props.comments == listOf(2) })
        // Point comment (empty range) still gets an anchored marker run.
        assertTrue(textRuns.any { it.props.comments == listOf(3) })
    }

    @Test
    fun docComments() {
        val doc = OfficeReader.read(resource("comments97.doc")) as WordDocument
        assertEquals(2, doc.comments.size)
        assertEquals("Nguyễn An", doc.comments[0].author)
        assertEquals("Kiểm tra đoạn văn này.", doc.comments[0].text)
        assertEquals("Trần Bình", doc.comments[1].author)
        assertEquals("Ghi chú điểm.", doc.comments[1].text)

        val textRuns = runs(doc.blocks)
        assertTrue(textRuns.any { it.text == "đoạn bình luận" && it.props.comments == listOf(0) })
        assertTrue(textRuns.any { it.props.comments == listOf(1) })
    }

    @Test
    fun xlsxComments() {
        val wb = OfficeReader.read(resource("comments.xlsx")) as Workbook
        val sheet = wb.sheets.single()
        // Threaded comments on B3 replace the fallback note in comments1.xml.
        val b3 = sheet.comments.filter { it.row == 2 && it.col == 1 }
        assertEquals(2, b3.size)
        assertEquals("Nguyễn An", b3[0].author)
        assertEquals("Tháng 11 tăng mạnh hơn kế hoạch.", b3[0].text)
        assertEquals("2026-12-18T11:00:00.00", b3[0].date)
        assertEquals("Trần Bình", b3[1].author)
        assertEquals("Do chiến dịch khuyến mãi cuối năm.", b3[1].text)

        // Classic note strips Excel's default "Author:\n" prefix.
        val b2 = sheet.comments.single { it.row == 1 && it.col == 1 }
        assertEquals("Lê Chi", b2.author)
        assertEquals("Số liệu chưa gồm VAT.", b2.text)

        // Merged cell and empty cell comments.
        assertEquals("Bình luận trên ô gộp C2:D2.", sheet.comments.single { it.row == 1 && it.col == 2 }.text)
        assertEquals("Bình luận trên ô trống E6.", sheet.comments.single { it.row == 5 && it.col == 4 }.text)
        assertTrue(sheet.rowCount >= 6 && sheet.colCount >= 5)
    }

    @Test
    fun xlsComments() {
        val wb = OfficeReader.read(resource("comments97.xls")) as Workbook
        val sheet = wb.sheets.single()
        assertEquals(2, sheet.comments.size)
        val b1 = sheet.comments.single { it.row == 0 && it.col == 1 }
        assertEquals("Nguyễn An", b1.author)
        assertEquals("Cần kiểm tra lại số liệu.", b1.text)
        val c3 = sheet.comments.single { it.row == 2 && it.col == 2 }
        assertEquals("Bob", c3.author)
        assertEquals("Ghi chú trên ô trống C3.", c3.text)
        assertTrue(sheet.rowCount >= 3 && sheet.colCount >= 3)
    }

    @Test
    fun documentsWithoutComments() {
        for (name in listOf("mau_word.docx", "mau_word97.doc")) {
            val doc = OfficeReader.read(resource(name)) as WordDocument
            assertTrue(name, doc.comments.isEmpty())
        }
        for (name in listOf("mau_excel.xlsx", "mau_excel97.xls")) {
            val wb = OfficeReader.read(resource(name)) as Workbook
            assertTrue(name, wb.sheets.all { it.comments.isEmpty() })
        }
    }

    @Test
    fun dateFormatting() {
        val strings = VietnameseOfficeStrings()
        assertEquals("18/12/2026 09:30", formatCommentDate("2026-12-18T09:30:00Z", strings))
        assertEquals("18/12/2026", formatCommentDate("2026-12-18", strings))
        assertNull(formatCommentDate(null, strings))
        assertNull(formatCommentDate("bad", strings))
    }
}
