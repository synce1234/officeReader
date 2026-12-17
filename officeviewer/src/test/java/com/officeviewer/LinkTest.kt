package com.officeviewer

import com.officeviewer.internal.Hyperlinks
import com.officeviewer.internal.xls.XlsParser
import com.officeviewer.model.CellRange
import com.officeviewer.model.LinkTarget
import com.officeviewer.model.Presentation
import com.officeviewer.model.ShapeElement
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.Workbook
import org.junit.Assert.assertEquals
import org.junit.Assert.assertNull
import org.junit.Assert.assertTrue
import org.junit.Test
import java.io.ByteArrayOutputStream
import java.io.File

class LinkTest {
    private fun resource(name: String): File = File(javaClass.classLoader!!.getResource(name)!!.toURI())

    @Test
    fun wordLinksAndBookmarks() {
        val doc = OfficeReader.read(resource("links_word.docx")) as WordDocument
        val paras = doc.blocks.filterIsInstance<WordParagraph>()
        val links = paras.flatMap { p -> p.inlines.filterIsInstance<WordInline.Text>() }
            .filter { it.props.link != null }
            .associate { it.text to it.props.link }
        assertEquals(LinkTarget.Url("https://example.com/"), links["example.com"])
        assertEquals(LinkTarget.Bookmark("Muc2"), links["Đến mục 2"])
        // A HYPERLINK field links the text it shows.
        assertEquals(LinkTarget.Url("https://vi.wikipedia.org/"), links["Wikipedia"])
        assertEquals(3, links.size)
        val target = paras.single { "Muc2" in it.bookmarks }
        assertTrue((target.inlines.first() as WordInline.Text).text.startsWith("Mục 2"))
    }

    @Test
    fun hyperlinkFieldCodes() {
        assertEquals(LinkTarget.Url("https://x.vn/a b"), Hyperlinks.fieldLink(""" HYPERLINK "https://x.vn/a b" \o "Gợi ý" """))
        assertEquals(LinkTarget.Bookmark("Muc2"), Hyperlinks.fieldLink("""HYPERLINK \l "Muc2""""))
        assertEquals(LinkTarget.Url("bao_cao.docx#Phan1"), Hyperlinks.fieldLink("""hyperlink "bao_cao.docx" \l "Phan1""""))
        assertNull(Hyperlinks.fieldLink("PAGE \\* MERGEFORMAT"))
        assertNull(Hyperlinks.fieldLink("HYPERLINK"))
    }

    @Test
    fun cellReferences() {
        val names = listOf("Danh bạ", "Số liệu", "It's")
        assertEquals(Triple(1, 29, 2), Hyperlinks.cell("'Số liệu'!C30", names, 0))
        assertEquals(Triple(0, 2, 1), Hyperlinks.cell("B3", names, 0))
        assertEquals(Triple(2, 0, 0), Hyperlinks.cell("'It''s'!\$A\$1:B4", names, 0))
        assertEquals(Triple(1, 0, 27), Hyperlinks.cell("#số liệu!AB1", names, 0))
        assertNull(Hyperlinks.cell("Khác!A1", names, 0))
        assertNull(Hyperlinks.cell("TenVung", names, 0))
    }

    @Test
    fun excelCellLinks() {
        val book = OfficeReader.read(resource("links_excel.xlsx")) as Workbook
        val links = book.sheets[0].links.associate { (it.range.firstRow to it.range.firstCol) to it.target }
        assertEquals(LinkTarget.Url("https://example.com/"), links[0 to 0])
        assertEquals(LinkTarget.Cell("'Số liệu'!C30"), links[1 to 0])
        assertEquals(LinkTarget.Url("mailto:hotro@example.com"), links[2 to 0])
        assertEquals(3, links.size)
        assertTrue(book.sheets[1].links.isEmpty())
    }

    @Test
    fun slideLinks() {
        val p = OfficeReader.read(resource("links_slides.pptx")) as Presentation
        val runs = p.slides[0].elements.filterIsInstance<ShapeElement>()
            .flatMap { it.text?.paragraphs.orEmpty() }.flatMap { it.runs }
        val links = runs.filter { it.link != null }.associate { it.text to it.link }
        assertEquals(LinkTarget.Url("https://example.com/"), links["Mở example.com"])
        assertEquals(LinkTarget.Slide(2), links["Đến slide 3"])
        // Links show underlined in the theme's link color.
        assertTrue(runs.filter { it.link != null }.all { it.underline })
    }

    // HLINK records laid out as in [MS-XLS] 2.4.140 and [MS-OSHARED] 2.3.7.1.

    private fun hlink(flags: Int, rows: IntRange, cols: IntRange, body: ByteArrayOutputStream.() -> Unit): ByteArray =
        ByteArrayOutputStream().apply {
            u16(rows.first); u16(rows.last); u16(cols.first); u16(cols.last)
            write(ByteArray(16)) // hlinkClsid
            u32(2) // streamVersion
            u32(flags)
            body()
        }.toByteArray()

    private fun ByteArrayOutputStream.u16(v: Int) { write(v and 0xFF); write(v shr 8 and 0xFF) }
    private fun ByteArrayOutputStream.u32(v: Int) { u16(v and 0xFFFF); u16(v ushr 16) }
    private fun ByteArrayOutputStream.utf16(s: String) = s.forEach { u16(it.code) }

    /** A HyperlinkString: its length in characters with the final zero, then UTF-16. */
    private fun ByteArrayOutputStream.string(s: String) { u32(s.length + 1); utf16(s); u16(0) }

    @Test
    fun xlsUrlLink() {
        val url = "https://example.com/đường dẫn"
        val d = hlink(0x17, 2..3, 0..1) {
            string("Nhãn")
            write(
                byteArrayOf(
                    0xE0.toByte(), 0xC9.toByte(), 0xEA.toByte(), 0x79, 0xF9.toByte(), 0xBA.toByte(), 0xCE.toByte(), 0x11,
                    0x8C.toByte(), 0x82.toByte(), 0x00, 0xAA.toByte(), 0x00, 0x4B, 0xA9.toByte(), 0x0B,
                ),
            )
            u32((url.length + 1) * 2 + 24) // the address, its zero, and a tail of serial data
            utf16(url); u16(0)
            write(ByteArray(24))
        }
        val (range, target) = XlsParser.hyperlink(d)!!
        assertEquals(CellRange(2, 0, 3, 1), range)
        assertEquals(LinkTarget.Url(url), target)
    }

    @Test
    fun xlsPlaceInWorkbook() {
        val d = hlink(0x1C, 5..5, 2..2) {
            string("Đến Sheet2")
            string("Sheet2!B7")
        }
        assertEquals(CellRange(5, 2, 5, 2) to LinkTarget.Cell("Sheet2!B7"), XlsParser.hyperlink(d))
    }

    @Test
    fun xlsUnknownMonikerIsSkipped() {
        val d = hlink(0x03, 0..0, 0..0) { write(ByteArray(16) { 7 }); write(ByteArray(40)) }
        assertNull(XlsParser.hyperlink(d))
    }
}
