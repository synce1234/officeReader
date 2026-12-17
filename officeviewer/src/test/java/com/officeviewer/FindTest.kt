package com.officeviewer

import com.officeviewer.internal.TextSearch
import com.officeviewer.model.CellKind
import com.officeviewer.model.CellStyle
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.Presentation
import com.officeviewer.model.Sheet
import com.officeviewer.model.SheetCell
import com.officeviewer.model.SheetRow
import com.officeviewer.model.Workbook
import com.officeviewer.ui.OfficeFindState
import com.officeviewer.ui.sheet.findInWorkbook
import com.officeviewer.ui.slide.findInSlides
import com.officeviewer.ui.slide.paragraphText
import org.junit.Assert.assertEquals
import org.junit.Assert.assertNull
import org.junit.Assert.assertTrue
import org.junit.Test
import java.io.File

class FindTest {
    private fun find(text: String, query: String): List<String> {
        val folded = TextSearch.query(query) ?: return emptyList()
        return TextSearch.findAll(text, folded).map { text.substring(it.first, it.last + 1) }
    }

    @Test
    fun ignoresCaseAndAccents() {
        val text = "Tiếng Việt có dấu. TIẾNG VIỆT viết hoa. tieng viet không dấu."
        assertEquals(listOf("Tiếng Việt", "TIẾNG VIỆT", "tieng viet"), find(text, "tieng viet"))
        assertEquals(listOf("Tiếng Việt", "TIẾNG VIỆT", "tieng viet"), find(text, "TIẾNG việt"))
        assertEquals(listOf("dấu", "dấu"), find(text, "dau"))
    }

    @Test
    fun dMatchesDStroke() {
        assertEquals(listOf("Đà Nẵng", "đà nẵng", "Da Nang"), find("Đà Nẵng, đà nẵng và Da Nang", "da nang"))
    }

    @Test
    fun decomposedTextKeepsItsIndices() {
        // "Việt" written as base letters plus combining marks (NFD), as some files store it.
        val nfd = "Xin chào Việt Nam"
        assertEquals(listOf("Việt"), find(nfd, "việt"))
        assertEquals(listOf("Việt Nam"), find(nfd, "viet nam"))
    }

    @Test
    fun matchesDoNotOverlapAndBlankFindsNothing() {
        assertEquals(listOf("aa", "aa"), find("aaaaa", "aa"))
        assertNull(TextSearch.query("   "))
        assertEquals(emptyList<String>(), find("abc", ""))
        assertEquals(listOf("a b"), find("a b", "a b"))
    }

    @Test
    fun stateMovesAroundTheMatches() {
        val s = OfficeFindState()
        s.next()
        assertEquals(-1, s.current)
        s.setResults(3, 1)
        assertEquals(1, s.current)
        s.next()
        s.next()
        assertEquals(0, s.current)
        s.previous()
        assertEquals(2, s.current)
        s.setResults(0, 0)
        assertEquals(-1, s.current)
        s.setResults(null, 0)
        assertNull(s.matchCount)
    }

    // ---------------------------------------------------------------- Excel and PowerPoint

    private fun resource(name: String): File = File(javaClass.classLoader!!.getResource(name)!!.toURI())

    private fun q(text: String) = TextSearch.query(text)!!

    @Test
    fun findsCellsByShownText() {
        val book = OfficeReader.read(resource("mau_excel.xlsx")) as Workbook
        val title = findInWorkbook(book, q("bao cao doanh thu"))
        assertEquals(listOf(Triple(0, 0, 0)), title.map { Triple(it.sheet, it.row, it.col) })
        // The number format is searched as shown: "5,000 ₫", not 5000.
        assertTrue(findInWorkbook(book, q("5,000 ₫")).any { it.sheet == 0 && it.row == 3 && it.col == 3 })
        assertTrue(findInWorkbook(book, q("5000")).none { it.row == 3 && it.col == 3 })
    }

    @Test
    fun skipsHiddenRowsAndColumns() {
        fun cell(t: String) = SheetCell(t, CellKind.TEXT, CellStyle())
        val sheet = Sheet(
            "S",
            arrayOf(SheetRow(intArrayOf(0, 1), arrayOf(cell("táo"), cell("táo ẩn"))), SheetRow(intArrayOf(0), arrayOf(cell("táo hàng ẩn")))),
            floatArrayOf(48f, 0f),
            floatArrayOf(15f, 0f),
            emptyList(),
        )
        val two = Workbook(OfficeFormat.XLSX, listOf(sheet, sheet))
        assertEquals(listOf(0 to 0, 1 to 0), findInWorkbook(two, q("tao")).map { it.sheet to it.col })
    }

    @Test
    fun findsTextInShapesAndTables() {
        val p = OfficeReader.read(resource("mau_powerpoint.pptx")) as Presentation
        val found = findInSlides(p, q("phan trang"))
        assertTrue(found.isNotEmpty())
        assertEquals(1, found.first().slide)
        // Every match points at the matching characters of its paragraph.
        for (m in findInSlides(p, q("doanh thu"))) {
            val text = paragraphText(m.body.paragraphs[m.para]).substring(m.range.first, m.range.last + 1)
            assertEquals("doanh thu", TextSearch.fold(text).text)
        }
        assertTrue(findInSlides(p, q("doanh thu")).any { it.slide == 3 })
    }
}
