package com.officeviewer

import com.officeviewer.internal.TextSearch
import com.officeviewer.ui.OfficeFindState
import org.junit.Assert.assertEquals
import org.junit.Assert.assertNull
import org.junit.Test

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
}
