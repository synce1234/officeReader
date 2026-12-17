package com.officeviewer.internal

import com.officeviewer.model.LinkTarget

/** Reading where hyperlinks go, shared by the readers and the views. */
internal object Hyperlinks {
    /**
     * The target of a Word HYPERLINK field from its code, such as
     * `HYPERLINK "https://example.com" \o "tip"` or `HYPERLINK \l "Chapter2"`. Null for other fields.
     */
    fun fieldLink(instr: String): LinkTarget? {
        val tokens = tokens(instr)
        if (tokens.firstOrNull()?.uppercase() != "HYPERLINK") return null
        var url: String? = null
        var anchor: String? = null
        var i = 1
        while (i < tokens.size) {
            val t = tokens[i]
            when {
                t.equals("\\l", true) -> anchor = tokens.getOrNull(++i)
                t.startsWith("\\") -> if (t.lowercase() in SWITCHES_WITH_ARG) i++
                url == null -> url = t
            }
            i++
        }
        return target(url, anchor)
    }

    /** A target from a link's address and its place inside the document, either of which may be missing. */
    fun target(url: String?, anchor: String?): LinkTarget? {
        val u = url?.trim().orEmpty()
        val a = anchor?.trim().orEmpty()
        return when {
            u.isNotEmpty() -> LinkTarget.Url(if (a.isEmpty()) u else "$u#$a")
            a.isNotEmpty() -> LinkTarget.Bookmark(a)
            else -> null
        }
    }

    /**
     * The sheet (by index in [sheetNames]), row and column of the first cell of an Excel reference such as
     * "B3", "Sheet2!B3:C4" or "'Năm 2026'!$A$1". A reference without a sheet is in [currentSheet].
     */
    fun cell(reference: String, sheetNames: List<String>, currentSheet: Int): Triple<Int, Int, Int>? {
        var ref = reference.trim().removePrefix("#")
        var sheet = currentSheet
        val bang = ref.lastIndexOf('!')
        if (bang >= 0) {
            val name = ref.substring(0, bang).let {
                if (it.length >= 2 && it.startsWith("'") && it.endsWith("'")) it.substring(1, it.length - 1).replace("''", "'") else it
            }
            sheet = sheetNames.indexOfFirst { it.equals(name, ignoreCase = true) }
            if (sheet < 0) return null
            ref = ref.substring(bang + 1)
        }
        val m = CELL.matchEntire(ref.substringBefore(':')) ?: return null
        var col = 0
        for (ch in m.groupValues[1].uppercase()) col = col * 26 + (ch - 'A' + 1)
        val row = m.groupValues[2].toIntOrNull() ?: return null
        if (col < 1 || row < 1) return null
        return Triple(sheet, row - 1, col - 1)
    }

    private val CELL = Regex("""\$?([A-Za-z]{1,3})\$?(\d{1,7})""")

    private val SWITCHES_WITH_ARG = setOf("\\o", "\\t", "\\m")

    /** Words of a field code; quoted parts are one word, without their quotes. */
    private fun tokens(s: String): List<String> {
        val out = ArrayList<String>()
        var i = 0
        while (i < s.length) {
            val c = s[i]
            when {
                c.isWhitespace() -> i++
                c == '"' -> {
                    val end = s.indexOf('"', i + 1).let { if (it < 0) s.length else it }
                    out.add(s.substring(i + 1, end))
                    i = end + 1
                }
                else -> {
                    var end = i
                    while (end < s.length && !s[end].isWhitespace() && s[end] != '"') end++
                    out.add(s.substring(i, end))
                    i = end
                }
            }
        }
        return out
    }
}
