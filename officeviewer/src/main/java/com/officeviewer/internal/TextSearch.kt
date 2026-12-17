package com.officeviewer.internal

import java.text.Normalizer

/**
 * Finds text the way people type it: upper and lower case are the same, and so are letters with
 * and without accents ("tieng viet" finds "Tiếng Việt", "đ" and "d" match).
 */
internal object TextSearch {
    /** [text] folded for matching, with the index in the original string of each folded char. */
    class Folded(val text: String, val origin: IntArray)

    private val cache = java.util.concurrent.ConcurrentHashMap<Char, String>()

    fun fold(s: String): Folded {
        val sb = StringBuilder(s.length)
        var origin = IntArray(s.length + 4)
        fun add(c: Char, i: Int) {
            if (sb.length == origin.size) origin = origin.copyOf(origin.size * 2)
            origin[sb.length] = i
            sb.append(c)
        }
        for (i in s.indices) {
            val c = s[i]
            when {
                c.code < 0x80 -> add(c.lowercaseChar(), i)
                c == ' ' -> add(' ', i)
                Character.isSurrogate(c) -> add(c, i)
                else -> for (f in foldChar(c)) add(f, i)
            }
        }
        return Folded(sb.toString(), origin)
    }

    /** Lower case, without accents; may be empty (a lone accent mark) or longer than one char. */
    private fun foldChar(c: Char): String = cache.getOrPut(c) {
        if (c == 'đ' || c == 'Đ') return@getOrPut "d"
        val sb = StringBuilder(2)
        for (d in Normalizer.normalize(c.toString(), Normalizer.Form.NFD)) {
            if (Character.getType(d) == Character.NON_SPACING_MARK.toInt()) continue
            sb.append(d.lowercaseChar())
        }
        sb.toString()
    }

    /** Whether [folded] (from [query]) occurs in [text]. */
    fun contains(text: String, folded: String): Boolean {
        if (folded.isEmpty() || text.length < folded.length / 2) return false
        val sb = StringBuilder(text.length)
        for (c in text) {
            when {
                c.code < 0x80 -> sb.append(c.lowercaseChar())
                c == '\u00A0' -> sb.append(' ')
                Character.isSurrogate(c) -> sb.append(c)
                else -> sb.append(foldChar(c))
            }
        }
        return sb.indexOf(folded) >= 0
    }

    /** The folded form of a query; blank queries find nothing. */
    fun query(q: String): String? = fold(q).text.takeIf { it.isNotBlank() }

    /**
     * Where [folded] (from [query]) occurs in [text]: ranges of indices in [text], in order and
     * not overlapping.
     */
    fun findAll(text: String, folded: String): List<IntRange> {
        if (folded.isEmpty() || text.isEmpty()) return emptyList()
        val f = fold(text)
        val out = ArrayList<IntRange>()
        var from = 0
        while (true) {
            val at = f.text.indexOf(folded, from)
            if (at < 0) break
            val end = at + folded.length
            out.add(f.origin[at] until f.origin[end - 1] + 1)
            from = end
        }
        return out
    }
}
