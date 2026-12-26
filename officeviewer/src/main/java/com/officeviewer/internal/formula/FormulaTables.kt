package com.officeviewer.internal.formula

import kotlin.math.max
import kotlin.math.min

/** A table (list object) as formulas see it. [area] has its header and total rows too. */
internal class FormulaTable(val name: String, val area: CellArea, private val headers: Int, private val totals: Int, val columns: List<String>) {
    private val firstData get() = area.r0 + headers
    private val lastData get() = area.r1 - totals

    /** Index of a column, or -1. */
    fun column(name: String): Int =
        columns.indexOfFirst { it.equals(name, ignoreCase = true) }.let { i -> if (i >= 0) i else name.trim().let { n -> columns.indexOfFirst { it.trim().equals(n, ignoreCase = true) } } }

    /** The cells [part] stands for in a formula in [row] of [sheet]: a [CellArea], a [FormulaError], or null when there is no such column. */
    fun find(part: TablePart, sheet: Int, row: Int): Any? {
        var c0 = 0
        var c1 = columns.size - 1
        if (part.first != null) {
            val a = column(part.first)
            val b = if (part.last == null) a else column(part.last)
            if (a < 0 || b < 0) return null
            c0 = min(a, b)
            c1 = max(a, b)
        }
        val items = part.items
        val r0: Int
        val r1: Int
        if (TablePart.Item.THIS_ROW in items) {
            if (sheet != area.sheet || row !in firstData..lastData) return FormulaError.VALUE
            r0 = row
            r1 = row
        } else {
            val all = TablePart.Item.ALL in items
            val data = items.isEmpty() || TablePart.Item.DATA in items
            r0 = if (all || TablePart.Item.HEADERS in items) area.r0 else if (data) firstData else area.r1
            r1 = if (all || TablePart.Item.TOTALS in items) area.r1 else if (data) lastData else area.r0
            if (!all && !data && (if (TablePart.Item.HEADERS in items) headers else totals) == 0) return FormulaError.REF
        }
        return CellArea(area.sheet, r0, area.c0 + c0, r1, area.c0 + c1)
    }
}

/** What stands in brackets after a table's name: [items], such as `#Totals`, and the columns from [first] to [last]. */
internal class TablePart(val items: Set<Item>, val first: String?, val last: String?) {
    enum class Item(val text: String) { ALL("#All"), DATA("#Data"), HEADERS("#Headers"), TOTALS("#Totals"), THIS_ROW("#This Row") }

    fun withColumns(change: (String) -> String) = TablePart(items, first?.let(change), last?.let(change))

    /** As text, without the outer brackets. A file has `[#This Row]` for what people see as `@`. */
    fun write(file: Boolean): String {
        val columns = if (first == null) "" else if (last == null) "[${escape(first)}]" else "[${escape(first)}]:[${escape(last)}]"
        if (!file && Item.THIS_ROW in items) return "@" + if (first != null && last == null && first.all { it.isLetterOrDigit() }) first else columns
        if (items.isEmpty()) return if (first != null && last == null && first.trim() == first) escape(first) else columns
        if (items.size == 1 && first == null) return items.first().text
        return (items.map { "[${it.text}]" } + listOf(columns).filter { it.isNotEmpty() }).joinToString(",")
    }

    companion object {
        private const val SPECIAL = "[]#'@"

        private fun escape(name: String) = buildString {
            for (c in name) {
                if (c in SPECIAL) append('\'')
                append(c)
            }
        }

        /** A column's name as written, or null when a bracket in it is not marked as part of it. */
        private fun unescape(text: String): String? {
            val out = StringBuilder(text.length)
            var i = 0
            while (i < text.length) {
                if (text[i] == '[' || text[i] == ']') return null
                if (text[i] == '\'' && i + 1 < text.length) i++
                out.append(text[i++])
            }
            return out.toString().takeIf { it.isNotEmpty() }
        }

        private fun item(text: String) = Item.entries.firstOrNull { it.text.equals(text.trim(), ignoreCase = true) }

        /** Reads what is between the outer brackets; null when it makes no sense. */
        fun parse(inner: String): TablePart? {
            val s = inner.trim()
            if (s.isEmpty()) return TablePart(emptySet(), null, null)
            if (s[0] == '#') return item(s)?.let { TablePart(setOf(it), null, null) }
            if (s[0] == '@') {
                val rest = s.substring(1).trim()
                if (rest.isEmpty()) return TablePart(setOf(Item.THIS_ROW), null, null)
                if (rest[0] != '[') return unescape(rest)?.let { TablePart(setOf(Item.THIS_ROW), it, null) }
                return list(rest)?.takeIf { it.items.isEmpty() }?.let { TablePart(setOf(Item.THIS_ROW), it.first, it.last) }
            }
            return if (s[0] == '[') list(s) else unescape(s)?.let { TablePart(emptySet(), it, null) }
        }

        /** `[#Headers],[#Data],[Price]:[Total]` */
        private fun list(s: String): TablePart? {
            val items = LinkedHashSet<Item>()
            var first: String? = null
            var last: String? = null
            var i = 0
            fun space() {
                while (i < s.length && s[i].isWhitespace()) i++
            }
            fun bracket(): String? {
                space()
                if (i >= s.length || s[i] != '[') return null
                val e = FormulaText.bracketEnd(s, i)
                if (e - i < 2 || s[e - 1] != ']') return null
                return s.substring(i + 1, e - 1).also {
                    i = e
                    space()
                }
            }
            while (true) {
                val text = bracket() ?: return null
                if (first != null) return null
                if (text.trimStart().startsWith('#')) items.add(item(text) ?: return null) else {
                    first = unescape(text) ?: return null
                    if (i < s.length && s[i] == ':') {
                        i++
                        last = unescape(bracket() ?: return null) ?: return null
                    }
                }
                if (i >= s.length) break
                if (s[i++] != ',') return null
            }
            val fits = items.size < 2 || items == setOf(Item.HEADERS, Item.DATA) || items == setOf(Item.DATA, Item.TOTALS)
            return if (fits) TablePart(items, first, last) else null
        }
    }
}
