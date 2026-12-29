package com.officeviewer.internal.formula

import com.officeviewer.internal.formula.FormulaError.VALUE

/** The functions that read and divide text, such as DATEVALUE, NUMBERVALUE and TEXTSPLIT. */
internal object FormulaStrings {
    private fun wrong(): Nothing = throw Fail(VALUE)

    /** NUMBERVALUE: the number [text] is with these characters for the decimal point and between thousands. */
    fun number(text: String, point: String, group: String): Double {
        if (point.isEmpty() || group.isEmpty()) wrong()
        val p = point[0]
        val g = group[0]
        val t = text.filterNot { it.isWhitespace() }
        if (t.isEmpty()) return 0.0
        val body = t.trimEnd('%')
        val at = body.indexOf(p)
        if (at >= 0 && (body.indexOf(p, at + 1) >= 0 || body.indexOf(g, at) >= 0)) wrong()
        val plain = buildString { for (c in body) if (c == p) append('.') else if (c != g) append(if (c == '.') 'x' else c) }
        val n = Values.parse(plain) ?: wrong()
        return (1..t.length - body.length).fold(n) { x, _ -> x / 100 }
    }

    // ------------------------------------------------------------------ dates and times

    private val MONTHS = listOf("january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november", "december")
    private val YEAR_FIRST = Regex("""(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})""")
    private val YEAR_LAST = Regex("""(\d{1,2})[-/.](\d{1,2})[-/.](\d{4}|\d{2})""")
    private val DAY_MONTH = Regex("""(\d{1,2})[- ]?([a-z]{3,9})[- ,]+(\d{4}|\d{2})""")
    private val MONTH_DAY = Regex("""([a-z]{3,9})[- ]?(\d{1,2})[- ,]+(\d{4}|\d{2})""")
    private val TIME = Regex("""(?:^|\s)(\d{1,4}):(\d{1,2})(?::(\d{1,2}(?:\.\d+)?))?\s*([ap]m)?$""")

    /**
     * What [text] says as a date and as a time. Whether 3/4/2024 is in March or April depends on the settings of the
     * computer, so that stays unknown, as do other ways of writing that are not certain to be read alike everywhere.
     */
    private fun moment(text: String, dates: FormulaDates): Pair<Double?, Double?> {
        val t = text.trim().lowercase()
        if (t.none { it.isDigit() } || Values.parse(t) != null) wrong()
        val time = TIME.find(t)
        val day = (if (time == null) t else t.substring(0, time.range.first)).trim()
        val part = time?.let {
            val (h, m, s, half) = it.destructured
            val seconds = s.toDoubleOrNull() ?: 0.0
            if (m.toInt() > 59 || seconds >= 60 || half.isNotEmpty() && h.toInt() !in 0..12) wrong()
            val hours = if (half.isEmpty()) h.toInt() else h.toInt() % 12 + if (half == "pm") 12 else 0
            ((hours * 3600.0 + m.toInt() * 60 + seconds) / 86_400).let { d -> d - Math.floor(d) }
        }
        return (if (day.isEmpty()) null else date(day, dates)) to part
    }

    private fun date(t: String, dates: FormulaDates): Double {
        fun year(y: String) = y.toInt().let { if (y.length > 2) it else if (it < 30) 2000 + it else 1900 + it }
        fun month(name: String) = MONTHS.indexOfFirst { it == name || it.take(3) == name }.let { if (it < 0) throw NoValue() else it + 1 }
        fun serial(y: Int, m: Int, d: Int): Double {
            if (m !in 1..12 || d < 1) wrong()
            val n = try {
                dates.serial(y.toDouble(), m.toDouble(), d.toDouble())
            } catch (_: Fail) {
                wrong()
            }
            return if (dates.civil(n)[2] != d) wrong() else n
        }
        YEAR_FIRST.matchEntire(t)?.destructured?.let { (y, m, d) -> return serial(y.toInt(), m.toInt(), d.toInt()) }
        YEAR_LAST.matchEntire(t)?.destructured?.let { (a, b, y) ->
            val one = a.toInt()
            val other = b.toInt()
            if (one <= 12 && other <= 12 && one != other) throw NoValue()
            return if (one > 12) serial(year(y), other, one) else serial(year(y), one, other)
        }
        DAY_MONTH.matchEntire(t)?.destructured?.let { (d, m, y) -> return serial(year(y), month(m), d.toInt()) }
        MONTH_DAY.matchEntire(t)?.destructured?.let { (m, d, y) -> return serial(year(y), month(m), d.toInt()) }
        throw NoValue()
    }

    fun dateValue(text: String, dates: FormulaDates): Double = moment(text, dates).first ?: 0.0

    fun timeValue(text: String, dates: FormulaDates): Double = moment(text, dates).second ?: 0.0

    // ------------------------------------------------------------------ TEXTBEFORE, TEXTAFTER and TEXTSPLIT

    /** Where in [text] one of [marks] is, from left to right; of several at one place the longest counts. */
    private fun places(text: String, marks: List<String>, ignoreCase: Boolean): List<IntRange> {
        val out = ArrayList<IntRange>()
        var i = 0
        while (i < text.length) {
            val m = marks.filter { text.startsWith(it, i, ignoreCase) }.maxOfOrNull { it.length } ?: 0
            if (m > 0) out.add(i until i + m)
            i += maxOf(m, 1)
        }
        return out
    }

    /** What is before or [after] the [nth] of [marks], counted from the end below zero; null when there are fewer. */
    fun beside(text: String, marks: List<String>, nth: Int, ignoreCase: Boolean, matchEnd: Boolean, after: Boolean): String? {
        if (nth == 0 || nth > text.length && text.isNotEmpty()) wrong()
        if (marks.any { it.isEmpty() }) return if ((nth > 0) == after) text else ""
        val all = places(text, marks, ignoreCase)
        val hit = all.getOrNull(if (nth > 0) nth - 1 else all.size + nth)
        if (hit != null) return if (after) text.substring(hit.last + 1) else text.substring(0, hit.first)
        if (!matchEnd) return null
        // What counts as the end when it is counted from there is not documented.
        if (nth < 0) throw NoValue()
        return if (nth == all.size + 1) (if (after) "" else text) else null
    }

    private fun parts(text: String, marks: List<String>, ignoreCase: Boolean, skipEmpty: Boolean): List<String> {
        if (marks.any { it.isEmpty() }) wrong()
        var from = 0
        val out = ArrayList<String>()
        for (p in places(text, marks, ignoreCase)) {
            out.add(text.substring(from, p.first))
            from = p.last + 1
        }
        out.add(text.substring(from))
        return if (skipEmpty) out.filter { it.isNotEmpty() } else out
    }

    /** The cells that [text] is divided into by the marks between columns and those between rows, either of which may be missing. */
    fun split(text: String, columns: List<String>?, rows: List<String>?, ignoreCase: Boolean, skipEmpty: Boolean, pad: Any?): Grid {
        if (columns == null && rows == null) wrong()
        val lines = if (rows == null) listOf(text) else parts(text, rows, ignoreCase, skipEmpty)
        val cells = lines.map { if (columns == null) listOf(it) else parts(it, columns, ignoreCase, skipEmpty) }.filter { it.isNotEmpty() }
        if (cells.isEmpty()) throw NoValue()
        return FormulaArrays.build(cells.size, cells.maxOf { it.size }) { r, c -> cells[r].getOrElse(c) { pad } }
    }
}
