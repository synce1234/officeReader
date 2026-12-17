package com.officeviewer.internal.xls

import com.officeviewer.internal.CfFormula
import com.officeviewer.internal.CfRule
import com.officeviewer.internal.CfStyle
import com.officeviewer.internal.CondFormat
import com.officeviewer.internal.ole.LE
import com.officeviewer.model.BorderLine
import com.officeviewer.model.Borders
import com.officeviewer.model.CellRange

/**
 * Conditional formatting of an Excel 97–2003 sheet: a CONDFMT record names the ranges, the CF
 * records after it hold the rules (cell value comparisons and formulas, the two kinds the format
 * has). Formulas are turned back into text for [CfFormula]; one it cannot read drops its rule.
 */
internal class XlsConditionalFormats(
    private val color: (Int) -> Int?,
    private val border: (Int, Int) -> BorderLine?,
    /** Text of [cch] characters at [start], the flags byte just before it. */
    private val string: (ByteArray, Int, Int) -> String,
) {
    private val formats = ArrayList<CondFormat>()
    private var ranges: List<CellRange> = emptyList()
    private var baseRow = 0
    private var baseCol = 0
    private val rules = ArrayList<CfRule>()
    private var priority = 0

    /** CONDFMT: the ranges for the CF records that follow. */
    fun begin(d: ByteArray) {
        close()
        // ccf, nID, refBound (rows then columns), then the ranges.
        baseRow = LE.u16(d, 4)
        baseCol = LE.u16(d, 8)
        val n = LE.u16(d, 12)
        ranges = (0 until n).map { i ->
            val o = 14 + i * 8
            CellRange(LE.u16(d, o), LE.u16(d, o + 4), LE.u16(d, o + 2), LE.u16(d, o + 6))
        }
    }

    /** CF: one rule of the current CONDFMT. */
    fun rule(d: ByteArray) {
        if (ranges.isEmpty()) return
        runCatching { readRule(d) }.getOrNull()?.let { rules.add(it) }
    }

    /** All conditional formats read so far. */
    fun formats(): List<CondFormat> {
        close()
        return formats
    }

    private fun close() {
        if (ranges.isNotEmpty() && rules.isNotEmpty()) formats.add(CondFormat(ranges, rules.toList(), baseRow, baseCol))
        rules.clear()
        ranges = emptyList()
    }

    private fun readRule(d: ByteArray): CfRule? {
        val ct = LE.u8(d, 0)
        val cp = LE.u8(d, 1)
        val cce1 = LE.u16(d, 2)
        val cce2 = LE.u16(d, 4)
        // DXFN: which parts are set, then each part present.
        val f1 = LE.i32(d, 6)
        val f2 = LE.u16(d, 10)
        fun bit(n: Int) = f1 and (1 shl n) != 0
        var p = 12
        if (bit(25)) p += if (f2 and 1 != 0) LE.u16(d, p) else 2
        var color: Int? = null
        var bold: Boolean? = null
        var italic: Boolean? = null
        var underline: Boolean? = null
        var strike: Boolean? = null
        if (bit(26)) {
            val opts = LE.i32(d, p + 68)
            val notSet = LE.i32(d, p + 88)
            if (notSet and 0x02 == 0) italic = opts and 0x02 != 0
            if (notSet and 0x80 == 0) strike = opts and 0x80 != 0
            if (LE.i32(d, p + 100) == 0) bold = LE.u16(d, p + 72) >= 700
            if (LE.i32(d, p + 96) == 0) underline = LE.u8(d, p + 76) != 0
            val icv = LE.i32(d, p + 80)
            if (icv != -1) color = this.color(icv)
            p += 118
        }
        if (bit(27)) p += 8
        var borders: Borders? = null
        if (bit(28)) {
            val b1 = LE.i32(d, p)
            val b2 = LE.i32(d, p + 4)
            // A side whose "not changed" bit is set keeps the cell's own border.
            fun side(notChanged: Int, dg: Int, icv: Int) = if (bit(notChanged)) null else border(dg, icv)
            borders = Borders(
                side(12, b1 ushr 8 and 0xF, b2 and 0x7F),
                side(10, b1 and 0xF, b1 ushr 16 and 0x7F),
                side(13, b1 ushr 12 and 0xF, b2 ushr 7 and 0x7F),
                side(11, b1 ushr 4 and 0xF, b1 ushr 23 and 0x7F),
            )
            p += 8
        }
        var fill: Int? = null
        if (bit(29)) {
            val icv = LE.u16(d, p + 2)
            // A conditional fill shows its background color; the pattern color only when that is unset.
            fill = when {
                !bit(18) -> this.color(icv ushr 7 and 0x7F)
                !bit(17) -> this.color(icv and 0x7F)
                else -> null
            }
            p += 4
        }
        if (bit(30)) p += 2
        val style = CfStyle(color, bold, italic, underline, strike, fill, borders)
        val first = formula(d, p, cce1) ?: return null
        val second = if (cce2 > 0) formula(d, p + cce1, cce2) ?: return null else null
        priority++
        return when (ct) {
            1 -> CfRule(
                "cellIs", priority, style = style,
                operator = OPERATORS.getOrNull(cp) ?: return null,
                formulas = listOfNotNull(first, second),
            )
            2 -> CfRule("expression", priority, style = style, formulas = listOf(first))
            else -> null
        }
    }

    /** A parsed formula (reverse Polish tokens) written back as text; null for tokens not handled. */
    private fun formula(d: ByteArray, start: Int, len: Int): String? {
        val st = ArrayList<String>()
        var p = start
        val end = start + len
        fun pop(): String = st.removeLastOrNull() ?: throw CfFormula.Unsupported("stack")
        fun bin(op: String) {
            val b = pop()
            val a = pop()
            st.add(a + op + b)
        }
        fun call(name: String, n: Int) {
            val args = (0 until n).map { pop() }.reversed()
            st.add(name + "(" + args.joinToString(",") + ")")
        }
        fun ref(rw: Int, colField: Int, offsets: Boolean): String {
            val rowRel = colField and 0x4000 != 0
            val colRel = colField and 0x8000 != 0
            // RefN tokens hold offsets from the base cell for their relative parts.
            val row = if (offsets && rowRel) baseRow + rw.toShort() else rw
            val col = if (offsets && colRel) baseCol + (colField and 0xFF).toByte() else colField and 0x3FFF
            if (row < 0 || col < 0) throw CfFormula.Unsupported("ref")
            return (if (colRel) "" else "$") + columnName(col) + (if (rowRel) "" else "$") + (row + 1)
        }
        try {
            while (p < end) {
                val t = LE.u8(d, p++)
                when (t) {
                    0x03 -> bin("+")
                    0x04 -> bin("-")
                    0x05 -> bin("*")
                    0x06 -> bin("/")
                    0x07 -> bin("^")
                    0x08 -> bin("&")
                    0x09 -> bin("<")
                    0x0A -> bin("<=")
                    0x0B -> bin("=")
                    0x0C -> bin(">=")
                    0x0D -> bin(">")
                    0x0E -> bin("<>")
                    0x12 -> st.add("+" + pop())
                    0x13 -> st.add("-" + pop())
                    0x14 -> st.add(pop() + "%")
                    0x15 -> st.add("(" + pop() + ")")
                    0x17 -> {
                        val cch = LE.u8(d, p)
                        val wide = LE.u8(d, p + 1) and 1 != 0
                        st.add("\"" + string(d, cch, p + 2).replace("\"", "\"\"") + "\"")
                        p += 2 + cch * (if (wide) 2 else 1)
                    }
                    0x19 -> {
                        val a = LE.u8(d, p)
                        when {
                            a and 0x04 != 0 -> p += 3 + (LE.u16(d, p + 1) + 1) * 2 // CHOOSE's jump table
                            a and 0x10 != 0 -> {
                                p += 3
                                call("SUM", 1)
                            }
                            else -> p += 3
                        }
                    }
                    0x1D -> st.add(if (LE.u8(d, p++) != 0) "TRUE" else "FALSE")
                    0x1E -> {
                        st.add(LE.u16(d, p).toString())
                        p += 2
                    }
                    0x1F -> {
                        st.add(LE.f64(d, p).toString())
                        p += 8
                    }
                    0x21, 0x41, 0x61 -> {
                        val tab = LE.u16(d, p)
                        p += 2
                        call(FUNCTIONS[tab] ?: return null, FIXED_ARGS[tab] ?: return null)
                    }
                    0x22, 0x42, 0x62 -> {
                        val n = LE.u8(d, p) and 0x7F
                        val tab = LE.u16(d, p + 1) and 0x7FFF
                        p += 3
                        call(FUNCTIONS[tab] ?: return null, n)
                    }
                    0x24, 0x44, 0x64, 0x2C, 0x4C, 0x6C -> {
                        st.add(ref(LE.u16(d, p), LE.u16(d, p + 2), offsets = t and 0x0F == 0x0C))
                        p += 4
                    }
                    0x25, 0x45, 0x65, 0x2D, 0x4D, 0x6D -> {
                        val n = t and 0x0F == 0x0D
                        st.add(ref(LE.u16(d, p), LE.u16(d, p + 4), n) + ":" + ref(LE.u16(d, p + 2), LE.u16(d, p + 6), n))
                        p += 8
                    }
                    else -> return null
                }
            }
        } catch (e: CfFormula.Unsupported) {
            return null
        }
        return st.singleOrNull()
    }

    private fun columnName(c: Int): String {
        var n = c + 1
        val sb = StringBuilder()
        while (n > 0) {
            sb.insert(0, 'A' + (n - 1) % 26)
            n = (n - 1) / 26
        }
        return sb.toString()
    }

    companion object {
        /** CF's operators, by their code. */
        private val OPERATORS = listOf(
            null, "between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual",
        )

        /** Built-in functions by their BIFF number: those [CfFormula] evaluates. */
        private val FUNCTIONS = mapOf(
            0 to "COUNT", 1 to "IF", 3 to "ISERROR", 4 to "SUM", 5 to "AVERAGE", 6 to "MIN", 7 to "MAX", 8 to "ROW",
            9 to "COLUMN", 24 to "ABS", 25 to "INT", 27 to "ROUND", 32 to "LEN", 34 to "TRUE", 35 to "FALSE",
            36 to "AND", 37 to "OR", 38 to "NOT", 39 to "MOD", 70 to "WEEKDAY", 82 to "SEARCH", 112 to "LOWER",
            113 to "UPPER", 115 to "LEFT", 116 to "RIGHT", 117 to "EXACT", 118 to "TRIM", 124 to "FIND",
            127 to "ISTEXT", 128 to "ISNUMBER", 129 to "ISBLANK", 169 to "COUNTA", 221 to "TODAY", 346 to "COUNTIF",
            347 to "COUNTBLANK",
        )

        /** Arguments of the functions written with a fixed count (PtgFunc). */
        private val FIXED_ARGS = mapOf(
            3 to 1, 24 to 1, 25 to 1, 27 to 2, 32 to 1, 34 to 0, 35 to 0, 38 to 1, 39 to 2, 112 to 1, 113 to 1,
            117 to 2, 118 to 1, 127 to 1, 128 to 1, 129 to 1, 221 to 0, 346 to 2, 347 to 1,
        )
    }
}
