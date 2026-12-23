package com.officeviewer.internal.xls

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
 * has). Formulas are turned back into text; one that cannot be drops its rule.
 */
internal class XlsConditionalFormats(
    private val color: (Int) -> Int?,
    private val border: (Int, Int) -> BorderLine?,
    private val formulas: XlsFormulas,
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
        val first = formulas.text(d, p, cce1, baseRow, baseCol) ?: return null
        val second = if (cce2 > 0) formulas.text(d, p + cce1, cce2, baseRow, baseCol) ?: return null else null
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

    companion object {
        /** CF's operators, by their code. */
        private val OPERATORS = listOf(
            null, "between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual",
        )
    }
}
