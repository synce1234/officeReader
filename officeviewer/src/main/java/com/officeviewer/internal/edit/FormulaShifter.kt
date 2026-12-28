package com.officeviewer.internal.edit

import com.officeviewer.internal.SheetBuilder
import com.officeviewer.internal.formula.FormulaText
import com.officeviewer.internal.formula.FormulaText.Part
import kotlin.math.max
import kotlin.math.min

/**
 * Rewrites the A1 references inside a formula: cells, ranges, whole columns (`A:C`) and whole rows (`2:5`).
 * Text in quotes, function names (`LOG10(`), references to other workbooks and structured references
 * (`Table[Column]`) are left alone.
 */
internal object FormulaShifter {

    /**
     * The formula after a row or column was inserted (`delta = +1`) or deleted (`delta = -1`) at 0-based
     * [at]. References pointing only at what was deleted become `#REF!`.
     *
     * The row or column is one of the sheet called [target]: references naming that sheet move, and those
     * naming none move when [own] says the formula is on that sheet. Without a [target], only references that
     * name no sheet move.
     */
    fun shift(formula: String, isRow: Boolean, at: Int, delta: Int, target: String? = null, own: Boolean = true): String {
        if (formula.length <= 1 || formula[0] != '=' || delta == 0) return formula
        return FormulaText.mapReferences(formula) { sheet, a, b ->
            val moves = if (sheet == null) own else target != null && sheet.equals(target, ignoreCase = true)
            if (moves) shifted(a, b, isRow, at, delta) else null
        }
    }

    /**
     * Offsets relative references in a formula (with or without leading `=`) by ([dRow], [dCol]),
     * respecting `$` locks, as when it is copied; used to expand shared formula followers.
     */
    fun offsetRelative(formula: String, dRow: Int, dCol: Int): String {
        if (formula.isEmpty() || (dRow == 0 && dCol == 0)) return formula
        return FormulaText.mapReferences(formula) { _, a, b ->
            fun moved(p: Part): Part? {
                val row = if (p.row < 0 || p.rowAbs) p.row else (p.row + dRow).also { if (it !in 0 until SheetBuilder.MAX_ROWS) return null }
                val col = if (p.col < 0 || p.colAbs) p.col else (p.col + dCol).also { if (it !in 0 until SheetBuilder.MAX_COLS) return null }
                return p.at(row, col)
            }
            val x = moved(a)
            val y = b?.let { moved(it) }
            if (x == null || (b != null && y == null)) "#REF!" else if (y == null) x.toString() else "$x:$y"
        }
    }

    private fun shifted(a: Part, b: Part?, isRow: Boolean, at: Int, delta: Int): String? {
        val ia = if (isRow) a.row else a.col
        if (ia < 0) return null // A whole column has no rows to move, nor a whole row columns.
        val limit = if (isRow) SheetBuilder.MAX_ROWS else SheetBuilder.MAX_COLS
        fun Part.to(index: Int) = if (isRow) at(index, col) else at(row, index)
        if (b == null) {
            return when {
                delta > 0 -> if (ia >= at && ia + delta >= limit) "#REF!" else a.to(if (ia >= at) ia + delta else ia).toString()
                ia == at -> "#REF!"
                else -> a.to(if (ia > at) ia + delta else ia).toString()
            }
        }
        val ib = if (isRow) b.row else b.col
        val lo = min(ia, ib)
        val hi = max(ia, ib)
        if (delta < 0 && lo == hi && lo == at) return "#REF!"
        if (lo == 0 && hi == limit - 1) return null
        val newLo = if (if (delta > 0) at <= lo else at < lo) lo + delta else lo
        // What is pushed off the sheet is cut from the range.
        val newHi = min(if (at <= hi) hi + delta else hi, limit - 1)
        if (newLo > newHi) return "#REF!"
        return if (ia <= ib) "${a.to(newLo)}:${b.to(newHi)}" else "${a.to(newHi)}:${b.to(newLo)}"
    }
}
