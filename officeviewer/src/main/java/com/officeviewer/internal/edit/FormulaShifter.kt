package com.officeviewer.internal.edit

import com.officeviewer.internal.SheetBuilder
import kotlin.math.max
import kotlin.math.min

/**
 * Rewrites A1 cell and range references inside a formula string after a row or column is inserted
 * (`delta = +1`) or deleted (`delta = -1`) at 0-based visual index [at].
 *
 * String literals (`"..."`), function names (`LOG10(`), and cross-sheet references (`Sheet2!A1`)
 * are left untouched. References pointing directly at a deleted row or column become `#REF!`.
 */
internal object FormulaShifter {

    fun shift(formula: String, isRow: Boolean, at: Int, delta: Int): String {
        if (formula.length <= 1 || formula[0] != '=' || delta == 0) return formula
        val out = StringBuilder(formula.length + 8)
        var i = 0
        var changed = false
        while (i < formula.length) {
            val ch = formula[i]
            if (ch == '"') {
                // Copy string literal verbatim (doubled quotes escape a quote).
                out.append(ch)
                i++
                while (i < formula.length) {
                    val c = formula[i++]
                    out.append(c)
                    if (c == '"') {
                        if (i < formula.length && formula[i] == '"') out.append(formula[i++]) else break
                    }
                }
                continue
            }
            if ((ch == '$' || ch in 'A'..'Z' || ch in 'a'..'z') && !isIdentPrev(formula, i)) {
                val r1 = parseRef(formula, i)
                if (r1 != null && !isFollowedByCallOrSheet(formula, r1.end)) {
                    if (r1.end < formula.length && formula[r1.end] == ':') {
                        val r2 = parseRef(formula, r1.end + 1)
                        if (r2 != null && !isFollowedByCallOrSheet(formula, r2.end)) {
                            val rewritten = shiftRange(r1, r2, isRow, at, delta)
                            val orig = formula.substring(i, r2.end)
                            if (rewritten != orig) changed = true
                            out.append(rewritten)
                            i = r2.end
                            continue
                        }
                    }
                    val rewritten = shiftSingle(r1, isRow, at, delta)
                    val orig = formula.substring(i, r1.end)
                    if (rewritten != orig) changed = true
                    out.append(rewritten)
                    i = r1.end
                    continue
                }
            }
            out.append(ch)
            i++
        }
        return if (changed) out.toString() else formula
    }

    /**
     * Offsets relative cell references in an Excel formula (with or without leading `=`) by
     * ([dRow], [dCol]), respecting `$` absolute locks — used to expand shared formula followers.
     */
    fun offsetRelative(formula: String, dRow: Int, dCol: Int): String {
        if (formula.isEmpty() || (dRow == 0 && dCol == 0)) return formula
        val out = StringBuilder(formula.length + 8)
        var i = 0
        var changed = false
        while (i < formula.length) {
            val ch = formula[i]
            if (ch == '"') {
                out.append(ch)
                i++
                while (i < formula.length) {
                    val c = formula[i++]
                    out.append(c)
                    if (c == '"') {
                        if (i < formula.length && formula[i] == '"') out.append(formula[i++]) else break
                    }
                }
                continue
            }
            if ((ch == '$' || ch in 'A'..'Z' || ch in 'a'..'z') && !isIdentPrev(formula, i)) {
                val r = parseRef(formula, i)
                if (r != null && !isFollowedByCallOrSheet(formula, r.end)) {
                    val newRow = if (r.rowAbs) r.row else r.row + dRow
                    val newCol = if (r.colAbs) r.col else r.col + dCol
                    val rewritten = if (newRow < 0 || newCol < 0 || newRow >= SheetBuilder.MAX_ROWS || newCol >= SheetBuilder.MAX_COLS) {
                        "#REF!"
                    } else {
                        r.format(newCol = newCol, newRow = newRow)
                    }
                    if (rewritten != formula.substring(i, r.end)) changed = true
                    out.append(rewritten)
                    i = r.end
                    continue
                }
            }
            out.append(ch)
            i++
        }
        return if (changed) out.toString() else formula
    }

    private class ParsedRef(
        val colAbs: Boolean,
        val col: Int, // 0-based
        val rowAbs: Boolean,
        val row: Int, // 0-based
        val end: Int,
        val upper: Boolean,
    ) {
        fun format(newCol: Int = col, newRow: Int = row): String {
            val sb = StringBuilder(8)
            if (colAbs) sb.append('$')
            val colStr = colName(newCol)
            sb.append(if (upper) colStr else colStr.lowercase())
            if (rowAbs) sb.append('$')
            sb.append(newRow + 1)
            return sb.toString()
        }
    }

    private fun isIdentPrev(s: String, idx: Int): Boolean {
        if (idx == 0) return false
        val p = s[idx - 1]
        return p.isLetterOrDigit() || p == '_' || p == '.' || p == '!' || p == '\''
    }

    private fun isFollowedByCallOrSheet(s: String, end: Int): Boolean {
        if (end >= s.length) return false
        val next = s[end]
        return next == '(' || next == '!' || next.isLetterOrDigit() || next == '_'
    }

    private fun parseRef(s: String, start: Int): ParsedRef? {
        var i = start
        val colAbs = i < s.length && s[i] == '$'
        if (colAbs) i++
        val colStart = i
        while (i < s.length && (s[i] in 'A'..'Z' || s[i] in 'a'..'z')) i++
        val colLen = i - colStart
        if (colLen !in 1..3) return null
        val upper = s[colStart] in 'A'..'Z'
        var col = 0
        for (k in colStart until i) {
            val u = s[k].uppercaseChar()
            col = col * 26 + (u - 'A' + 1)
        }
        if (col < 1 || col > SheetBuilder.MAX_COLS) return null

        val rowAbs = i < s.length && s[i] == '$'
        if (rowAbs) i++
        val rowStart = i
        while (i < s.length && s[i] in '0'..'9') i++
        val rowLen = i - rowStart
        if (rowLen !in 1..7) return null
        val row = s.substring(rowStart, i).toIntOrNull() ?: return null
        if (row < 1 || row > SheetBuilder.MAX_ROWS) return null

        return ParsedRef(colAbs, col - 1, rowAbs, row - 1, i, upper)
    }

    private fun shiftSingle(r: ParsedRef, isRow: Boolean, at: Int, delta: Int): String {
        val idx = if (isRow) r.row else r.col
        val next = when {
            delta > 0 -> if (idx >= at) idx + delta else idx
            idx == at -> return "#REF!"
            idx > at -> idx + delta
            else -> idx
        }
        return if (isRow) r.format(newRow = next) else r.format(newCol = next)
    }

    private fun shiftRange(a: ParsedRef, b: ParsedRef, isRow: Boolean, at: Int, delta: Int): String {
        val ia = if (isRow) a.row else a.col
        val ib = if (isRow) b.row else b.col
        val lo = min(ia, ib)
        val hi = max(ia, ib)
        val newLo: Int
        val newHi: Int
        if (delta > 0) {
            newLo = if (at <= lo) lo + delta else lo
            newHi = if (at <= hi) hi + delta else hi
        } else {
            if (at < lo) {
                newLo = lo + delta
                newHi = hi + delta
            } else if (at in lo..hi) {
                if (lo == hi) return "#REF!"
                newLo = lo
                newHi = hi + delta
            } else {
                newLo = lo
                newHi = hi
            }
        }
        val na = if (ia <= ib) newLo else newHi
        val nb = if (ia <= ib) newHi else newLo
        val fa = if (isRow) a.format(newRow = na) else a.format(newCol = na)
        val fb = if (isRow) b.format(newRow = nb) else b.format(newCol = nb)
        return "$fa:$fb"
    }

    private fun colName(index: Int): String {
        val sb = StringBuilder(3)
        var n = index + 1
        while (n > 0) {
            n--
            sb.append(('A'.code + (n % 26)).toChar())
            n /= 26
        }
        return sb.reverse().toString()
    }
}
