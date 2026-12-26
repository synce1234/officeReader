package com.officeviewer.internal.xlsx

import com.officeviewer.internal.SheetBuilder
import com.officeviewer.internal.chart.ChartCell
import com.officeviewer.internal.chart.ChartCells
import com.officeviewer.model.CellKind
import com.officeviewer.model.CellRange
import com.officeviewer.model.CellStyle
import com.officeviewer.model.Sheet

/**
 * Follows the formulas of charts to the cells of a workbook. A formula is a range, several in parentheses,
 * or a defined name (by its lowercase in [names]) for either. [format] is the number format of cells of a style.
 */
internal class XlsxChartCells(
    private val sheet: (String) -> Sheet?,
    private val names: Map<String, String>,
    private val format: (CellStyle) -> String?,
) : ChartCells {

    override fun read(formula: String, byRow: Boolean): List<ChartCell>? {
        var f = formula
        // A name may stand for another one.
        repeat(5) { f = names[f.removePrefix("=").trim().lowercase()] ?: f }
        val areas = split(f.removePrefix("=").trim().removeSurrounding("(", ")"))
        val out = ArrayList<ChartCell>()
        for (a in areas) {
            val bang = a.lastIndexOf('!')
            if (bang <= 0) return null
            val name = a.substring(0, bang).trim().removeSurrounding("'").replace("''", "'")
            val s = sheet(name) ?: return null
            out.addAll(cells(s, range(a.substring(bang + 1).trim(), s) ?: return null, byRow))
            if (out.size > MAX_CELLS) break
        }
        return out
    }

    /** The cells of a range along its length. Where it is several wide they are levels, of which the last one is meant. */
    private fun cells(s: Sheet, r: CellRange, byRow: Boolean): List<ChartCell> {
        val across = byRow || r.firstRow == r.lastRow && r.lastCol > r.firstCol
        val out = ArrayList<ChartCell>()
        for (i in if (across) r.firstCol..r.lastCol else r.firstRow..r.lastRow) {
            // Like Excel, charts leave out rows and columns that are hidden.
            val size = if (across) s.columnWidthsPt.getOrNull(i) else s.rowHeightsPt.getOrNull(i)
            if (size == 0f) continue
            val c = if (across) s.cell(r.lastRow, i) else s.cell(i, r.lastCol)
            val number = c?.number?.takeIf { c.kind == CellKind.NUMBER && it.isFinite() }
            out.add(ChartCell(c?.text ?: "", number, c?.let { format(it.style) }))
            if (out.size > MAX_CELLS) break
        }
        return out
    }

    private fun range(ref: String, s: Sheet): CellRange? {
        SheetBuilder.parseRange(ref)?.let { return it }
        // Whole columns or rows, as far as they are used.
        val (a, b) = ref.replace("$", "").split(':').takeIf { it.size == 2 } ?: return null
        val rows = a.toIntOrNull()?.let { x -> b.toIntOrNull()?.let { y -> minOf(x, y) - 1 to maxOf(x, y) - 1 } }
        if (rows != null) return CellRange(rows.first, 0, rows.second, s.colCount - 1)
        val first = SheetBuilder.parseRef("${a}1")?.second ?: return null
        val last = SheetBuilder.parseRef("${b}1")?.second ?: return null
        return CellRange(0, minOf(first, last), s.rowCount - 1, maxOf(first, last))
    }

    /** Parts between commas, save those in quoted sheet names. */
    private fun split(f: String): List<String> {
        val out = ArrayList<String>()
        var quoted = false
        var from = 0
        f.forEachIndexed { i, c ->
            if (c == '\'') quoted = !quoted
            if (c == ',' && !quoted) {
                out.add(f.substring(from, i))
                from = i + 1
            }
        }
        out.add(f.substring(from))
        return out
    }

    private companion object {
        const val MAX_CELLS = 100_000
    }
}
