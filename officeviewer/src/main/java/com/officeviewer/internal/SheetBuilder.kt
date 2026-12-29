package com.officeviewer.internal

import com.officeviewer.model.CellKind
import com.officeviewer.model.CellRange
import com.officeviewer.model.CellStyle
import com.officeviewer.model.Chart
import com.officeviewer.model.Diagram
import com.officeviewer.model.ImageData
import com.officeviewer.model.LinkTarget
import com.officeviewer.model.Sheet
import com.officeviewer.model.SheetAnchorEnd
import com.officeviewer.model.SheetCell
import com.officeviewer.model.SheetChart
import com.officeviewer.model.SheetComment
import com.officeviewer.model.SheetDiagram
import com.officeviewer.model.SheetImage
import com.officeviewer.model.SheetLink
import com.officeviewer.model.SheetRow
import java.util.TreeMap
import kotlin.math.abs
import kotlin.math.cos
import kotlin.math.sin

/** Collects cells and sizes while a sheet is parsed, then builds an immutable [Sheet]. */
internal class SheetBuilder(private val name: String) {
    private val rows = HashMap<Int, RowCells>()
    private var lastRowIndex = -1
    private var lastRow: RowCells? = null
    private val colWidths = HashMap<Int, Float>()
    private val rowHeights = HashMap<Int, Float>()
    private val hiddenCols = HashSet<Int>()
    private val hiddenRows = HashSet<Int>()
    private val customCols = HashSet<Int>()
    private val customRows = HashSet<Int>()
    private val merges = ArrayList<CellRange>()
    private val links = ArrayList<SheetLink>()
    private val comments = ArrayList<SheetComment>()
    var defaultColWidthPt = 48f
    var defaultRowHeightPt = 15f
    var showGridLines = true
    var frozenRows = 0
    var frozenCols = 0
    /** Conditional formatting, applied to the cells when the sheet is built. */
    val conditionalFormats = ArrayList<CondFormat>()
    /** Serial dates count from 1904, for TODAY() in conditional formatting. */
    var date1904 = false
    private val anchors = ArrayList<Anchor>()
    private var maxRow = -1
    private var maxCol = -1

    /**
     * A picture or a chart anchored from (row, col)+offset to either another cell or a fixed size,
     * all in points. Exactly one of [image] and [chart] is set.
     */
    class Anchor(
        val image: ImageData?,
        val row: Int,
        val col: Int,
        val dx: Float,
        val dy: Float,
        val toRow: Int?,
        val toCol: Int?,
        val toDx: Float,
        val toDy: Float,
        val widthPt: Float?,
        val heightPt: Float?,
        val chart: Chart? = null,
        val diagram: Diagram? = null,
        /** What it does with the cells between its ends, as DrawingML has it: `oneCell` only moves, `absolute` not even that. */
        val editAs: String? = null,
    )

    fun addCell(row: Int, col: Int, cell: SheetCell) {
        if (row < 0 || col < 0 || row >= MAX_ROWS || col >= MAX_COLS) return
        val visible = cell.kind != CellKind.EMPTY || showsWhenEmpty(cell.style)
        if (!visible) return
        val cells = if (row == lastRowIndex) lastRow!! else rows.getOrPut(row) { RowCells() }.also {
            lastRowIndex = row
            lastRow = it
        }
        cells.put(col, cell)
        if (row > maxRow) maxRow = row
        if (col > maxCol) maxCol = col
        if (cell.kind != CellKind.EMPTY && cell.style.fontSizePt > cells.maxFont) cells.maxFont = cell.style.fontSizePt
    }

    /** The cells of one row, kept in the order they come: by column in files Excel writes. */
    private class RowCells {
        private var cols = IntArray(8)
        private var cells = arrayOfNulls<SheetCell>(8)
        private var size = 0
        private var sorted = true
        var maxFont = 0f

        fun put(col: Int, cell: SheetCell) {
            if (size > 0 && col <= cols[size - 1]) {
                if (col == cols[size - 1]) {
                    cells[size - 1] = cell
                    return
                }
                sorted = false
            }
            if (size == cols.size) {
                cols = cols.copyOf(size * 2)
                cells = cells.copyOf(size * 2)
            }
            cols[size] = col
            cells[size] = cell
            size++
        }

        @Suppress("UNCHECKED_CAST")
        fun toRow(): SheetRow {
            if (sorted) return SheetRow(cols.copyOf(size), cells.copyOf(size) as Array<SheetCell>)
            // Out of order: sort by column; a later cell for the same column wins.
            val byCol = TreeMap<Int, SheetCell>()
            for (i in 0 until size) byCol[cols[i]] = cells[i]!!
            return SheetRow(byCol.keys.toIntArray(), byCol.values.toTypedArray())
        }
    }

    fun setColumnWidth(col: Int, widthPt: Float, hidden: Boolean) {
        if (col < 0 || col >= MAX_COLS) return
        colWidths[col] = widthPt
        if (hidden) hiddenCols.add(col) else hiddenCols.remove(col)
    }

    /** Someone gave the column (or row) its size: it shows also when it is a little past the last cell. */
    fun markCustomColumn(col: Int) {
        if (col in 0 until MAX_COLS) customCols.add(col)
    }

    fun markCustomRow(row: Int) {
        if (row in 0 until MAX_ROWS) customRows.add(row)
    }

    fun setRowHeight(row: Int, heightPt: Float?, hidden: Boolean) {
        if (row < 0 || row >= MAX_ROWS) return
        if (heightPt != null) rowHeights[row] = heightPt
        if (hidden) hiddenRows.add(row)
    }

    fun addLink(range: CellRange, target: LinkTarget) {
        links.add(SheetLink(range, target))
    }

    fun addComment(comment: SheetComment) {
        if (comment.row !in 0 until MAX_ROWS || comment.col !in 0 until MAX_COLS) return
        comments.add(comment)
        if (comment.row > maxRow) maxRow = comment.row
        if (comment.col > maxCol) maxCol = comment.col
    }

    fun addMerge(r: CellRange) {
        merges.add(r)
        if (r.lastRow > maxRow && r.lastRow < MAX_ROWS) maxRow = r.lastRow
        if (r.lastCol > maxCol && r.lastCol < MAX_COLS) maxCol = r.lastCol
    }

    fun addImage(a: Anchor) {
        anchors.add(a)
        maxRow = maxOf(maxRow, a.toRow ?: a.row)
        maxCol = maxOf(maxCol, a.toCol ?: a.col)
    }

    /** Height of a row as far as it is known now, in points; 0 when hidden. */
    fun rowHeight(row: Int): Float =
        if (row in hiddenRows) 0f else rowHeights[row] ?: maxOf(defaultRowHeightPt, (rows[row]?.maxFont ?: 0f) * LINE)

    /** Width of a column as far as it is known now, in points; 0 when hidden. */
    fun columnWidth(col: Int): Float = if (col in hiddenCols) 0f else colWidths[col] ?: defaultColWidthPt

    /** Makes room for the pictures and charts that have a size of their own, as far as [SPARE_CELLS] past their cell. */
    private fun coverAnchors() {
        fun cover(from: Int, needed: Float, limit: Int, size: (Int) -> Float): Int {
            var last = from
            var left = needed - size(from)
            while (left > 0.5f && last < minOf(limit, from + SPARE_CELLS)) left -= size(++last)
            return last
        }
        for (a in anchors) {
            if (a.row !in 0 until MAX_ROWS || a.col !in 0 until MAX_COLS) continue
            a.heightPt?.let { h -> maxRow = maxOf(maxRow, cover(a.row, a.dy + h, MAX_ROWS - 1, ::rowHeight)) }
            a.widthPt?.let { w -> maxCol = maxOf(maxCol, cover(a.col, a.dx + w, MAX_COLS - 1, ::columnWidth)) }
        }
    }

    fun build(): Sheet {
        coverAnchors()
        for (c in customCols.sorted()) if (c > maxCol && c <= maxCol + CUSTOM_COLS && c !in hiddenCols) maxCol = c
        for (r in customRows.sorted()) if (r > maxRow && r <= maxRow + CUSTOM_ROWS && r !in hiddenRows) maxRow = r
        val rowCount = (maxRow + 1).coerceAtLeast(1)
        val colCount = (maxCol + 1).coerceAtLeast(1)
        val widths = FloatArray(colCount) { columnWidth(it) }
        val heights = FloatArray(rowCount) { rowHeight(it) }
        val arr = arrayOfNulls<SheetRow>(rowCount)
        for ((r, cells) in rows) {
            if (r >= rowCount) continue
            arr[r] = cells.toRow()
        }
        ConditionalFormats.apply(arr, colCount, conditionalFormats, date1904)
        fun x(col: Int): Float {
            var s = 0f
            for (i in 0 until col.coerceAtMost(colCount)) s += widths[i]
            return s
        }
        fun y(row: Int): Float {
            var s = 0f
            for (i in 0 until row.coerceAtMost(rowCount)) s += heights[i]
            return s
        }
        fun w(a: Anchor) = (a.widthPt ?: ((x(a.toCol ?: a.col) + a.toDx) - (x(a.col) + a.dx))).coerceAtLeast(1f)
        fun h(a: Anchor) = (a.heightPt ?: ((y(a.toRow ?: a.row) + a.toDy) - (y(a.row) + a.dy))).coerceAtLeast(1f)
        fun end(a: Anchor) = if (a.widthPt != null || a.toRow == null || a.toCol == null || a.editAs == "oneCell") null else SheetAnchorEnd(a.toRow, a.toCol, a.toDx, a.toDy, a.editAs == "absolute")
        val images = anchors.mapNotNull { a ->
            a.image?.let { SheetImage(it, a.row, a.col, a.dx, a.dy, w(a), h(a), end(a)) }
        }
        val charts = anchors.mapNotNull { a ->
            a.chart?.let { SheetChart(it, a.row, a.col, a.dx, a.dy, w(a), h(a), end(a)) }
        }
        val diagrams = anchors.mapNotNull { a ->
            a.diagram?.let { SheetDiagram(fitted(it, w(a), h(a)), a.row, a.col, a.dx, a.dy, w(a), h(a), end(a)) }
        }
        return Sheet(
            name, arr, widths, heights, merges.toList(), showGridLines, images, charts, diagrams, links.toList(), comments.toList(),
            frozenRows.coerceIn(0, MAX_ROWS), frozenCols.coerceIn(0, MAX_COLS),
        )
    }

    /** Sheets rarely tell the size [d] was laid out for: it keeps its own size in its frame, made smaller where it would not fit. */
    private fun fitted(d: Diagram, widthPt: Float, heightPt: Float): Diagram {
        var right = 0f
        var bottom = 0f
        for (e in d.elements) {
            val t = e.xf
            val turn = Math.toRadians(t.rotation.toDouble())
            val c = abs(cos(turn)).toFloat()
            val s = abs(sin(turn)).toFloat()
            right = maxOf(right, t.x + t.w / 2 + (t.w * c + t.h * s) / 2)
            bottom = maxOf(bottom, t.y + t.h / 2 + (t.w * s + t.h * c) / 2)
        }
        return Diagram(maxOf(widthPt * EMU_PER_PT, right, 1f), maxOf(heightPt * EMU_PER_PT, bottom, 1f), d.elements).also { it.copy = d.copy }
    }

    companion object {
        private const val EMU_PER_PT = 12700f
        const val MAX_ROWS = 1_048_576
        const val MAX_COLS = 16_384

        /** How high a line of text is, for its font size. */
        const val LINE = 1.32f

        /** Whether a cell without a value is seen all the same: it is filled or has borders. */
        fun showsWhenEmpty(s: CellStyle) = s.fill != null || s.borders.run { top ?: bottom ?: left ?: right } != null
        /** How far past the cells in use a sized column or row is still shown: as far as the view scrolls. */
        private const val CUSTOM_COLS = 8
        private const val CUSTOM_ROWS = 30
        private const val SPARE_CELLS = 500

        /** Column width in characters (as stored by Excel, padding included) to points. */
        fun charsToPt(chars: Float): Float = (chars * 7f + 0.5f).toInt() * 0.75f

        /** "AB12" -> (row 11, col 27). */
        fun parseRef(ref: String): Pair<Int, Int>? {
            var i = 0
            var col = 0
            while (i < ref.length && ref[i].isLetter()) {
                col = col * 26 + (ref[i].uppercaseChar() - 'A' + 1)
                i++
            }
            if (i == 0) return null
            val row = ref.substring(i).toIntOrNull() ?: return null
            return (row - 1) to (col - 1)
        }

        fun parseRange(ref: String): CellRange? {
            val parts = ref.replace("$", "").split(':')
            val a = parseRef(parts[0]) ?: return null
            val b = if (parts.size > 1) parseRef(parts[1]) ?: return null else a
            return CellRange(
                minOf(a.first, b.first), minOf(a.second, b.second),
                maxOf(a.first, b.first), maxOf(a.second, b.second),
            )
        }
    }
}

/** The sheet with each chart replaced by what [change] makes of it; those it gives null for are left out. */
internal fun Sheet.withCharts(change: (Chart) -> Chart?): Sheet = Sheet(
    name, rows, columnWidthsPt, rowHeightsPt, merges, showGridLines, images,
    charts.mapNotNull { c -> change(c.chart)?.let { SheetChart(it, c.row, c.col, c.offsetXPt, c.offsetYPt, c.widthPt, c.heightPt, c.end) } },
    diagrams, links, comments, frozenRows, frozenCols,
)
