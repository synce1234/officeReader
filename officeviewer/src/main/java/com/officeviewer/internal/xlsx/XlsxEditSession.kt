package com.officeviewer.internal.xlsx

import com.officeviewer.internal.NumberFormatter
import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.SheetBuilder
import com.officeviewer.internal.edit.CellStylePatch
import com.officeviewer.internal.edit.EditCommand
import com.officeviewer.internal.edit.FormulaShifter
import com.officeviewer.internal.edit.NewImage
import com.officeviewer.internal.edit.SheetEditSession
import com.officeviewer.internal.edit.XmlDom
import com.officeviewer.internal.formula.FormulaCells
import com.officeviewer.internal.formula.FormulaError
import com.officeviewer.internal.formula.FormulaGraph
import com.officeviewer.internal.formula.FormulaParser
import com.officeviewer.internal.formula.FormulaRun
import com.officeviewer.internal.formula.FormulaScope
import com.officeviewer.internal.formula.FormulaTable
import com.officeviewer.internal.formula.FormulaText
import com.officeviewer.internal.formula.NoValue
import com.officeviewer.internal.formula.TablePart
import com.officeviewer.model.CellKind
import com.officeviewer.model.CellRange
import com.officeviewer.model.CellStyle
import com.officeviewer.model.ImageData
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.Sheet
import com.officeviewer.model.SheetAnchorEnd
import com.officeviewer.model.SheetCell
import com.officeviewer.model.SheetChart
import com.officeviewer.model.SheetComment
import com.officeviewer.model.SheetDiagram
import com.officeviewer.model.SheetImage
import com.officeviewer.model.SheetLink
import com.officeviewer.model.SheetRow
import com.officeviewer.model.Workbook
import java.io.File
import java.util.Calendar
import java.util.TimeZone
import java.util.TreeMap
import kotlin.math.max
import kotlin.math.min
import kotlin.math.roundToInt

/**
 * Surgical XLSX editing session backed by an immutable baseline copy ([workingFile]) of the source
 * package.
 *
 * Uses stable row IDs (`>= 0` for original rows, `< 0` for inserted rows) so cell edits, cell
 * formatting, and row insertions/deletions compose cleanly with full multi-step Undo/Redo. On save,
 * only modified worksheets, `styles.xml`, `workbook.xml`, and row-shifted related parts (comments,
 * drawings) are patched while all untouched ZIP parts are copied byte-for-byte.
 */
internal class XlsxEditSession(
    private val parsed: XlsxParseResult,
    private val workingFile: File,
    private val streamThresholdBytes: Long = XlsxSheetPatcher.DEFAULT_STREAM_THRESHOLD_BYTES,
) : SheetEditSession {

    override val format: OfficeFormat = OfficeFormat.XLSX

    override val supportsRowEdit: Boolean = true

    override val supportsStyleEdit: Boolean = true

    override val supportsCommentEdit: Boolean = true

    override val supportsImages: Boolean = true

    override val supportsLayoutEdit: Boolean = true

    override val suggestedMimeType: String = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

    override var document: Workbook = parsed.workbook
        private set

    private val sheetCount = parsed.workbook.sheets.size

    /** The sheets as opened: those shown, then the hidden ones, which only formulas use. */
    private val baseSheets = parsed.workbook.sheets + parsed.hiddenSheets
    private val totalSheets = baseSheets.size

    /** Rows of each sheet as opened. Formulas saved without a value may be past those with something to show. */
    private val baseRowCounts = IntArray(totalSheets) { i ->
        max(baseSheets[i].rowCount, (parsed.formulas[i].keys.maxOfOrNull { XlsxSheetPatcher.keyRow(it) } ?: -1) + 1)
    }

    /** How many columns of each sheet have been in use. */
    private val usedCols = IntArray(totalSheets) { i ->
        max(baseSheets[i].colCount, (parsed.formulas[i].keys.maxOfOrNull { XlsxSheetPatcher.keyCol(it) } ?: -1) + 1)
    }

    /** Per-sheet visual row -> stable row ID (`>= 0` in base sheet, `< 0` for inserted rows). */
    private val rowOrders = Array(totalSheets) { i -> IntOrder(baseRowCounts[i]) }

    /** Per-sheet active structural row operations (pushed on redo, popped on undo). */
    private val rowOps = Array(totalSheets) { ArrayList<RowOp>() }

    private val nextRowIds = IntArray(totalSheets) { -1 }

    /** Pre-converted original formulas keyed by stable `idKey(rowId, col)`. */
    private val baseFormulas = Array(totalSheets) { i ->
        HashMap<Long, String>(parsed.formulas[i].size * 2).apply {
            for ((k, expr) in parsed.formulas[i]) {
                put(idKey(XlsxSheetPatcher.keyRow(k), XlsxSheetPatcher.keyCol(k)), expr)
            }
        }
    }

    /** Formulas of the file whose references row operations have moved, as they now are; keyed like [baseFormulas]. */
    private val movedFormulas = Array(totalSheets) { HashMap<Long, String>() }

    /** The defined names' text as it now is. */
    private var nameTexts = parsed.names.map { it.text }

    /** Sparse per-sheet cell edits keyed by stable `idKey(rowId, col)` (`""` means cleared). */
    private val edits = Array(totalSheets) { HashMap<Long, String>() }

    /** Sparse per-sheet formatting overrides keyed by stable `idKey(rowId, col)`. */
    private val stylePatches = Array(totalSheets) { HashMap<Long, CellStylePatch>() }

    /** Original comments grouped per cell (thread order kept), keyed by stable `idKey(rowId, col)`. */
    private val baseComments = Array(totalSheets) { i ->
        LinkedHashMap<Long, MutableList<SheetComment>>().apply {
            for (cm in baseSheets[i].comments) getOrPut(idKey(cm.row, cm.col)) { ArrayList(1) }.add(cm)
        }
    }

    /** Sparse per-sheet comment changes keyed by stable `idKey(rowId, col)` (`text == null` means deleted). */
    private val commentEdits = Array(totalSheets) { HashMap<Long, CommentEdit>() }

    private data class CommentEdit(val text: String?, val author: String)

    /**
     * A picture added at ([row], [col]) of the sheet as it was after its first [opsBefore] row
     * operations; the later ones move it.
     */
    private class AddedImage(val source: NewImage, val row: Int, val col: Int, val widthPt: Float, val heightPt: Float, val opsBefore: Int) {
        val data = ImageData(source.bytes, source.extension)

        fun rowAfter(ops: List<RowOp>): Int {
            var r = row
            for (i in opsBefore until ops.size) r = XlsxSheetPatcher.shiftAnchorRow(r, ops[i].at, ops[i].delta)
            return r
        }
    }

    private val addedImages = Array(totalSheets) { ArrayList<AddedImage>() }

    /** Merged areas of each sheet as it now is. */
    private val merges = Array(totalSheets) { i -> baseSheets[i].merges }

    /** Widths set for columns, in the characters the file counts them in. */
    private val colWidthEdits = Array(totalSheets) { HashMap<Int, Float>() }

    /** Heights set for rows, in points, keyed by stable row ID. */
    private val rowHeightEdits = Array(totalSheets) { HashMap<Int, Float>() }

    private val baseTables: List<SheetTable> by lazy { OpcPackage(workingFile).use { XlsxTables.read(it, parsed.sheetParts) } }

    /** The tables (list objects) of all sheets as they now are, in the order of [baseTables]; null until something changes them. */
    private var changedTables: List<SheetTable>? = null
    private val tables: List<SheetTable> get() = changedTables ?: baseTables

    /** The table and the column that each header cell names, by the cell's sheet and `idKey(rowId, col)`. */
    private val headerCells: Map<Pair<Int, Long>, Pair<Int, Int>> by lazy {
        HashMap<Pair<Int, Long>, Pair<Int, Int>>().apply {
            baseTables.forEachIndexed { t, table ->
                if (table.headers > 0) for (c in table.columns.indices) put(table.sheet to idKey(table.range.firstRow, table.range.firstCol + c), t to c)
            }
        }
    }

    /**
     * Values of the formulas worked out here, keyed by `idKey(rowId, col)`: Double, String, Boolean or
     * [FormulaError], or [STALE] for one whose value is no longer known. Others keep the file's value.
     */
    private val computed = Array(totalSheets) { HashMap<Long, Any>() }

    private val graph = FormulaGraph()
    private var graphReady = false

    /** Formulas the file has no value for. */
    private val valueless = ArrayList<Pair<Int, Long>>()

    /** Cells, by sheet, row and column, whose content has changed since formulas were last worked out. */
    private val touched = ArrayList<LongArray>()

    /** For each cell of an array formula, the cell that holds it and whether there are others; keyed by `idKey(rowId, col)`. */
    private val arrayCells = Array(totalSheets) { i ->
        HashMap<Long, Pair<Long, Boolean>>().apply {
            for ((k, range) in parsed.arrayFormulas[i]) {
                val holder = idKey(XlsxSheetPatcher.keyRow(k), XlsxSheetPatcher.keyCol(k))
                val single = range.firstRow == range.lastRow && range.firstCol == range.lastCol
                put(holder, holder to !single)
                for (r in range.firstRow..min(range.lastRow, baseRowCounts[i] - 1)) {
                    for (c in range.firstCol..min(range.lastCol, usedCols[i] - 1)) put(idKey(r, c), holder to !single)
                }
            }
        }
    }

    private fun baseStyleIdxById(sheetIndex: Int, rowId: Int, col: Int): Int {
        if (rowId < 0) return 0
        return parsed.cellStyles[sheetIndex][XlsxSheetPatcher.cellKey(rowId, col)] ?: 0
    }

    private fun baseStyleById(sheetIndex: Int, rowId: Int, col: Int): CellStyle =
        parsed.styles.getOrNull(baseStyleIdxById(sheetIndex, rowId, col)) ?: CellStyle.DEFAULT

    private fun baseRawById(sheetIndex: Int, rowId: Int, col: Int): String {
        if (rowId < 0) return ""
        val k = idKey(rowId, col)
        (movedFormulas[sheetIndex][k] ?: baseFormulas[sheetIndex][k])?.let { return it }
        val cell = baseSheets[sheetIndex].cell(rowId, col) ?: return ""
        return when {
            cell.kind == CellKind.NUMBER && !cell.number.isNaN() -> XlsxSheetPatcher.formatXmlNumber(cell.number)
            cell.kind == CellKind.EMPTY -> ""
            else -> cell.text
        }
    }

    override fun cellStyle(sheetIndex: Int, row: Int, col: Int): CellStyle {
        if (sheetIndex !in 0 until sheetCount || row < 0 || col < 0) return CellStyle.DEFAULT
        if (row >= rowOrders[sheetIndex].size) return CellStyle.DEFAULT
        val rId = rowOrders[sheetIndex][row]
        val base = baseStyleById(sheetIndex, rId, col)
        val patch = stylePatches[sheetIndex][idKey(rId, col)]
        return patch?.applyTo(base) ?: base
    }

    override fun rawCell(sheetIndex: Int, row: Int, col: Int): String {
        if (sheetIndex !in 0 until sheetCount || row < 0 || col < 0) return ""
        if (row >= rowOrders[sheetIndex].size) return ""
        val rId = rowOrders[sheetIndex][row]
        return edits[sheetIndex][idKey(rId, col)] ?: baseRawById(sheetIndex, rId, col)
    }

    override fun setCell(sheetIndex: Int, row: Int, col: Int, raw: String): EditCommand? {
        if (sheetIndex !in 0 until sheetCount || row < 0 || col < 0) return null
        var clean = if ('\r' in raw) raw.replace("\r\n", "\n").replace('\r', '\n') else raw
        val old = rawCell(sheetIndex, row, col)
        if (old == clean) return null
        val order = rowOrders[sheetIndex]
        val header = if (row < order.size) headerCells[sheetIndex to idKey(order[row], col)] else null
        clean = if (header != null) headerName(header, clean) else withTableNames(clean, sheetIndex, row, col)
        if (old == clean) return null
        val renamed = header?.let { (t, c) -> rename(t, c, clean) }

        val prevRows = order.size
        val addedRowIds = if (row >= prevRows) IntArray(row - prevRows + 1) { nextRowIds[sheetIndex]-- } else EMPTY_INTS
        val targetRowId = if (row < prevRows) order[row] else addedRowIds.last()

        val cmd = object : EditCommand {
            override fun undo() {
                putRawById(sheetIndex, targetRowId, col, old)
                renamed?.undo()
                if (addedRowIds.isNotEmpty()) order.truncate(prevRows)
                refresh(sheetIndex)
            }

            override fun redo() {
                for (id in addedRowIds) order.add(id)
                renamed?.redo()
                putRawById(sheetIndex, targetRowId, col, clean)
                refresh(sheetIndex)
            }
        }
        cmd.redo()
        return cmd
    }

    override fun updateCellStyle(sheetIndex: Int, row: Int, col: Int, patch: CellStylePatch): EditCommand? {
        if (sheetIndex !in 0 until sheetCount || row < 0 || col < 0 || patch.isEmpty) return null
        val order = rowOrders[sheetIndex]
        val prevRows = order.size
        val addedRowIds = if (row >= prevRows) IntArray(row - prevRows + 1) { nextRowIds[sheetIndex]-- } else EMPTY_INTS
        val targetRowId = if (row < prevRows) order[row] else addedRowIds.last()
        val k = idKey(targetRowId, col)
        val base = baseStyleById(sheetIndex, targetRowId, col)
        val oldPatch = stylePatches[sheetIndex][k]
        val merged = oldPatch?.merge(patch) ?: patch
        val nextPatch = if (merged.applyTo(base) == base) null else merged
        if (nextPatch == oldPatch && addedRowIds.isEmpty()) return null

        val cmd = object : EditCommand {
            override fun undo() {
                if (oldPatch == null) stylePatches[sheetIndex].remove(k) else stylePatches[sheetIndex][k] = oldPatch
                if (addedRowIds.isNotEmpty()) order.truncate(prevRows)
                refresh(sheetIndex)
            }

            override fun redo() {
                for (id in addedRowIds) order.add(id)
                if (nextPatch == null) stylePatches[sheetIndex].remove(k) else stylePatches[sheetIndex][k] = nextPatch
                refresh(sheetIndex)
            }
        }
        cmd.redo()
        return cmd
    }

    override fun cellComment(sheetIndex: Int, row: Int, col: Int): String? {
        if (sheetIndex !in 0 until sheetCount || row < 0 || col < 0) return null
        if (row >= rowOrders[sheetIndex].size) return null
        val k = idKey(rowOrders[sheetIndex][row], col)
        commentEdits[sheetIndex][k]?.let { return it.text }
        return baseComments[sheetIndex][k]?.firstOrNull()?.text
    }

    override fun setComment(sheetIndex: Int, row: Int, col: Int, text: String?, author: String): EditCommand? {
        if (sheetIndex !in 0 until sheetCount || row < 0 || col < 0) return null
        val clean = text?.replace("\r\n", "\n")?.replace('\r', '\n')?.takeIf { it.isNotBlank() }
        if (clean == cellComment(sheetIndex, row, col)) return null

        val order = rowOrders[sheetIndex]
        val prevRows = order.size
        val addedRowIds = if (row >= prevRows) IntArray(row - prevRows + 1) { nextRowIds[sheetIndex]-- } else EMPTY_INTS
        val targetRowId = if (row < prevRows) order[row] else addedRowIds.last()
        val k = idKey(targetRowId, col)
        val old = commentEdits[sheetIndex][k]
        val baseText = baseComments[sheetIndex][k]?.firstOrNull()?.text
        val next = if (clean == baseText) null else CommentEdit(clean, author)

        val cmd = object : EditCommand {
            override fun undo() {
                if (old == null) commentEdits[sheetIndex].remove(k) else commentEdits[sheetIndex][k] = old
                if (addedRowIds.isNotEmpty()) order.truncate(prevRows)
                refresh(sheetIndex)
            }

            override fun redo() {
                for (id in addedRowIds) order.add(id)
                if (next == null) commentEdits[sheetIndex].remove(k) else commentEdits[sheetIndex][k] = next
                refresh(sheetIndex)
            }
        }
        cmd.redo()
        return cmd
    }

    override fun insertImage(sheetIndex: Int, row: Int, col: Int, image: NewImage): EditCommand? {
        if (sheetIndex !in 0 until sheetCount || row !in 0 until SheetBuilder.MAX_ROWS || col !in 0 until SheetBuilder.MAX_COLS) return null
        val (w, h) = image.fit(MAX_IMAGE_PT, MAX_IMAGE_PT)
        val order = rowOrders[sheetIndex]
        val prevRows = order.size
        // Rows are added to show the whole picture; nothing is written for them.
        val heights = document.sheets[sheetIndex].rowHeightsPt
        var last = row
        var left = h - heights.getOrElse(row) { DEFAULT_ROW_PT }
        while (left > 0f && last < SheetBuilder.MAX_ROWS - 1) left -= heights.getOrElse(++last) { DEFAULT_ROW_PT }
        val addedRowIds = if (last >= prevRows) IntArray(last - prevRows + 1) { nextRowIds[sheetIndex]-- } else EMPTY_INTS
        val added = AddedImage(image, row, col, w, h, rowOps[sheetIndex].size)

        val cmd = object : EditCommand {
            override fun undo() {
                addedImages[sheetIndex].remove(added)
                if (addedRowIds.isNotEmpty()) order.truncate(prevRows)
                refresh(sheetIndex)
            }

            override fun redo() {
                for (id in addedRowIds) order.add(id)
                addedImages[sheetIndex].add(added)
                refresh(sheetIndex)
            }
        }
        cmd.redo()
        return cmd
    }

    override fun mergeCells(sheetIndex: Int, range: CellRange): EditCommand? {
        if (sheetIndex !in 0 until sheetCount || range.firstRow < 0 || range.firstCol < 0) return null
        if (range.lastRow >= SheetBuilder.MAX_ROWS || range.lastCol >= SheetBuilder.MAX_COLS) return null
        val before = merges[sheetIndex]
        // An area that is partly in the range comes in whole.
        var all = range
        while (true) {
            val next = before.filter { it.touches(all) }.fold(all) { a, m ->
                CellRange(min(a.firstRow, m.firstRow), min(a.firstCol, m.firstCol), max(a.lastRow, m.lastRow), max(a.lastCol, m.lastCol))
            }
            if (next == all) break
            all = next
        }
        if ((all.firstRow == all.lastRow && all.firstCol == all.lastCol) || all in before) return null
        if (tables.any { it.sheet == sheetIndex && it.range.touches(all) }) return null
        val after = before.filterNot { it.touches(all) } + all

        val order = rowOrders[sheetIndex]
        val prevRows = order.size
        val addedRowIds = if (all.lastRow >= prevRows) IntArray(all.lastRow - prevRows + 1) { nextRowIds[sheetIndex]-- } else EMPTY_INTS
        // As in Excel, the first value, read row by row, is kept, in the first cell; the others go.
        class Change(val rowId: Int, val col: Int, val old: String, val new: String)
        val changes = ArrayList<Change>()
        val lastCol = min(all.lastCol, max(document.sheets[sheetIndex].colCount, baseSheets[sheetIndex].colCount) - 1)
        for (r in all.firstRow..min(all.lastRow, prevRows - 1)) {
            for (c in all.firstCol..lastCol) {
                if (r == all.firstRow && c == all.firstCol) continue
                val raw = rawCell(sheetIndex, r, c)
                if (raw.isNotEmpty()) changes.add(Change(order[r], c, raw, ""))
            }
        }
        if (changes.isNotEmpty() && rawCell(sheetIndex, all.firstRow, all.firstCol).isEmpty()) {
            changes.add(Change(order[all.firstRow], all.firstCol, "", changes.first().old))
        }
        val cmd = object : EditCommand {
            override fun undo() {
                merges[sheetIndex] = before
                for (ch in changes) putRawById(sheetIndex, ch.rowId, ch.col, ch.old)
                if (addedRowIds.isNotEmpty()) order.truncate(prevRows)
                refresh(sheetIndex)
            }

            override fun redo() {
                for (id in addedRowIds) order.add(id)
                merges[sheetIndex] = after
                for (ch in changes) putRawById(sheetIndex, ch.rowId, ch.col, ch.new)
                refresh(sheetIndex)
            }
        }
        cmd.redo()
        return cmd
    }

    override fun unmergeCells(sheetIndex: Int, range: CellRange): EditCommand? {
        if (sheetIndex !in 0 until sheetCount) return null
        val before = merges[sheetIndex]
        val after = before.filterNot { it.touches(range) }
        if (after.size == before.size) return null
        val cmd = object : EditCommand {
            override fun undo() = put(before)
            override fun redo() = put(after)
            private fun put(list: List<CellRange>) {
                merges[sheetIndex] = list
                refresh(sheetIndex)
            }
        }
        cmd.redo()
        return cmd
    }

    private fun CellRange.touches(o: CellRange) =
        firstRow <= o.lastRow && lastRow >= o.firstRow && firstCol <= o.lastCol && lastCol >= o.firstCol

    override fun setColumnWidth(sheetIndex: Int, col: Int, widthPt: Float): EditCommand? {
        if (sheetIndex !in 0 until sheetCount || col !in 0 until SheetBuilder.MAX_COLS || widthPt.isNaN()) return null
        // Whole pixels, of which a character takes seven, as Excel sizes columns.
        val chars = (widthPt / 0.75f).roundToInt().coerceIn(MIN_COL_PX, MAX_COL_PX) / 7f
        val now = document.sheets[sheetIndex].columnWidthsPt
        if (SheetBuilder.charsToPt(chars) == (now.getOrNull(col) ?: DEFAULT_COL_PT)) return null
        return resize(sheetIndex, colWidthEdits[sheetIndex], col, chars, EMPTY_INTS)
    }

    override fun setRowHeight(sheetIndex: Int, row: Int, heightPt: Float): EditCommand? {
        if (sheetIndex !in 0 until sheetCount || row !in 0 until SheetBuilder.MAX_ROWS || heightPt.isNaN()) return null
        val height = ((heightPt / 0.75f).roundToInt() * 0.75f).coerceIn(MIN_ROW_PT, MAX_ROW_PT)
        if (height == (document.sheets[sheetIndex].rowHeightsPt.getOrNull(row) ?: DEFAULT_ROW_PT)) return null
        val order = rowOrders[sheetIndex]
        val added = if (row >= order.size) IntArray(row - order.size + 1) { nextRowIds[sheetIndex]-- } else EMPTY_INTS
        return resize(sheetIndex, rowHeightEdits[sheetIndex], if (added.isEmpty()) order[row] else added.last(), height, added)
    }

    private fun resize(sheetIndex: Int, sizes: HashMap<Int, Float>, key: Int, size: Float, addedRowIds: IntArray): EditCommand {
        val order = rowOrders[sheetIndex]
        val prevRows = order.size
        val before = sizes[key]
        val cmd = object : EditCommand {
            override fun undo() {
                if (before == null) sizes.remove(key) else sizes[key] = before
                if (addedRowIds.isNotEmpty()) order.truncate(prevRows)
                refresh(sheetIndex)
            }

            override fun redo() {
                for (id in addedRowIds) order.add(id)
                sizes[key] = size
                refresh(sheetIndex)
            }
        }
        cmd.redo()
        return cmd
    }

    override fun insertRow(sheetIndex: Int, at: Int): EditCommand? {
        if (sheetIndex !in 0 until sheetCount || at < 0) return null
        val order = rowOrders[sheetIndex]
        val idx = min(at, order.size)
        val newId = nextRowIds[sheetIndex]--
        val op = RowOp(idx, +1)
        val mergesBefore = merges[sheetIndex]
        val mergesAfter = shiftMerges(mergesBefore, op)
        val shifted = rowShifts(sheetIndex, at = idx, delta = +1, excludedRowId = Int.MIN_VALUE) ?: return null
        // As in Excel, a new row of a table gets the formulas its columns have.
        val filled = HashMap<Long, String>()
        for (t in shifted.newTables) {
            if (t.sheet != sheetIndex || idx <= t.range.firstRow || idx !in t.firstData..t.lastData) continue
            t.columns.forEachIndexed { c, column ->
                val f = column.formula ?: return@forEachIndexed
                // For which row other references are written is not known.
                if (FormulaShifter.offsetRelative(f, 1, 1) == f) {
                    val full = FormulaText.mapTables(FormulaText.shown(f)) { name, inner -> if (name == null) "${t.name}[$inner]" else null }
                    filled[idKey(newId, t.range.firstCol + c)] = "=$full"
                }
            }
        }
        val cmd = object : EditCommand {
            override fun undo() {
                edits[sheetIndex].keys.removeAll(filled.keys)
                order.removeAt(idx)
                rowOps[sheetIndex].removeAt(rowOps[sheetIndex].lastIndex)
                merges[sheetIndex] = mergesBefore
                shifted.undo()
                refresh(sheetIndex, shifted)
            }

            override fun redo() {
                order.insert(idx, newId)
                edits[sheetIndex].putAll(filled)
                rowOps[sheetIndex].add(op)
                merges[sheetIndex] = mergesAfter
                shifted.redo()
                refresh(sheetIndex, shifted)
            }
        }
        cmd.redo()
        return cmd
    }

    override fun deleteRow(sheetIndex: Int, at: Int): EditCommand? {
        if (sheetIndex !in 0 until sheetCount) return null
        val order = rowOrders[sheetIndex]
        if (at !in 0 until order.size) return null
        val removedId = order[at]
        val op = RowOp(at, -1)
        val mergesBefore = merges[sheetIndex]
        val mergesAfter = shiftMerges(mergesBefore, op)
        val shifted = rowShifts(sheetIndex, at = at, delta = -1, excludedRowId = removedId) ?: return null
        val cmd = object : EditCommand {
            override fun undo() {
                order.insert(at, removedId)
                rowOps[sheetIndex].removeAt(rowOps[sheetIndex].lastIndex)
                merges[sheetIndex] = mergesBefore
                shifted.undo()
                refresh(sheetIndex, shifted)
            }

            override fun redo() {
                order.removeAt(at)
                rowOps[sheetIndex].add(op)
                merges[sheetIndex] = mergesAfter
                shifted.redo()
                refresh(sheetIndex, shifted)
            }
        }
        cmd.redo()
        return cmd
    }

    /** What inserting or deleting a row does to formulas, names and tables; null when a table cannot do without the row. */
    private fun rowShifts(sheet: Int, at: Int, delta: Int, excludedRowId: Int): Shifts? {
        fun shift(i: Int, text: String) = FormulaShifter.shift(text, isRow = true, at = at, delta = delta, target = baseSheets[sheet].name, own = i == sheet)
        val next = tables.map { (if (it.sheet == sheet) it.afterRow(at, delta) else it) ?: return null }
        return Shifts(sheet, at, excludedRowId, next, inFormula = ::shift, inFile = ::shift)
    }

    /** What giving column [column] of table [table] another name does to formulas, names and tables. */
    private fun rename(table: Int, column: Int, name: String): Shifts {
        val old = tables[table].columns[column].name
        fun renamed(on: Int, text: String, file: Boolean) = if ('[' !in text) text else FormulaText.mapTables(text) { t, inner ->
            val part = if (t != null && !t.equals(tables[table].name, ignoreCase = true)) null else TablePart.parse(inner)
            // Without a table's name it is of the one the formula is in, which only formulas kept with the table itself have.
            val here = t != null || on == table
            if (part == null || !here || listOf(part.first, part.last).none { it != null && tableOf(table).column(it) == column }) null else {
                "${t.orEmpty()}[${part.withColumns { if (tableOf(table).column(it) == column) name else it }.write(file)}]"
            }
        }
        val next = tables.mapIndexed { i, t -> if (i == table) t.copy(columns = t.columns.mapIndexed { c, x -> if (c == column) x.copy(name = name) else x }) else t }
        if (old == name) return Shifts(-1, -1, Int.MIN_VALUE, next, { _, x -> x }, { _, x -> x })
        return Shifts(-1, -1, Int.MIN_VALUE, next, inFormula = { _, x -> renamed(-1, x, file = false) }, inFile = { on, x -> renamed(on, x, file = true) })
    }

    private var formulaTables: Pair<List<SheetTable>, List<FormulaTable>>? = null

    /** The tables as formulas see them, in the order of [tables]. */
    private fun formulaTables(): List<FormulaTable> {
        val now = tables
        formulaTables?.let { if (it.first === now) return it.second }
        return now.map { it.toFormulaTable() }.also { formulaTables = now to it }
    }

    private fun tableOf(index: Int) = formulaTables()[index]

    /** What a header cell becomes when given [text]: each column has a name of its own. */
    private fun headerName(cell: Pair<Int, Int>, text: String): String {
        val others = tables[cell.first].columns.filterIndexed { i, _ -> i != cell.second }.mapTo(HashSet()) { it.name.lowercase() }
        val wanted = text.take(MAX_HEADER - 5).ifBlank { "Column${cell.second + 1}" }
        var name = wanted
        var n = 2
        while (name.lowercase() in others) name = "$wanted${n++}"
        return name
    }

    /** A formula typed in a cell with its references to tables written in full, as `Table1[@Price]` for `[@price]`. */
    private fun withTableNames(raw: String, sheet: Int, row: Int, col: Int): String {
        if (raw.length < 2 || raw[0] != '=' || '[' !in raw) return raw
        return FormulaText.mapTables(raw) { name, inner ->
            val table = if (name != null) scope.table(name) else scope.tableAt(sheet, row, col)
            val part = TablePart.parse(inner)
            if (table == null || part == null) null else {
                "${table.name}[${part.withColumns { c -> table.columns.getOrElse(table.column(c)) { c } }.write(file = false)}]"
            }
        }
    }

    /** What a cell was given. A header is text, even when it looks like a number or a formula. */
    private fun input(sheet: Int, k: Long, raw: String): XlsxCellValue {
        if ((sheet to k) in headerCells) return XlsxCellValue.Text(raw)
        val value = classifyInput(raw)
        if (value !is XlsxCellValue.Formula || '[' !in raw) return value
        // Excel calls a file damaged when a formula mentions a table or column that is not there.
        var known = true
        FormulaText.mapTables(raw) { name, inner ->
            val table = name?.let { scope.table(it) }
            val part = TablePart.parse(inner)
            if (table == null || part == null || listOf(part.first, part.last).any { it != null && table.column(it) < 0 }) known = false
            null
        }
        return if (known) value else XlsxCellValue.Text(raw)
    }

    /**
     * A change to the tables and to the text of formulas, on all sheets, and of the defined names. [inFormula] and
     * [inFile] give a formula's new text: of a cell, by its sheet, and of a name or table, where names have -1.
     */
    private inner class Shifts(
        val sheet: Int, val at: Int, excludedRowId: Int, val newTables: List<SheetTable>,
        inFormula: (Int, String) -> String, inFile: (Int, String) -> String,
    ) {
        private inner class Moved(val sheet: Int, val key: Long, val edited: Boolean, val old: String, val new: String)

        private val formulas = ArrayList<Moved>()
        private val oldNames = nameTexts
        private val newNames = if (nameTexts.isEmpty()) nameTexts else nameTexts.map { inFile(-1, "=$it").substring(1) }
        private val oldTables = changedTables
        private val nextTables: List<SheetTable>
        val movesNames: Boolean

        init {
            for (i in 0 until totalSheets) {
                if (baseFormulas[i].isEmpty() && edits[i].isEmpty()) continue
                val visibleRows = rowOrders[i].toSet()
                fun visit(k: Long, raw: String, edited: Boolean) {
                    if (raw.length <= 1 || raw[0] != '=') return
                    val rId = keyRowId(k)
                    if ((i == sheet && rId == excludedRowId) || rId !in visibleRows) return
                    val next = inFormula(i, raw)
                    if (next != raw) formulas.add(Moved(i, k, edited, raw, next))
                }
                for ((k, raw) in baseFormulas[i]) visit(k, movedFormulas[i][k] ?: raw, edited = false)
                for ((k, raw) in edits[i]) visit(k, raw, edited = true)
            }
            nextTables = newTables.mapIndexed { t, table ->
                fun text(f: String?) = f?.let { inFile(if (sheet < 0) t else table.sheet, "=$it").substring(1) }
                table.copy(columns = table.columns.map { it.copy(formula = text(it.formula), totalFormula = text(it.totalFormula)) })
            }
            movesNames = oldNames != newNames || nextTables != tables
        }

        val keys: Set<Pair<Int, Long>> = formulas.mapTo(HashSet()) { it.sheet to it.key }

        fun redo() {
            for (m in formulas) put(m, m.new)
            nameTexts = newNames
            changedTables = nextTables
        }

        fun undo() {
            for (m in formulas) put(m, m.old)
            nameTexts = oldNames
            changedTables = oldTables
        }

        private fun put(m: Moved, text: String) {
            if (m.edited) edits[m.sheet][m.key] = text
            else if (text == baseFormulas[m.sheet][m.key]) movedFormulas[m.sheet].remove(m.key)
            else movedFormulas[m.sheet][m.key] = text
        }
    }

    private fun putRawById(sheetIndex: Int, rowId: Int, col: Int, raw: String) {
        val k = idKey(rowId, col)
        if (raw == baseRawById(sheetIndex, rowId, col)) edits[sheetIndex].remove(k) else edits[sheetIndex][k] = raw
        computed[sheetIndex].remove(k)
        usedCols[sheetIndex] = max(usedCols[sheetIndex], col + 1)
        val row = rowOrders[sheetIndex].indexOf(rowId)
        if (row >= 0) touched.add(longArrayOf(sheetIndex.toLong(), row.toLong(), col.toLong()))
    }

    // ---------------------------------------------------------------------- formulas

    /** Shows a change to a sheet, after working out the formulas that depend on it, on any sheet. */
    private fun refresh(sheetIndex: Int, shifts: Shifts? = null) {
        val changed = sortedSetOf(sheetIndex)
        if (shifts != null || touched.isNotEmpty()) recalculate(shifts, changed)
        touched.clear()
        for (i in changed) if (i < sheetCount) rebuildSheet(i)
    }

    private val cells = object : FormulaCells {
        override fun value(sheet: Int, row: Int, col: Int): Any? {
            val order = rowOrders[sheet]
            if (row >= order.size) return null
            val rId = order[row]
            val k = idKey(rId, col)
            computed[sheet][k]?.let { if (it === STALE) throw NoValue() else return it }
            edits[sheet][k]?.let { raw ->
                return when (val v = input(sheet, k, raw)) {
                    XlsxCellValue.Clear -> null
                    is XlsxCellValue.Text -> v.text
                    is XlsxCellValue.Number -> v.value
                    is XlsxCellValue.Bool -> v.value
                    is XlsxCellValue.Formula -> throw NoValue()
                }
            }
            if (rId < 0) return null
            val cell = baseSheets[sheet].cell(rId, col) ?: return null
            return when (cell.kind) {
                CellKind.BOOLEAN -> cell.text == "TRUE"
                CellKind.NUMBER -> if (!cell.number.isNaN()) cell.number else NumberFormatter.parseNumber(cell.text)
                CellKind.ERROR -> FormulaError.of(cell.text)
                CellKind.EMPTY -> null
                CellKind.TEXT -> cell.text
            }
        }

        override fun rowCount(sheet: Int) = rowOrders[sheet].size
        override fun colCount(sheet: Int) = usedCols[sheet]
        override fun isHidden(sheet: Int, row: Int): Boolean {
            val rId = rowOrders[sheet][row]
            return rId in 0 until baseSheets[sheet].rowCount && baseSheets[sheet].rowHeightsPt[rId] == 0f && rId !in rowHeightEdits[sheet]
        }

        override fun formula(sheet: Int, row: Int, col: Int) = graph.get(sheet, row, col)?.formula
    }

    private val scope = object : FormulaScope {
        private val sheets = HashMap<String, Int>().apply { baseSheets.forEachIndexed { i, s -> putIfAbsentCompat(s.name.lowercase(), i) } }
        private val names = HashMap<Pair<String, Int>, Int>().apply { parsed.names.forEachIndexed { i, n -> putIfAbsentCompat(n.name.lowercase() to n.sheet, i) } }

        override fun table(name: String) = formulaTables().firstOrNull { it.name.equals(name, ignoreCase = true) }
        override fun tableAt(sheet: Int, row: Int, col: Int) = formulaTables().firstOrNull { it.area.sheet == sheet && it.area.contains(row, col) }
        override fun sheet(name: String) = sheets[name.lowercase()] ?: -1
        override fun name(name: String, sheet: Int): String? {
            val lower = name.lowercase()
            return (names[lower to sheet] ?: names[lower to -1])?.let { nameTexts[it] }
        }

        private fun <K> HashMap<K, Int>.putIfAbsentCompat(key: K, value: Int) {
            if (key !in this) put(key, value)
        }
    }

    /** Tells the graph which formula, if any, is in the cell of a row now at [row]. */
    private fun track(sheet: Int, row: Int, k: Long) {
        val col = keyCol(k)
        val edited = edits[sheet][k]
        if (edited != null) {
            val isFormula = input(sheet, k, edited) is XlsxCellValue.Formula
            graph.set(sheet, row, col, if (isFormula) FormulaParser.parse(edited, scope, sheet, row, col, typed = true) else null)
            return
        }
        val array = arrayCells[sheet][k]
        val holder = array?.first ?: k
        val text = if (holder != k && holder in edits[sheet]) null else movedFormulas[sheet][holder] ?: baseFormulas[sheet][holder]
        val formula = text?.let { FormulaParser.parse(it, scope, sheet, row, col, typed = false) }
        // The cells of an array formula share its values, which are left to Excel.
        graph.set(sheet, row, col, if (array?.second == true) formula?.withoutValue() else formula, array = array != null)
    }

    private fun buildGraph() {
        graph.clear()
        valueless.clear()
        for (i in 0 until totalSheets) {
            val keys = baseFormulas[i].keys + arrayCells[i].keys + edits[i].keys
            if (keys.isEmpty()) continue
            val rows = buildRowIdToVisual(rowOrders[i])
            for (k in keys) {
                track(i, rows[keyRowId(k)] ?: continue, k)
                if (k in baseFormulas[i] && (baseSheets[i].cell(keyRowId(k), keyCol(k))?.kind ?: CellKind.EMPTY) == CellKind.EMPTY) valueless.add(i to k)
            }
        }
        graphReady = true
    }

    /** Works out the formulas that depend on the cells touched and on the row moved, and adds their sheets to [changed]. */
    private fun recalculate(shifts: Shifts?, changed: MutableSet<Int>) {
        if (edits.all { it.isEmpty() } && rowOps.all { it.isEmpty() }) {
            // All is as in the file again, and so are the values.
            for (i in 0 until totalSheets) if (computed[i].isNotEmpty()) {
                computed[i].clear()
                changed.add(i)
            }
            graphReady = false
            return
        }
        if (!graphReady || shifts != null) buildGraph() else {
            for ((sheet, row, col) in touched) track(sheet.toInt(), row.toInt(), idKey(rowOrders[sheet.toInt()][row.toInt()], col.toInt()))
        }
        val seeds = ArrayList(touched)
        for ((i, k) in valueless) {
            if (k in computed[i] || k in edits[i]) continue
            val row = rowOrders[i].indexOf(keyRowId(k))
            if (row >= 0) seeds.add(longArrayOf(i.toLong(), row.toLong(), keyCol(k).toLong()))
        }
        if (shifts != null) {
            for (e in graph.all) {
                val f = e.formula
                val here = e.sheet == shifts.sheet
                if ((here && (e.row == shifts.at || f.usesPlace)) || (f.usesNames && shifts.movesNames) || f.areas.any { it.sheet == shifts.sheet && it.r1 >= shifts.at } ||
                    (e.sheet to idKey(rowOrders[e.sheet][e.row], e.col)) in shifts.keys
                ) seeds.add(longArrayOf(e.sheet.toLong(), e.row.toLong(), e.col.toLong()))
            }
        }
        val run = FormulaRun(cells, nowSerial(parsed.date1904), parsed.date1904, scope, graph::settle)
        fun put(e: FormulaGraph.Entry, value: Any) {
            computed[e.sheet][idKey(rowOrders[e.sheet][e.row], e.col)] = value
            changed.add(e.sheet)
        }
        graph.recalculate(
            seeds,
            work = { e ->
                put(
                    e,
                    try {
                        e.formula.eval(run, e.sheet, e.row, e.col, e.array)
                    } catch (_: NoValue) {
                        STALE
                    } catch (_: StackOverflowError) {
                        STALE
                    },
                )
            },
            circular = { put(it, if (parsed.iterates) STALE else FormulaError.REF) },
        )
    }

    private fun formulaCell(value: Any, style: CellStyle, fmt: String?): SheetCell = when (value) {
        is Double -> NumberFormatter.format(value, fmt, parsed.date1904).let { SheetCell(it.text, CellKind.NUMBER, style, it.color, value) }
        is Boolean -> SheetCell(if (value) "TRUE" else "FALSE", CellKind.BOOLEAN, style)
        is FormulaError -> SheetCell(value.code, CellKind.ERROR, style)
        else -> SheetCell(NumberFormatter.formatText(value.toString(), fmt), CellKind.TEXT, style)
    }

    private fun cachedValue(value: Any): CachedValue? = when (value) {
        STALE -> null
        is Double -> CachedValue.Num(value)
        is Boolean -> CachedValue.Bool(value)
        is FormulaError -> CachedValue.Err(value.code)
        else -> CachedValue.Str(value.toString())
    }

    private fun rebuildSheet(sheetIndex: Int) {
        val baseSheet = baseSheets[sheetIndex]
        val order = rowOrders[sheetIndex]
        val ops = rowOps[sheetIndex]
        val sheetEdits = edits[sheetIndex]
        val sheetStyles = stylePatches[sheetIndex]
        val values = computed[sheetIndex]

        val sheetComments = commentEdits[sheetIndex]
        if (sheetEdits.isEmpty() && values.isEmpty() && sheetStyles.isEmpty() && sheetComments.isEmpty() && addedImages[sheetIndex].isEmpty() && merges[sheetIndex] === baseSheet.merges &&
            colWidthEdits[sheetIndex].isEmpty() && rowHeightEdits[sheetIndex].isEmpty() && ops.isEmpty() && order.size == baseRowCounts[sheetIndex] && order.isIdentity()) {
            replaceSheet(sheetIndex, baseSheet)
            return
        }

        val rowCount = order.size
        var maxCol = baseSheet.colCount - 1
        val touchedColsByRowId = HashMap<Int, HashSet<Int>>()
        for ((k, raw) in sheetEdits) {
            val rId = keyRowId(k)
            val c = keyCol(k)
            touchedColsByRowId.getOrPut(rId) { HashSet() }.add(c)
            if (raw.isNotEmpty() && c > maxCol) maxCol = c
        }
        for (k in values.keys + sheetStyles.keys) {
            val rId = keyRowId(k)
            val c = keyCol(k)
            touchedColsByRowId.getOrPut(rId) { HashSet() }.add(c)
            if (c > maxCol) maxCol = c
        }

        val defaultColPt = SheetBuilder.charsToPt(8.43f + 0.71f)
        val setWidths = colWidthEdits[sheetIndex]
        fun colWidth(c: Int) = setWidths[c]?.let { SheetBuilder.charsToPt(it) } ?: baseSheet.columnWidthsPt.getOrElse(c) { defaultColPt }
        for (img in addedImages[sheetIndex]) {
            var last = img.col
            var left = img.widthPt - colWidth(last)
            while (left > 0f && last < SheetBuilder.MAX_COLS - 1) left -= colWidth(++last)
            maxCol = max(maxCol, last)
        }
        for (c in setWidths.keys) maxCol = max(maxCol, c)
        for (m in merges[sheetIndex]) maxCol = max(maxCol, min(m.lastCol, SheetBuilder.MAX_COLS - 1))
        val colCount = max(0, maxCol + 1)
        val colWidths = FloatArray(colCount) { colWidth(it) }
        val rowHeights = FloatArray(rowCount)
        val rows = arrayOfNulls<SheetRow>(rowCount)

        for (vr in 0 until rowCount) {
            val rId = order[vr]
            val touchedCols = touchedColsByRowId[rId]
            if (rId >= 0 && touchedCols == null) {
                rows[vr] = baseSheet.rows.getOrNull(rId)
                rowHeights[vr] = baseSheet.rowHeightsPt.getOrElse(rId) { 15f }
                continue
            }
            if (rId < 0 && touchedCols == null) {
                rows[vr] = null
                rowHeights[vr] = 15f
                continue
            }

            rowHeights[vr] = if (rId >= 0) baseSheet.rowHeightsPt.getOrElse(rId) { 15f } else 15f
            val map = TreeMap<Int, SheetCell>()
            if (rId >= 0) {
                baseSheet.rows.getOrNull(rId)?.let { orig ->
                    for (i in orig.columns.indices) map[orig.columns[i]] = orig.cells[i]
                }
            }
            for (c in touchedCols!!) {
                val k = idKey(rId, c)
                val styleIdx = baseStyleIdxById(sheetIndex, rId, c)
                val baseCellStyle = parsed.styles.getOrNull(styleIdx) ?: CellStyle.DEFAULT
                val stylePatch = sheetStyles[k]
                val cellStyle = stylePatch?.applyTo(baseCellStyle) ?: baseCellStyle
                val numFmt = parsed.xfFormats.getOrNull(styleIdx)
                val editedRaw = sheetEdits[k]
                val value = values[k]
                if (value != null && value !== STALE) {
                    map[c] = formulaCell(value, cellStyle, numFmt)
                } else if (editedRaw != null) {
                    val typed = input(sheetIndex, k, editedRaw)
                    when (typed) {
                        XlsxCellValue.Clear -> {
                            if (styleIdx > 0 || stylePatch != null) {
                                map[c] = SheetCell("", CellKind.EMPTY, cellStyle)
                            } else {
                                map.remove(c)
                            }
                        }
                        is XlsxCellValue.Text -> {
                            val effectiveStyle = if ('\n' in typed.text && stylePatch?.wrap != false && !cellStyle.wrap) cellStyle.copy(wrap = true) else cellStyle
                            map[c] = SheetCell(NumberFormatter.formatText(typed.text, numFmt), CellKind.TEXT, effectiveStyle)
                        }
                        is XlsxCellValue.Number -> {
                            val formatted = NumberFormatter.format(typed.value, numFmt, parsed.date1904)
                            map[c] = SheetCell(formatted.text, CellKind.NUMBER, cellStyle, formatted.color, typed.value)
                        }
                        is XlsxCellValue.Bool -> {
                            map[c] = SheetCell(if (typed.value) "TRUE" else "FALSE", CellKind.BOOLEAN, cellStyle)
                        }
                        is XlsxCellValue.Formula -> {
                            map[c] = SheetCell(typed.expr, CellKind.TEXT, cellStyle)
                        }
                    }
                } else if (stylePatch != null) {
                    val existing = map[c]
                    map[c] = if (existing != null) {
                        SheetCell(existing.text, existing.kind, cellStyle, existing.formatColor, existing.number, existing.bar)
                    } else {
                        SheetCell("", CellKind.EMPTY, cellStyle)
                    }
                }
                val cellNow = map[c]
                if (cellNow != null && '\n' in cellNow.text) {
                    val needH = ((1 + cellNow.text.count { it == '\n' }) * 15f).coerceAtMost(409f)
                    if (needH > rowHeights[vr]) rowHeights[vr] = needH
                }
            }
            rows[vr] = buildRow(map)
        }

        for ((rId, height) in rowHeightEdits[sheetIndex]) {
            for (vr in 0 until rowCount) if (order[vr] == rId) rowHeights[vr] = height
        }

        // Shift row-dependent sheet structures cleanly for live rendering.
        val links = shiftLinks(baseSheet.links, ops)
        val comments = if (sheetComments.isEmpty()) shiftComments(baseSheet.comments, ops) else mergeComments(sheetIndex)
        // What is tied to the cells at both ends grows and shrinks with those between.
        val left = colWidths.runningFold(0f, Float::plus)
        val top = rowHeights.runningFold(0f, Float::plus)
        fun x(col: Int) = left[col.coerceIn(0, colCount)]
        fun y(row: Int) = top[row.coerceIn(0, rowCount)]
        fun width(end: SheetAnchorEnd, col: Int, dx: Float) = (x(end.col) + end.offsetXPt - x(col) - dx).coerceAtLeast(1f)
        fun height(end: SheetAnchorEnd, row: Int, dy: Float) = (y(max(row, anchorRow(end.row, ops))) + end.offsetYPt - y(row) - dy).coerceAtLeast(1f)
        val images = baseSheet.images.map {
            val r = anchorRow(it.row, ops)
            val end = it.end ?: return@map if (r == it.row) it else SheetImage(it.image, r, it.col, it.offsetXPt, it.offsetYPt, it.widthPt, it.heightPt)
            SheetImage(it.image, r, it.col, it.offsetXPt, it.offsetYPt, width(end, it.col, it.offsetXPt), height(end, r, it.offsetYPt), end)
        } + addedImages[sheetIndex].map { SheetImage(it.data, it.rowAfter(ops), it.col, 0f, 0f, it.widthPt, it.heightPt) }
        val charts = baseSheet.charts.map {
            val r = anchorRow(it.row, ops)
            val end = it.end ?: return@map if (r == it.row) it else SheetChart(it.chart, r, it.col, it.offsetXPt, it.offsetYPt, it.widthPt, it.heightPt)
            SheetChart(it.chart, r, it.col, it.offsetXPt, it.offsetYPt, width(end, it.col, it.offsetXPt), height(end, r, it.offsetYPt), end)
        }
        val diagrams = baseSheet.diagrams.map {
            val r = anchorRow(it.row, ops)
            val end = it.end ?: return@map if (r == it.row) it else SheetDiagram(it.diagram, r, it.col, it.offsetXPt, it.offsetYPt, it.widthPt, it.heightPt)
            SheetDiagram(it.diagram, r, it.col, it.offsetXPt, it.offsetYPt, width(end, it.col, it.offsetXPt), height(end, r, it.offsetYPt), end)
        }
        val frozenRows = shiftFrozenRows(baseSheet.frozenRows, ops)

        val sheet = Sheet(
            name = baseSheet.name,
            rows = rows,
            columnWidthsPt = colWidths,
            rowHeightsPt = rowHeights,
            merges = merges[sheetIndex],
            showGridLines = baseSheet.showGridLines,
            images = images,
            charts = charts,
            diagrams = diagrams,
            links = links,
            comments = comments,
            frozenRows = frozenRows,
            frozenCols = baseSheet.frozenCols,
        )

        replaceSheet(sheetIndex, sheet)
    }

    /** Live comments: originals mapped to their current rows with edits applied, then newly added ones. */
    private fun mergeComments(sheetIndex: Int): List<SheetComment> {
        val rowIdToVisual = buildRowIdToVisual(rowOrders[sheetIndex])
        val changes = commentEdits[sheetIndex]
        val out = ArrayList<SheetComment>()
        for ((k, list) in baseComments[sheetIndex]) {
            val vr = rowIdToVisual[keyRowId(k)] ?: continue
            val c = keyCol(k)
            val change = changes[k]
            if (change == null) {
                for (cm in list) out.add(SheetComment(vr, c, cm.author, cm.text, cm.date))
            } else if (change.text != null) {
                val first = list.first()
                out.add(SheetComment(vr, c, first.author, change.text, first.date))
                for (cm in list.drop(1)) out.add(SheetComment(vr, c, cm.author, cm.text, cm.date))
            }
        }
        for ((k, change) in changes) {
            if (change.text == null || k in baseComments[sheetIndex]) continue
            val vr = rowIdToVisual[keyRowId(k)] ?: continue
            out.add(SheetComment(vr, keyCol(k), change.author, change.text))
        }
        return out
    }

    private fun replaceSheet(sheetIndex: Int, sheet: Sheet) {
        val next = document.sheets.toMutableList()
        next[sheetIndex] = sheet
        document = Workbook(OfficeFormat.XLSX, next, document.activeSheet)
    }

    override fun writeTo(target: File) {
        // 1. Collect all unique (baseStyleIdx, CellStylePatch) pairs for visible styled cells and patch styles.xml once.
        val rowMaps = Array(totalSheets) { i ->
            if (edits[i].isEmpty() && stylePatches[i].isEmpty() && computed[i].isEmpty()) null else buildRowIdToVisual(rowOrders[i])
        }
        val styleRequests = LinkedHashSet<Pair<Int, CellStylePatch>>()
        for (i in 0 until totalSheets) {
            val rMap = rowMaps[i] ?: continue
            for ((k, patch) in stylePatches[i]) {
                val rId = keyRowId(k)
                if (rId !in rMap) continue
                val baseIdx = baseStyleIdxById(i, rId, keyCol(k))
                styleRequests.add(baseIdx to patch)
            }
        }
        val extraModified = HashMap<String, ByteArray>()
        var styleIndexMap: Map<Pair<Int, CellStylePatch>, Int> = emptyMap()
        if (styleRequests.isNotEmpty()) {
            OpcPackage(workingFile).use { pkg ->
                val stylesPart = pkg.relByType(parsed.mainPart, "/styles") ?: "xl/styles.xml"
                val result = XlsxStylesPatcher.patch(pkg.bytes(stylesPart), styleRequests)
                extraModified[stylesPart] = result.stylesBytes
                styleIndexMap = result.styleIndexMap
            }
        }

        val movedNames = parsed.names.mapIndexed { i, n -> nameTexts[i].takeIf { it != n.text } }
        if (movedNames.any { it != null }) {
            OpcPackage(workingFile).use { pkg -> pkg.bytes(parsed.mainPart)?.let { extraModified[parsed.mainPart] = XlsxSheetPatcher.setNames(it, movedNames) } }
        }

        OpcPackage(workingFile).use { pkg ->
            baseTables.forEachIndexed { t, old ->
                val new = tables[t]
                val totals = HashMap<Int, XlsxCellValue>()
                if (new.totals > 0) for (c in old.columns.indices) {
                    val k = idKey(old.range.lastRow, old.range.firstCol + c)
                    val raw = edits[old.sheet][k] ?: continue
                    totals[c] = input(old.sheet, k, raw).let { if (it is XlsxCellValue.Formula) XlsxCellValue.Formula(FormulaText.stored(it.expr), null) else it }
                }
                if (new != old || totals.isNotEmpty()) pkg.bytes(old.part)?.let { extraModified[old.part] = XlsxTables.patch(it, old, new, totals) }
            }
        }

        // 2. Build per-sheet surgical patches in final visual coordinates.
        val patches = HashMap<String, SheetPatch>()
        for (i in 0 until totalSheets) {
            if (edits[i].isEmpty() && computed[i].isEmpty() && movedFormulas[i].isEmpty() && stylePatches[i].isEmpty() && rowOps[i].isEmpty() && commentEdits[i].isEmpty() && addedImages[i].isEmpty() &&
                merges[i] === baseSheets[i].merges && colWidthEdits[i].isEmpty() && rowHeightEdits[i].isEmpty()
            ) continue
            val part = parsed.sheetParts[i]
            val rMap = rowMaps[i] ?: buildRowIdToVisual(rowOrders[i])
            val commentChanges = HashMap<Long, CommentChange>(commentEdits[i].size * 2)
            for ((k, change) in commentEdits[i]) {
                val vr = rMap[keyRowId(k)] ?: continue
                commentChanges[XlsxSheetPatcher.cellKey(vr, keyCol(k))] = CommentChange(change.text, change.author)
            }
            val cellValues = HashMap<Long, XlsxCellValue>(edits[i].size * 2)
            for ((k, raw) in edits[i]) {
                val vr = rMap[keyRowId(k)] ?: continue
                val vc = keyCol(k)
                val vk = XlsxSheetPatcher.cellKey(vr, vc)
                val classified = input(i, k, raw)
                cellValues[vk] = if (classified is XlsxCellValue.Formula) {
                    XlsxCellValue.Formula(FormulaText.stored(classified.expr), computed[i][k]?.let { cachedValue(it) })
                } else {
                    classified
                }
            }
            val pictures = addedImages[i].map { SheetPicture(it.source, it.rowAfter(rowOps[i]), it.col, it.widthPt, it.heightPt) }
            val uneditedCaches = HashMap<Long, CachedValue?>()
            for ((k, value) in computed[i]) {
                if (k !in edits[i]) rMap[keyRowId(k)]?.let { uneditedCaches[XlsxSheetPatcher.cellKey(it, keyCol(k))] = cachedValue(value) }
            }
            val formulaTexts = HashMap<Long, String>()
            for ((k, text) in movedFormulas[i]) {
                if (k !in edits[i]) rMap[keyRowId(k)]?.let { formulaTexts[XlsxSheetPatcher.cellKey(it, keyCol(k))] = FormulaText.stored(text).substring(1) }
            }
            val resolvedStyles = HashMap<Long, Int>(stylePatches[i].size * 2)
            for ((k, patch) in stylePatches[i]) {
                val rId = keyRowId(k)
                val vr = rMap[rId] ?: continue
                val vc = keyCol(k)
                val baseIdx = baseStyleIdxById(i, rId, vc)
                styleIndexMap[baseIdx to patch]?.let { resolvedStyles[XlsxSheetPatcher.cellKey(vr, vc)] = it }
            }
            // Row operations alone move the file's own merged areas.
            val moved = shiftMerges(baseSheets[i].merges, rowOps[i])
            val heights = HashMap<Int, Float>()
            for ((rId, height) in rowHeightEdits[i]) rMap[rId]?.let { heights[it] = height }
            patches[part] = SheetPatch(
                cellValues, uneditedCaches, resolvedStyles, rowOps[i].toList(), commentChanges, pictures,
                merges = merges[i].takeIf { it.toSet() != moved.toSet() },
                colWidths = colWidthEdits[i].toMap(),
                rowHeights = heights,
                formulaTexts = formulaTexts,
            )
        }
        XlsxSheetPatcher.save(workingFile, target, parsed.mainPart, patches, streamThresholdBytes, extraModified)
    }

    override fun close() {
        workingFile.delete()
    }

    private class IntOrder(initialCount: Int) {
        private var data = IntArray(max(8, initialCount)) { if (it < initialCount) it else 0 }
        var size = initialCount
            private set

        operator fun get(index: Int): Int = data[index]

        fun add(value: Int) {
            ensure(size + 1)
            data[size++] = value
        }

        fun insert(index: Int, value: Int) {
            ensure(size + 1)
            if (index < size) System.arraycopy(data, index, data, index + 1, size - index)
            data[index] = value
            size++
        }

        fun removeAt(index: Int): Int {
            val old = data[index]
            val tail = size - index - 1
            if (tail > 0) System.arraycopy(data, index + 1, data, index, tail)
            size--
            return old
        }

        fun indexOf(value: Int): Int {
            if (value in 0 until size && data[value] == value) return value
            for (i in 0 until size) if (data[i] == value) return i
            return -1
        }

        fun truncate(newSize: Int) {
            if (newSize < size) size = newSize
        }

        fun isIdentity(): Boolean {
            for (i in 0 until size) if (data[i] != i) return false
            return true
        }

        fun toSet(): HashSet<Int> {
            val set = HashSet<Int>(size * 2)
            for (i in 0 until size) set.add(data[i])
            return set
        }

        private fun ensure(needed: Int) {
            if (needed <= data.size) return
            data = data.copyOf(max(needed, data.size * 2))
        }
    }

    companion object {
        /** Stands for the value of a formula that can no longer be told. */
        private val STALE = Any()

        private val EMPTY_INTS = IntArray(0)
        private const val DEFAULT_ROW_PT = 15f
        private const val DEFAULT_COL_PT = 48f

        /** Sizes a column or row can be given; narrower ones would be hard to take hold of again. */
        private const val MIN_COL_PX = 12
        private const val MAX_COL_PX = 1790
        private const val MIN_ROW_PT = 6f
        private const val MAX_ROW_PT = 409.5f

        /** A picture put on a sheet is at most this wide and high. */
        private const val MAX_IMAGE_PT = 360f

        /** The most characters a table's column name has in Excel. */
        private const val MAX_HEADER = 255

        private fun idKey(rowId: Int, col: Int): Long = (rowId.toLong() shl 32) or (col.toLong() and 0xFFFFFFFFL)
        private fun keyRowId(k: Long): Int = (k shr 32).toInt()
        private fun keyCol(k: Long): Int = k.toInt()

        private fun buildRowIdToVisual(order: IntOrder): HashMap<Int, Int> {
            val map = HashMap<Int, Int>(order.size * 2)
            for (vr in 0 until order.size) map[order[vr]] = vr
            return map
        }

        private fun shiftMerges(base: List<CellRange>, ops: List<RowOp>): List<CellRange> {
            if (ops.isEmpty() || base.isEmpty()) return base
            var list = base
            for (op in ops) list = shiftMerges(list, op)
            return list
        }

        private fun shiftMerges(base: List<CellRange>, op: RowOp): List<CellRange> =
            if (base.isEmpty()) base else base.mapNotNull { XlsxSheetPatcher.shiftMergeRows(it, op.at, op.delta) }

        private fun anchorRow(row: Int, ops: List<RowOp>): Int = ops.fold(row) { r, op -> XlsxSheetPatcher.shiftAnchorRow(r, op.at, op.delta) }

        private fun shiftLinks(base: List<SheetLink>, ops: List<RowOp>): List<SheetLink> {
            if (ops.isEmpty() || base.isEmpty()) return base
            var list = base
            for (op in ops) {
                list = list.mapNotNull { l -> XlsxSheetPatcher.shiftRangeRows(l.range, op.at, op.delta)?.let { SheetLink(it, l.target) } }
            }
            return list
        }

        private fun shiftComments(base: List<SheetComment>, ops: List<RowOp>): List<SheetComment> {
            if (ops.isEmpty() || base.isEmpty()) return base
            var list = base
            for (op in ops) {
                list = list.mapNotNull { cm ->
                    XlsxSheetPatcher.shiftPointRow(cm.row, op.at, op.delta)?.let { nr ->
                        SheetComment(nr, cm.col, cm.author, cm.text, cm.date)
                    }
                }
            }
            return list
        }

        private fun shiftFrozenRows(base: Int, ops: List<RowOp>): Int {
            if (ops.isEmpty() || base <= 0) return base
            var fr = base
            for (op in ops) {
                if (op.delta > 0 && op.at < fr) fr += op.delta
                else if (op.delta < 0 && op.at < fr) fr = (fr + op.delta).coerceAtLeast(0)
            }
            return fr
        }

        internal fun classifyInput(raw: String): XlsxCellValue {
            if (raw.isEmpty()) return XlsxCellValue.Clear
            if (raw.length > 1 && raw[0] == '=') return if (FormulaText.isWhole(raw)) XlsxCellValue.Formula(raw, cached = null) else XlsxCellValue.Text(raw)
            val trimmed = raw.trim()
            if (trimmed.equals("TRUE", ignoreCase = true)) return XlsxCellValue.Bool(true)
            if (trimmed.equals("FALSE", ignoreCase = true)) return XlsxCellValue.Bool(false)
            parseStrictNumber(trimmed)?.let { return XlsxCellValue.Number(it) }
            return XlsxCellValue.Text(raw)
        }

        /** Parses a plain numeric literal while keeping leading-zero identifiers like "00123" as text. */
        private fun parseStrictNumber(s: String): Double? {
            if (s.isEmpty()) return null
            val body = if (s[0] == '+' || s[0] == '-') s.substring(1) else s
            if (body.isEmpty()) return null
            if (body.length > 1 && body[0] == '0' && body[1] in '0'..'9') return null
            val d = NumberFormatter.parseNumber(s) ?: return null
            return if (d.isNaN() || d.isInfinite()) null else d
        }

        private fun buildRow(map: TreeMap<Int, SheetCell>): SheetRow? {
            if (map.isEmpty()) return null
            val cols = IntArray(map.size)
            val cells = Array(map.size) { SheetCell("", CellKind.EMPTY, CellStyle.DEFAULT) }
            var i = 0
            for ((c, cell) in map) {
                cols[i] = c
                cells[i] = cell
                i++
            }
            return SheetRow(cols, cells)
        }

        private const val DAY_MS = 86_400_000L

        /** The date and time now, as Excel counts them. */
        private fun nowSerial(date1904: Boolean): Double {
            val epoch = Calendar.getInstance(TimeZone.getTimeZone("UTC")).apply {
                clear()
                if (date1904) set(1904, Calendar.JANUARY, 1) else set(1899, Calendar.DECEMBER, 30)
            }.timeInMillis
            val now = Calendar.getInstance()
            val utc = Calendar.getInstance(TimeZone.getTimeZone("UTC")).apply {
                clear()
                set(now.get(Calendar.YEAR), now.get(Calendar.MONTH), now.get(Calendar.DAY_OF_MONTH), now.get(Calendar.HOUR_OF_DAY), now.get(Calendar.MINUTE), now.get(Calendar.SECOND))
            }
            return (utc.timeInMillis - epoch).toDouble() / DAY_MS
        }
    }
}
