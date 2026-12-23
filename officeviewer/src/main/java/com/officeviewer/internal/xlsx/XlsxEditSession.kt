package com.officeviewer.internal.xlsx

import com.officeviewer.internal.CfFormula
import com.officeviewer.internal.NumberFormatter
import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.SheetBuilder
import com.officeviewer.internal.edit.CellStylePatch
import com.officeviewer.internal.edit.EditCommand
import com.officeviewer.internal.edit.FormulaShifter
import com.officeviewer.internal.edit.NewImage
import com.officeviewer.internal.edit.SheetEditSession
import com.officeviewer.internal.edit.XmlDom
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

    /** Per-sheet visual row -> stable row ID (`>= 0` in base sheet, `< 0` for inserted rows). */
    private val rowOrders = Array(sheetCount) { i -> IntOrder(parsed.workbook.sheets[i].rowCount) }

    /** Per-sheet active structural row operations (pushed on redo, popped on undo). */
    private val rowOps = Array(sheetCount) { ArrayList<RowOp>() }

    private val nextRowIds = IntArray(sheetCount) { -1 }

    /** Pre-converted original formulas keyed by stable `idKey(rowId, col)`. */
    private val baseFormulas = Array(sheetCount) { i ->
        HashMap<Long, String>(parsed.formulas[i].size * 2).apply {
            for ((k, expr) in parsed.formulas[i]) {
                put(idKey(XlsxSheetPatcher.keyRow(k), XlsxSheetPatcher.keyCol(k)), expr)
            }
        }
    }

    /** Sparse per-sheet cell edits keyed by stable `idKey(rowId, col)` (`""` means cleared). */
    private val edits = Array(sheetCount) { HashMap<Long, String>() }

    /** Sparse per-sheet formatting overrides keyed by stable `idKey(rowId, col)`. */
    private val stylePatches = Array(sheetCount) { HashMap<Long, CellStylePatch>() }

    /** Original comments grouped per cell (thread order kept), keyed by stable `idKey(rowId, col)`. */
    private val baseComments = Array(sheetCount) { i ->
        LinkedHashMap<Long, MutableList<SheetComment>>().apply {
            for (cm in parsed.workbook.sheets[i].comments) getOrPut(idKey(cm.row, cm.col)) { ArrayList(1) }.add(cm)
        }
    }

    /** Sparse per-sheet comment changes keyed by stable `idKey(rowId, col)` (`text == null` means deleted). */
    private val commentEdits = Array(sheetCount) { HashMap<Long, CommentEdit>() }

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

    private val addedImages = Array(sheetCount) { ArrayList<AddedImage>() }

    /** Merged areas of each sheet as it now is. */
    private val merges = Array(sheetCount) { i -> parsed.workbook.sheets[i].merges }

    /** Widths set for columns, in the characters the file counts them in. */
    private val colWidthEdits = Array(sheetCount) { HashMap<Int, Float>() }

    /** Heights set for rows, in points, keyed by stable row ID. */
    private val rowHeightEdits = Array(sheetCount) { HashMap<Int, Float>() }

    /** Ranges of the tables (list objects) of each sheet as opened; their cells cannot be merged. */
    private val tableRanges: List<List<CellRange>> by lazy {
        OpcPackage(workingFile).use { pkg ->
            parsed.sheetParts.map { part ->
                pkg.rels(part).values.filter { !it.external && it.type.endsWith("/table") }.mapNotNull { rel ->
                    pkg.bytes(rel.target)?.let { XmlDom.parse(it).documentElement.getAttribute("ref") }?.let { SheetBuilder.parseRange(it) }
                }
            }
        }
    }

    /** Per-sheet freshly computed formula caches keyed by final visual `cellKey(vr, vc)`. */
    private val formulaCaches = Array(sheetCount) { HashMap<Long, CachedValue?>() }

    private fun baseStyleIdxById(sheetIndex: Int, rowId: Int, col: Int): Int {
        if (rowId < 0) return 0
        return parsed.cellStyles[sheetIndex][XlsxSheetPatcher.cellKey(rowId, col)] ?: 0
    }

    private fun baseStyleById(sheetIndex: Int, rowId: Int, col: Int): CellStyle =
        parsed.styles.getOrNull(baseStyleIdxById(sheetIndex, rowId, col)) ?: CellStyle.DEFAULT

    private fun baseRawById(sheetIndex: Int, rowId: Int, col: Int): String {
        if (rowId < 0) return ""
        val k = idKey(rowId, col)
        baseFormulas[sheetIndex][k]?.let { return it }
        val cell = parsed.workbook.sheets[sheetIndex].cell(rowId, col) ?: return ""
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
        val clean = if ('\r' in raw) raw.replace("\r\n", "\n").replace('\r', '\n') else raw
        val old = rawCell(sheetIndex, row, col)
        if (old == clean) return null

        val order = rowOrders[sheetIndex]
        val prevRows = order.size
        val addedRowIds = if (row >= prevRows) IntArray(row - prevRows + 1) { nextRowIds[sheetIndex]-- } else EMPTY_INTS
        val targetRowId = if (row < prevRows) order[row] else addedRowIds.last()

        val cmd = object : EditCommand {
            override fun undo() {
                putRawById(sheetIndex, targetRowId, col, old)
                if (addedRowIds.isNotEmpty()) order.truncate(prevRows)
                rebuildSheet(sheetIndex)
            }

            override fun redo() {
                for (id in addedRowIds) order.add(id)
                putRawById(sheetIndex, targetRowId, col, clean)
                rebuildSheet(sheetIndex)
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
                rebuildSheet(sheetIndex)
            }

            override fun redo() {
                for (id in addedRowIds) order.add(id)
                if (nextPatch == null) stylePatches[sheetIndex].remove(k) else stylePatches[sheetIndex][k] = nextPatch
                rebuildSheet(sheetIndex)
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
                rebuildSheet(sheetIndex)
            }

            override fun redo() {
                for (id in addedRowIds) order.add(id)
                if (next == null) commentEdits[sheetIndex].remove(k) else commentEdits[sheetIndex][k] = next
                rebuildSheet(sheetIndex)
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
                rebuildSheet(sheetIndex)
            }

            override fun redo() {
                for (id in addedRowIds) order.add(id)
                addedImages[sheetIndex].add(added)
                rebuildSheet(sheetIndex)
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
        if (shiftMerges(tableRanges[sheetIndex], rowOps[sheetIndex]).any { it.touches(all) }) return null
        val after = before.filterNot { it.touches(all) } + all

        val order = rowOrders[sheetIndex]
        val prevRows = order.size
        val addedRowIds = if (all.lastRow >= prevRows) IntArray(all.lastRow - prevRows + 1) { nextRowIds[sheetIndex]-- } else EMPTY_INTS
        // As in Excel, the first value, read row by row, is kept, in the first cell; the others go.
        class Change(val rowId: Int, val col: Int, val old: String, val new: String)
        val changes = ArrayList<Change>()
        val lastCol = min(all.lastCol, max(document.sheets[sheetIndex].colCount, parsed.workbook.sheets[sheetIndex].colCount) - 1)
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
                rebuildSheet(sheetIndex)
            }

            override fun redo() {
                for (id in addedRowIds) order.add(id)
                merges[sheetIndex] = after
                for (ch in changes) putRawById(sheetIndex, ch.rowId, ch.col, ch.new)
                rebuildSheet(sheetIndex)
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
                rebuildSheet(sheetIndex)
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
                rebuildSheet(sheetIndex)
            }

            override fun redo() {
                for (id in addedRowIds) order.add(id)
                sizes[key] = size
                rebuildSheet(sheetIndex)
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
        val shifted = computeFormulaShifts(sheetIndex, at = idx, delta = +1, excludedRowId = Int.MIN_VALUE)
        val cmd = object : EditCommand {
            override fun undo() {
                order.removeAt(idx)
                rowOps[sheetIndex].removeAt(rowOps[sheetIndex].lastIndex)
                merges[sheetIndex] = mergesBefore
                for (s in shifted) putRawById(sheetIndex, s.rowId, s.col, s.oldFormula)
                rebuildSheet(sheetIndex)
            }

            override fun redo() {
                order.insert(idx, newId)
                rowOps[sheetIndex].add(op)
                merges[sheetIndex] = mergesAfter
                for (s in shifted) putRawById(sheetIndex, s.rowId, s.col, s.newFormula)
                rebuildSheet(sheetIndex)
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
        val shifted = computeFormulaShifts(sheetIndex, at = at, delta = -1, excludedRowId = removedId)
        val cmd = object : EditCommand {
            override fun undo() {
                order.insert(at, removedId)
                rowOps[sheetIndex].removeAt(rowOps[sheetIndex].lastIndex)
                merges[sheetIndex] = mergesBefore
                for (s in shifted) putRawById(sheetIndex, s.rowId, s.col, s.oldFormula)
                rebuildSheet(sheetIndex)
            }

            override fun redo() {
                order.removeAt(at)
                rowOps[sheetIndex].add(op)
                merges[sheetIndex] = mergesAfter
                for (s in shifted) putRawById(sheetIndex, s.rowId, s.col, s.newFormula)
                rebuildSheet(sheetIndex)
            }
        }
        cmd.redo()
        return cmd
    }

    private class ShiftedFormula(val rowId: Int, val col: Int, val oldFormula: String, val newFormula: String)

    private fun computeFormulaShifts(sheetIndex: Int, at: Int, delta: Int, excludedRowId: Int): List<ShiftedFormula> {
        val out = ArrayList<ShiftedFormula>()
        val visibleRows = rowOrders[sheetIndex].toSet()
        fun visit(k: Long, raw: String) {
            if (raw.length <= 1 || raw[0] != '=') return
            val rId = keyRowId(k)
            if (rId == excludedRowId || rId !in visibleRows) return
            val next = FormulaShifter.shift(raw, isRow = true, at = at, delta = delta)
            if (next != raw) out.add(ShiftedFormula(rId, keyCol(k), raw, next))
        }
        for ((k, raw) in baseFormulas[sheetIndex]) {
            if (k !in edits[sheetIndex]) visit(k, raw)
        }
        for ((k, raw) in edits[sheetIndex]) {
            visit(k, raw)
        }
        return out
    }

    private fun putRawById(sheetIndex: Int, rowId: Int, col: Int, raw: String) {
        val k = idKey(rowId, col)
        if (raw == baseRawById(sheetIndex, rowId, col)) edits[sheetIndex].remove(k) else edits[sheetIndex][k] = raw
    }

    private fun rebuildSheet(sheetIndex: Int) {
        val baseSheet = parsed.workbook.sheets[sheetIndex]
        val order = rowOrders[sheetIndex]
        val ops = rowOps[sheetIndex]
        val sheetEdits = edits[sheetIndex]
        val sheetStyles = stylePatches[sheetIndex]
        val cacheMap = formulaCaches[sheetIndex]
        cacheMap.clear()

        val sheetComments = commentEdits[sheetIndex]
        if (sheetEdits.isEmpty() && sheetStyles.isEmpty() && sheetComments.isEmpty() && addedImages[sheetIndex].isEmpty() && merges[sheetIndex] === baseSheet.merges &&
            colWidthEdits[sheetIndex].isEmpty() && rowHeightEdits[sheetIndex].isEmpty() && ops.isEmpty() && order.size == baseSheet.rowCount && order.isIdentity()) {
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
        for (k in sheetStyles.keys) {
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
                if (editedRaw != null) {
                    val typed = classifyInput(editedRaw)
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

        // Collect all visible active formulas when values or row structure changed.
        val activeFormulas = HashMap<Long, String>() // keyed by visual cellKey(vr, vc)
        if (sheetEdits.isNotEmpty() || ops.isNotEmpty()) {
            val rowIdToVisual = buildRowIdToVisual(order)
            fun addIfFormula(k: Long, raw: String) {
                if (raw.length <= 1 || raw[0] != '=') return
                val vr = rowIdToVisual[keyRowId(k)] ?: return
                activeFormulas[XlsxSheetPatcher.cellKey(vr, keyCol(k))] = raw
            }
            for ((k, expr) in baseFormulas[sheetIndex]) {
                if (k !in sheetEdits) addIfFormula(k, expr)
            }
            for ((k, raw) in sheetEdits) {
                addIfFormula(k, raw)
            }

            // Clone untouched formula rows so evaluation never mutates parsed.workbook.
            for (vk in activeFormulas.keys) {
                val vr = XlsxSheetPatcher.keyRow(vk)
                val rId = order[vr]
                val orig = rows[vr]
                if (orig != null && rId >= 0 && orig === baseSheet.rows.getOrNull(rId)) {
                    rows[vr] = SheetRow(orig.columns, orig.cells.copyOf())
                }
            }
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

        if (activeFormulas.isNotEmpty()) {
            evaluateSheetFormulas(sheet, sheetIndex, activeFormulas, cacheMap)
        }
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

    private fun evaluateSheetFormulas(
        sheet: Sheet,
        sheetIndex: Int,
        formulaMap: Map<Long, String>,
        cacheOut: HashMap<Long, CachedValue?>,
    ) {
        val parsedAst = HashMap<Long, CfFormula?>(formulaMap.size)
        val evalCache = HashMap<Long, Any?>(formulaMap.size)
        val visiting = HashSet<Long>()
        val today = todaySerial(parsed.date1904)
        val order = rowOrders[sheetIndex]

        fun parseAst(key: Long): CfFormula? = parsedAst.getOrPut(key) {
            try {
                CfFormula.parse(formulaMap[key]!!)
            } catch (_: CfFormula.Unsupported) {
                null
            }
        }

        fun valueOf(r: Int, c: Int): Any? {
            val k = XlsxSheetPatcher.cellKey(r, c)
            if (k in formulaMap) {
                if (k in evalCache) return evalCache[k]
                val f = parseAst(k) ?: return sheet.cell(r, c)?.let { cellToFormulaArg(it) }
                if (!visiting.add(k)) return CfFormula.CfError
                val v = f.eval(CfFormula.Context(0, 0, r, c, today, ::valueOf))
                visiting.remove(k)
                evalCache[k] = v
                return v
            }
            val cell = sheet.cell(r, c) ?: return null
            return cellToFormulaArg(cell)
        }

        for ((vk, _) in formulaMap) {
            val vr = XlsxSheetPatcher.keyRow(vk)
            val vc = XlsxSheetPatcher.keyCol(vk)
            val ast = parseAst(vk)
            if (ast == null) {
                cacheOut[vk] = null
                continue
            }
            val rId = order[vr]
            val styleIdx = baseStyleIdxById(sheetIndex, rId, vc)
            val baseSt = parsed.styles.getOrNull(styleIdx) ?: CellStyle.DEFAULT
            val style = stylePatches[sheetIndex][idKey(rId, vc)]?.applyTo(baseSt) ?: baseSt
            val fmt = parsed.xfFormats.getOrNull(styleIdx)
            val v = valueOf(vr, vc)
            val (cell, cached) = when (v) {
                null -> {
                    val f = NumberFormatter.format(0.0, fmt, parsed.date1904)
                    SheetCell(f.text, CellKind.NUMBER, style, f.color, 0.0) to CachedValue.Num(0.0)
                }
                is Double -> if (v.isNaN() || v.isInfinite()) {
                    SheetCell("#NUM!", CellKind.ERROR, style) to CachedValue.Err("#NUM!")
                } else {
                    val f = NumberFormatter.format(v, fmt, parsed.date1904)
                    SheetCell(f.text, CellKind.NUMBER, style, f.color, v) to CachedValue.Num(v)
                }
                is Boolean -> SheetCell(if (v) "TRUE" else "FALSE", CellKind.BOOLEAN, style) to CachedValue.Bool(v)
                is String -> SheetCell(v, CellKind.TEXT, style) to CachedValue.Str(v)
                CfFormula.CfError -> SheetCell("#VALUE!", CellKind.ERROR, style) to CachedValue.Err("#VALUE!")
                else -> SheetCell(v.toString(), CellKind.TEXT, style) to CachedValue.Str(v.toString())
            }
            cacheOut[vk] = cached
            val rowObj = sheet.rows.getOrNull(vr) ?: continue
            val idx = rowObj.columns.binarySearch(vc)
            if (idx >= 0) rowObj.cells[idx] = cell
        }
    }

    private fun replaceSheet(sheetIndex: Int, sheet: Sheet) {
        val next = document.sheets.toMutableList()
        next[sheetIndex] = sheet
        document = Workbook(OfficeFormat.XLSX, next, document.activeSheet)
    }

    override fun writeTo(target: File) {
        // 1. Collect all unique (baseStyleIdx, CellStylePatch) pairs for visible styled cells and patch styles.xml once.
        val rowMaps = Array(sheetCount) { i ->
            if (edits[i].isEmpty() && stylePatches[i].isEmpty()) null else buildRowIdToVisual(rowOrders[i])
        }
        val styleRequests = LinkedHashSet<Pair<Int, CellStylePatch>>()
        for (i in 0 until sheetCount) {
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

        // 2. Build per-sheet surgical patches in final visual coordinates.
        val patches = HashMap<String, SheetPatch>()
        for (i in 0 until sheetCount) {
            if (edits[i].isEmpty() && stylePatches[i].isEmpty() && rowOps[i].isEmpty() && commentEdits[i].isEmpty() && addedImages[i].isEmpty() &&
                merges[i] === parsed.workbook.sheets[i].merges && colWidthEdits[i].isEmpty() && rowHeightEdits[i].isEmpty()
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
                val classified = classifyInput(raw)
                cellValues[vk] = if (classified is XlsxCellValue.Formula) {
                    XlsxCellValue.Formula(classified.expr, formulaCaches[i][vk])
                } else {
                    classified
                }
            }
            val pictures = addedImages[i].map { SheetPicture(it.source, it.rowAfter(rowOps[i]), it.col, it.widthPt, it.heightPt) }
            val uneditedCaches = HashMap<Long, CachedValue?>()
            for ((vk, cv) in formulaCaches[i]) {
                if (vk !in cellValues) uneditedCaches[vk] = cv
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
            val moved = shiftMerges(parsed.workbook.sheets[i].merges, rowOps[i])
            val heights = HashMap<Int, Float>()
            for ((rId, height) in rowHeightEdits[i]) rMap[rId]?.let { heights[it] = height }
            patches[part] = SheetPatch(
                cellValues, uneditedCaches, resolvedStyles, rowOps[i].toList(), commentChanges, pictures,
                merges = merges[i].takeIf { it.toSet() != moved.toSet() },
                colWidths = colWidthEdits[i].toMap(),
                rowHeights = heights,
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
            if (raw.length > 1 && raw[0] == '=') return XlsxCellValue.Formula(raw, cached = null)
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

        private fun cellToFormulaArg(cell: SheetCell): Any? = when (cell.kind) {
            CellKind.BOOLEAN -> cell.text == "TRUE"
            CellKind.NUMBER -> if (!cell.number.isNaN()) cell.number else NumberFormatter.parseNumber(cell.text)
            CellKind.ERROR -> CfFormula.CfError
            CellKind.EMPTY -> null
            CellKind.TEXT -> cell.text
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

        private fun todaySerial(date1904: Boolean): Double {
            val epoch = Calendar.getInstance(TimeZone.getTimeZone("UTC")).apply {
                clear()
                if (date1904) set(1904, Calendar.JANUARY, 1) else set(1899, Calendar.DECEMBER, 30)
            }.timeInMillis
            val now = Calendar.getInstance()
            val utc = Calendar.getInstance(TimeZone.getTimeZone("UTC")).apply {
                clear()
                set(now.get(Calendar.YEAR), now.get(Calendar.MONTH), now.get(Calendar.DAY_OF_MONTH))
            }
            return ((utc.timeInMillis - epoch) / DAY_MS).toDouble()
        }
    }
}
