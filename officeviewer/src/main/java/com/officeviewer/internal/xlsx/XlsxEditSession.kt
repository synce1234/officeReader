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
import com.officeviewer.internal.formula.CellArea
import com.officeviewer.internal.formula.Formula
import com.officeviewer.internal.formula.FormulaArrays
import com.officeviewer.internal.formula.FormulaCells
import com.officeviewer.internal.formula.FormulaError
import com.officeviewer.internal.formula.FormulaGraph
import com.officeviewer.internal.formula.FormulaParser
import com.officeviewer.internal.formula.FormulaRun
import com.officeviewer.internal.formula.FormulaScope
import com.officeviewer.internal.formula.FormulaTable
import com.officeviewer.internal.formula.FormulaText
import com.officeviewer.internal.formula.Grid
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

    override val supportsColEdit: Boolean = true

    override val supportsStyleEdit: Boolean = true

    override val supportsCommentEdit: Boolean = true

    override val supportsImages: Boolean = true

    override val supportsLayoutEdit: Boolean = true

    override val suggestedMimeType: String =
        OpcPackage(workingFile).use { it.macroMimeType() } ?: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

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

    /** Per-sheet visual column -> stable column ID, by which cells are kept: that of the file, or `< 0` for inserted ones. */
    private val colOrders = Array(totalSheets) { ColOrder() }

    /** For inserted columns, by ID, the column of the file whose width they have. */
    private val widthLike = Array(totalSheets) { HashMap<Int, Int>() }

    /** For inserted rows and columns, by ID, the one whose formatting their cells have; it may be an inserted one too. */
    private val rowLike = Array(totalSheets) { HashMap<Int, Int>() }
    private val colLike = Array(totalSheets) { HashMap<Int, Int>() }

    private fun keyAt(sheet: Int, row: Int, col: Int) = idKey(rowOrders[sheet][row], colOrders[sheet][col])

    /** The column a cell is now in; -1 when that has been deleted. */
    private fun colOf(sheet: Int, k: Long) = colOrders[sheet].indexOf(keyCol(k))

    /** Rows and columns inserted and deleted on each sheet, in order (pushed on redo, popped on undo). */
    private val ops = Array(totalSheets) { ArrayList<SheetOp>() }

    private val nextRowIds = IntArray(totalSheets) { -1 }
    private val nextColIds = IntArray(totalSheets) { -1 }

    /** Pre-converted original formulas keyed by stable `idKey(rowId, colId)`. */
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

    /** Sparse per-sheet cell edits keyed by stable `idKey(rowId, colId)` (`""` means cleared). */
    private val edits = Array(totalSheets) { HashMap<Long, String>() }

    /** Sparse per-sheet formatting overrides keyed by stable `idKey(rowId, colId)`. */
    private val stylePatches = Array(totalSheets) { HashMap<Long, CellStylePatch>() }

    /** Original comments grouped per cell (thread order kept), keyed by stable `idKey(rowId, colId)`. */
    private val baseComments = Array(totalSheets) { i ->
        LinkedHashMap<Long, MutableList<SheetComment>>().apply {
            for (cm in baseSheets[i].comments) getOrPut(idKey(cm.row, cm.col)) { ArrayList(1) }.add(cm)
        }
    }

    /** Sparse per-sheet comment changes keyed by stable `idKey(rowId, colId)` (`text == null` means deleted). */
    private val commentEdits = Array(totalSheets) { HashMap<Long, CommentEdit>() }

    private data class CommentEdit(val text: String?, val author: String)

    /**
     * A picture added at ([row], [col]) of the sheet as it was after its first [opsBefore]
     * operations; the later ones move it.
     */
    private class AddedImage(val source: NewImage, val row: Int, val col: Int, val widthPt: Float, val heightPt: Float, val opsBefore: Int) {
        val data = ImageData(source.bytes, source.extension)

        fun rowAfter(ops: List<SheetOp>): Int = ops.drop(opsBefore).fold(row) { r, op -> op.anchorRow(r) }
        fun colAfter(ops: List<SheetOp>): Int = ops.drop(opsBefore).fold(col) { c, op -> op.anchorCol(c) }
    }

    private val addedImages = Array(totalSheets) { ArrayList<AddedImage>() }

    /** Merged areas of each sheet as it now is. */
    private val merges = Array(totalSheets) { i -> baseSheets[i].merges }

    /** Widths set for columns, by stable ID, in the characters the file counts them in. */
    private val colWidthEdits = Array(totalSheets) { HashMap<Int, Float>() }

    /** Heights set for rows, in points, keyed by stable row ID. */
    private val rowHeightEdits = Array(totalSheets) { HashMap<Int, Float>() }

    private val baseTables: List<SheetTable> by lazy { OpcPackage(workingFile).use { XlsxTables.read(it, parsed.sheetParts) } }

    /** The tables (list objects) of all sheets as they now are, in the order of [baseTables]; null until something changes them. */
    private var changedTables: List<SheetTable>? = null
    private val tables: List<SheetTable> get() = changedTables ?: baseTables

    private var headers: Pair<List<SheetTable>, Map<Pair<Int, Long>, Pair<Int, Int>>>? = null

    /** The table and the column that each header cell names, by the cell's sheet and `idKey(rowId, colId)`. */
    private val headerCells: Map<Pair<Int, Long>, Pair<Int, Int>>
        get() {
            val now = tables
            headers?.let { if (it.first === now) return it.second }
            val cells = HashMap<Pair<Int, Long>, Pair<Int, Int>>()
            now.forEachIndexed { t, table ->
                if (table.headers > 0) for (c in table.columns.indices) cells[table.sheet to keyAt(table.sheet, table.range.firstRow, table.range.firstCol + c)] = t to c
            }
            headers = now to cells
            return cells
        }

    /**
     * Values of the formulas worked out here, keyed by `idKey(rowId, colId)`: Double, String, Boolean or
     * [FormulaError], or [STALE] for one whose value is no longer known. Others keep the file's value.
     */
    private val computed = Array(totalSheets) { HashMap<Long, Any>() }

    private val graph = FormulaGraph()
    private var graphReady = false

    /** Formulas the file has no value for. */
    private val valueless = ArrayList<Pair<Int, Long>>()

    /** Cells, by sheet, row and column, whose content has changed since formulas were last worked out. */
    private val touched = ArrayList<LongArray>()

    /** An array formula of the file: its range there, and whether it was entered for that range and has to keep it. */
    private class BaseArray(val range: CellRange, val fixed: Boolean) {
        val rows get() = range.lastRow - range.firstRow + 1
        val cols get() = range.lastCol - range.firstCol + 1
        val single get() = rows == 1 && cols == 1
    }

    /** The file's array formulas, by `idKey(rowId, colId)` of the cell that holds each. */
    private val baseArrays = Array(totalSheets) { i ->
        HashMap<Long, BaseArray>().apply {
            for ((k, range) in parsed.arrayFormulas[i]) put(idKey(XlsxSheetPatcher.keyRow(k), XlsxSheetPatcher.keyCol(k)), BaseArray(range, k !in parsed.dynamicArrays[i]))
        }
    }

    /** The cells of the file that such a formula fills besides its own, with the key of that one. */
    private val filledInFile = Array(totalSheets) { i ->
        HashMap<Long, Long>().apply {
            for ((holder, a) in baseArrays[i]) {
                if (a.single) continue
                for (r in a.range.firstRow..min(a.range.lastRow, baseRowCounts[i] - 1)) for (c in a.range.firstCol..min(a.range.lastCol, usedCols[i] - 1)) {
                    val k = idKey(r, c)
                    if (k != holder && k !in baseFormulas[i]) put(k, holder)
                }
            }
        }
    }

    /** Array formulas entered for a range that have been cleared, which sets their cells free. */
    private val clearedArrays = HashSet<Pair<Int, Long>>()

    /**
     * The cells that an array formula worked out here fills, from its own at ([row], [col]) on, with their
     * [values] row by row. Those are null when other content is in the way: #SPILL!.
     */
    private class Spill(var row: Int, var col: Int, val rows: Int, val cols: Int, val fixed: Boolean, val values: Array<Any>?) {
        fun contains(r: Int, c: Int) = r in row until row + rows && c in col until col + cols
        fun value(r: Int, c: Int): Any? = if (values == null || !contains(r, c)) null else values[(r - row) * cols + c - col]
        fun area(sheet: Int) = CellArea(sheet, row, col, row + rows - 1, col + cols - 1)
    }

    /** Array formulas worked out here that have more than one value, by `idKey(rowId, colId)`. */
    private val spills = Array(totalSheets) { HashMap<Long, Spill>() }

    /** The cells they fill, as they are shown, by [XlsxSheetPatcher.cellKey]. */
    private val filled = Array(totalSheets) { HashMap<Long, Spill>() }

    /** How far down and right these go. */
    private val filledRows = IntArray(totalSheets)
    private val filledCols = IntArray(totalSheets)

    /** The file's array formulas whose row or column has been deleted. */
    private val lostArrays = Array(totalSheets) { emptySet<Long>() }

    /**
     * Which array formulas could not fill their cells, by sheet and key: those with something in the way, and those
     * that go round in a circle. Of two that want the same cell the one worked out first has it, so that what
     * a workbook shows is not known from its content alone.
     */
    private class Outcome(val blocked: Set<Pair<Int, Long>>, val stuck: Set<Pair<Int, Long>>)

    private var stuckArrays: Set<Pair<Int, Long>> = emptySet()

    /** What to come to when a command is undone or done again. */
    private var expected: Outcome? = null

    private fun outcome() = Outcome(
        HashSet<Pair<Int, Long>>().apply { for (i in 0 until totalSheets) for ((k, s) in spills[i]) if (s.values == null) add(i to k) },
        stuckArrays,
    )

    /** Has [cmd], which has just been done, come to the same arrays each time. */
    private fun keeping(before: Outcome, cmd: EditCommand): EditCommand {
        val after = outcome()
        fun run(end: Outcome, action: () -> Unit) {
            expected = end
            try {
                action()
            } finally {
                expected = null
            }
        }
        return object : EditCommand {
            override fun undo() = run(before) { cmd.undo() }
            override fun redo() = run(after) { cmd.redo() }
        }
    }

    private enum class Fill { /** Not filled by a formula of the file. */ NONE, /** The file's value holds. */ FILE, /** The formula has changed. */ GONE, UNKNOWN }

    private fun fill(sheet: Int, k: Long): Fill {
        val holder = filledInFile[sheet][k] ?: return Fill.NONE
        if (holder in edits[sheet] || holder in spills[sheet] || holder in lostArrays[sheet]) return Fill.GONE
        return when (computed[sheet][holder]) {
            null -> Fill.FILE
            STALE -> Fill.UNKNOWN
            else -> Fill.GONE
        }
    }

    /** The cells filled by one array formula, its own first, as they are shown. */
    private class ArrayCells(val row: Int, val col: Int, val rows: Int, val cols: Int, val fixed: Boolean) {
        val range get() = CellRange(row, col, row + rows - 1, col + cols - 1)
    }

    /** The array of the file held by [holder], if it still is as in the file. */
    private fun fileArray(sheet: Int, holder: Long): ArrayCells? {
        val a = baseArrays[sheet][holder]?.takeIf { !it.single } ?: return null
        if (holder in edits[sheet] || holder in spills[sheet] || holder in lostArrays[sheet]) return null
        if (computed[sheet][holder].let { it != null && it !== STALE }) return null
        return ArrayCells(rowOrders[sheet].indexOf(keyRowId(holder)), colOf(sheet, holder), a.rows, a.cols, a.fixed)
    }

    private fun arrayCells(sheet: Int, row: Int, col: Int): ArrayCells? {
        filled[sheet][XlsxSheetPatcher.cellKey(row, col)]?.let { return ArrayCells(it.row, it.col, it.rows, it.cols, it.fixed) }
        if (row >= rowOrders[sheet].size) return null
        val k = keyAt(sheet, row, col)
        return fileArray(sheet, if (fill(sheet, k).let { it == Fill.FILE || it == Fill.UNKNOWN }) filledInFile[sheet].getValue(k) else k)
    }

    private fun allArrayCells(sheet: Int): List<ArrayCells> =
        spills[sheet].values.filter { it.values != null }.map { ArrayCells(it.row, it.col, it.rows, it.cols, it.fixed) } + baseArrays[sheet].keys.mapNotNull { fileArray(sheet, it) }

    override fun arrayAt(sheetIndex: Int, row: Int, col: Int): CellRange? =
        if (sheetIndex !in 0 until sheetCount || row < 0 || col < 0) null else arrayCells(sheetIndex, row, col)?.range

    override fun hasArrays(sheetIndex: Int, range: CellRange): Boolean = sheetIndex in 0 until sheetCount && allArrayCells(sheetIndex).any { it.range.touches(range) }

    private fun baseStyleIdxById(sheetIndex: Int, rowId: Int, colId: Int): Int {
        val row = inFile(rowLike[sheetIndex], rowId) ?: return 0
        val col = inFile(colLike[sheetIndex], colId) ?: return 0
        return parsed.cellStyles[sheetIndex][XlsxSheetPatcher.cellKey(row, col)] ?: 0
    }

    /** The row or column of the file that one has its formatting from; null when it has none. */
    private fun inFile(like: Map<Int, Int>, id: Int): Int? {
        var at = id
        while (at < 0) at = like[at] ?: return null
        return at
    }

    private fun baseStyleById(sheetIndex: Int, rowId: Int, colId: Int): CellStyle =
        parsed.styles.getOrNull(baseStyleIdxById(sheetIndex, rowId, colId)) ?: CellStyle.DEFAULT

    private fun baseRawById(sheetIndex: Int, rowId: Int, colId: Int): String {
        if (rowId < 0 || colId < 0) return ""
        val k = idKey(rowId, colId)
        if (k in filledInFile[sheetIndex]) return ""
        (movedFormulas[sheetIndex][k] ?: baseFormulas[sheetIndex][k])?.let { return it }
        val cell = baseSheets[sheetIndex].cell(rowId, colId) ?: return ""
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
        val colId = colOrders[sheetIndex][col]
        val base = baseStyleById(sheetIndex, rId, colId)
        val patch = stylePatches[sheetIndex][idKey(rId, colId)]
        return patch?.applyTo(base) ?: base
    }

    override fun rawCell(sheetIndex: Int, row: Int, col: Int): String {
        if (sheetIndex !in 0 until sheetCount || row < 0 || col < 0) return ""
        // As in Excel, a cell filled by an array formula shows that formula.
        arrayCells(sheetIndex, row, col)?.let { if (it.row != row || it.col != col) return rawCell(sheetIndex, it.row, it.col) }
        if (row >= rowOrders[sheetIndex].size) return ""
        val rId = rowOrders[sheetIndex][row]
        val colId = colOrders[sheetIndex][col]
        return edits[sheetIndex][idKey(rId, colId)] ?: baseRawById(sheetIndex, rId, colId)
    }

    override fun setCell(sheetIndex: Int, row: Int, col: Int, raw: String): EditCommand? {
        if (sheetIndex !in 0 until sheetCount || row < 0 || col < 0) return null
        var clean = if ('\r' in raw) raw.replace("\r\n", "\n").replace('\r', '\n') else raw
        val old = rawCell(sheetIndex, row, col)
        if (old == clean) return null
        val order = rowOrders[sheetIndex]
        val header = if (row < order.size) headerCells[sheetIndex to keyAt(sheetIndex, row, col)] else null
        clean = if (header != null) headerName(header, clean) else withTableNames(clean, sheetIndex, row, col)
        if (old == clean) return null
        val array = arrayCells(sheetIndex, row, col)
        if (array != null && (array.row != row || array.col != col)) return null
        val clears = array?.fixed == true && clean.isEmpty()
        if (array?.fixed == true && !clears && classifyInput(clean) !is XlsxCellValue.Formula) return null
        val renamed = header?.let { (t, c) -> rename(t, c, clean) }

        val prevRows = order.size
        val addedRowIds = if (row >= prevRows) IntArray(row - prevRows + 1) { nextRowIds[sheetIndex]-- } else EMPTY_INTS
        val targetRowId = if (row < prevRows) order[row] else addedRowIds.last()
        val colId = colOrders[sheetIndex][col]

        val start = outcome()
        val cmd = object : EditCommand {
            override fun undo() {
                if (clears) clearedArrays.remove(sheetIndex to idKey(targetRowId, colId))
                putRawById(sheetIndex, targetRowId, colId, old)
                renamed?.undo()
                if (addedRowIds.isNotEmpty()) order.truncate(prevRows)
                refresh(sheetIndex)
            }

            override fun redo() {
                for (id in addedRowIds) order.add(id)
                renamed?.redo()
                if (clears) clearedArrays.add(sheetIndex to idKey(targetRowId, colId))
                putRawById(sheetIndex, targetRowId, colId, clean)
                refresh(sheetIndex)
            }
        }
        cmd.redo()
        return keeping(start, cmd)
    }

    override fun updateCellStyle(sheetIndex: Int, row: Int, col: Int, patch: CellStylePatch): EditCommand? {
        if (sheetIndex !in 0 until sheetCount || row < 0 || col < 0 || patch.isEmpty) return null
        val order = rowOrders[sheetIndex]
        val prevRows = order.size
        val addedRowIds = if (row >= prevRows) IntArray(row - prevRows + 1) { nextRowIds[sheetIndex]-- } else EMPTY_INTS
        val targetRowId = if (row < prevRows) order[row] else addedRowIds.last()
        val colId = colOrders[sheetIndex][col]
        val k = idKey(targetRowId, colId)
        val base = baseStyleById(sheetIndex, targetRowId, colId)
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
        val k = keyAt(sheetIndex, row, col)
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
        val k = idKey(targetRowId, colOrders[sheetIndex][col])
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
        val added = AddedImage(image, row, col, w, h, ops[sheetIndex].size)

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
        if (tables.any { it.sheet == sheetIndex && it.range.touches(all) } || hasArrays(sheetIndex, all)) return null
        val after = before.filterNot { it.touches(all) } + all

        val order = rowOrders[sheetIndex]
        val prevRows = order.size
        val addedRowIds = if (all.lastRow >= prevRows) IntArray(all.lastRow - prevRows + 1) { nextRowIds[sheetIndex]-- } else EMPTY_INTS
        // As in Excel, the first value, read row by row, is kept, in the first cell; the others go.
        class Change(val rowId: Int, val colId: Int, val old: String, val new: String)
        val changes = ArrayList<Change>()
        val lastCol = min(all.lastCol, max(document.sheets[sheetIndex].colCount, baseSheets[sheetIndex].colCount) - 1)
        for (r in all.firstRow..min(all.lastRow, prevRows - 1)) {
            for (c in all.firstCol..lastCol) {
                if (r == all.firstRow && c == all.firstCol) continue
                val raw = rawCell(sheetIndex, r, c)
                if (raw.isNotEmpty()) changes.add(Change(order[r], colOrders[sheetIndex][c], raw, ""))
            }
        }
        if (changes.isNotEmpty() && rawCell(sheetIndex, all.firstRow, all.firstCol).isEmpty()) {
            changes.add(Change(order[all.firstRow], colOrders[sheetIndex][all.firstCol], "", changes.first().old))
        }
        val start = outcome()
        val cmd = object : EditCommand {
            override fun undo() {
                merges[sheetIndex] = before
                touchSpills(sheetIndex)
                for (ch in changes) putRawById(sheetIndex, ch.rowId, ch.colId, ch.old)
                if (addedRowIds.isNotEmpty()) order.truncate(prevRows)
                refresh(sheetIndex)
            }

            override fun redo() {
                for (id in addedRowIds) order.add(id)
                merges[sheetIndex] = after
                touchSpills(sheetIndex)
                for (ch in changes) putRawById(sheetIndex, ch.rowId, ch.colId, ch.new)
                refresh(sheetIndex)
            }
        }
        cmd.redo()
        return keeping(start, cmd)
    }

    override fun unmergeCells(sheetIndex: Int, range: CellRange): EditCommand? {
        if (sheetIndex !in 0 until sheetCount) return null
        val before = merges[sheetIndex]
        val after = before.filterNot { it.touches(range) }
        if (after.size == before.size) return null
        val start = outcome()
        val cmd = object : EditCommand {
            override fun undo() = put(before)
            override fun redo() = put(after)
            private fun put(list: List<CellRange>) {
                merges[sheetIndex] = list
                touchSpills(sheetIndex)
                refresh(sheetIndex)
            }
        }
        cmd.redo()
        return keeping(start, cmd)
    }

    /** Merged cells are in the way of formulas that spill. */
    private fun touchSpills(sheet: Int) {
        for (s in spills[sheet].values) if (!s.fixed) touched.add(longArrayOf(sheet.toLong(), s.row.toLong(), s.col.toLong()))
    }

    private fun CellRange.touches(o: CellRange) =
        firstRow <= o.lastRow && lastRow >= o.firstRow && firstCol <= o.lastCol && lastCol >= o.firstCol

    override fun setColumnWidth(sheetIndex: Int, col: Int, widthPt: Float): EditCommand? {
        if (sheetIndex !in 0 until sheetCount || col !in 0 until SheetBuilder.MAX_COLS || widthPt.isNaN()) return null
        // Whole pixels, of which a character takes seven, as Excel sizes columns.
        val chars = (widthPt / 0.75f).roundToInt().coerceIn(MIN_COL_PX, MAX_COL_PX) / 7f
        val now = document.sheets[sheetIndex].columnWidthsPt
        if (SheetBuilder.charsToPt(chars) == (now.getOrNull(col) ?: DEFAULT_COL_PT)) return null
        return resize(sheetIndex, colWidthEdits[sheetIndex], colOrders[sheetIndex][col], chars, EMPTY_INTS)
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
        return insert(sheetIndex, SheetOp(min(at, rowOrders[sheetIndex].size), +1))
    }

    override fun insertCol(sheetIndex: Int, at: Int): EditCommand? {
        if (sheetIndex !in 0 until sheetCount || at !in 0 until SheetBuilder.MAX_COLS || isFull(sheetIndex)) return null
        return insert(sheetIndex, SheetOp(at, +1, isRow = false))
    }

    /** Whether the last column a sheet can have is in use, so that none can be inserted. */
    private fun isFull(sheet: Int) = document.sheets[sheet].colCount >= SheetBuilder.MAX_COLS

    private fun insert(sheet: Int, plain: SheetOp): EditCommand? {
        val at = plain.at
        // As in Excel, the format is that of the row above or the column on the left, but not a table's header for its first row.
        val underHeader = plain.isRow && tables.any { it.sheet == sheet && it.headers > 0 && it.firstData == at && it.lastData >= at }
        val op = plain.copy(like = (if (underHeader) at else at - 1).takeIf { it >= 0 && (!plain.isRow || it < rowOrders[sheet].size) })
        if (allArrayCells(sheet).any { it.fixed && if (op.isRow) at > it.row && at < it.row + it.rows else at > it.col && at < it.col + it.cols }) return null
        val newId = if (op.isRow) nextRowIds[sheet]-- else nextColIds[sheet]--
        val mergesBefore = merges[sheet]
        val mergesAfter = mergesBefore.mapNotNull { op.merge(it) }
        val shifted = shifts(sheet, op) ?: return null
        val likeId = op.like?.let { if (op.isRow) rowOrders[sheet][it] else colOrders[sheet][it] }
        val formats = HashMap<Long, CellStylePatch>()
        if (likeId != null) {
            (if (op.isRow) rowLike else colLike)[sheet][newId] = likeId
            for ((k, patch) in stylePatches[sheet]) {
                if (op.isRow && keyRowId(k) == likeId) formats[idKey(newId, keyCol(k))] = patch
                if (!op.isRow && keyCol(k) == likeId) formats[idKey(keyRowId(k), newId)] = patch
            }
        }
        val filled = HashMap<Long, String>()
        var width: Float? = null
        if (op.isRow) {
            // As in Excel, a new row of a table gets the formulas its columns have.
            for (t in shifted.newTables) {
                if (t.sheet != sheet || at <= t.range.firstRow || at !in t.firstData..t.lastData) continue
                t.columns.forEachIndexed { c, column ->
                    val f = column.formula ?: return@forEachIndexed
                    // For which row other references are written is not known.
                    if (FormulaShifter.offsetRelative(f, 1, 1) == f) {
                        val full = FormulaText.mapTables(FormulaText.shown(f)) { name, inner -> if (name == null) "${t.name}[$inner]" else null }
                        filled[idKey(newId, colOrders[sheet][t.range.firstCol + c])] = "=$full"
                    }
                }
            }
        } else {
            for (t in shifted.newTables) {
                val c = at - t.range.firstCol
                if (t.sheet == sheet && t.headers > 0 && t.columns.getOrNull(c)?.source == -1 && tables.none { it.part == t.part && it.columns.size == t.columns.size }) {
                    filled[idKey(rowOrders[sheet][t.range.firstRow], newId)] = t.columns[c].name
                }
            }
            // A new column is as wide as the one on its left, unless that is hidden.
            if (at > 0) {
                val left = colOrders[sheet][at - 1]
                width = colWidthEdits[sheet][left]
                val like = if (left < 0) widthLike[sheet][left] else left
                if (like != null && baseSheets[sheet].columnWidthsPt.getOrNull(like).let { it != null && it > 0f }) widthLike[sheet][newId] = like
            }
        }
        val start = outcome()
        val cmd = object : EditCommand {
            override fun undo() {
                edits[sheet].keys.removeAll(filled.keys)
                stylePatches[sheet].keys.removeAll(formats.keys)
                if (op.isRow) rowOrders[sheet].removeAt(at) else {
                    colOrders[sheet].removeAt(at)
                    colWidthEdits[sheet].remove(newId)
                    usedCols[sheet]--
                }
                ops[sheet].removeAt(ops[sheet].lastIndex)
                merges[sheet] = mergesBefore
                shifted.undo()
                refresh(sheet, shifted)
            }

            override fun redo() {
                if (op.isRow) rowOrders[sheet].insert(at, newId) else {
                    colOrders[sheet].insert(at, newId)
                    width?.let { colWidthEdits[sheet][newId] = it }
                    usedCols[sheet]++
                }
                edits[sheet].putAll(filled)
                stylePatches[sheet].putAll(formats)
                ops[sheet].add(op)
                merges[sheet] = mergesAfter
                shifted.redo()
                refresh(sheet, shifted)
            }
        }
        cmd.redo()
        return keeping(start, cmd)
    }

    override fun deleteRow(sheetIndex: Int, at: Int): EditCommand? =
        if (sheetIndex !in 0 until sheetCount || at !in 0 until rowOrders[sheetIndex].size) null else delete(sheetIndex, SheetOp(at, -1))

    override fun deleteCol(sheetIndex: Int, at: Int): EditCommand? =
        if (sheetIndex !in 0 until sheetCount || at !in 0 until document.sheets[sheetIndex].colCount) null else delete(sheetIndex, SheetOp(at, -1, isRow = false))

    private fun delete(sheet: Int, op: SheetOp): EditCommand? {
        val at = op.at
        if (allArrayCells(sheet).any { it.fixed && if (op.isRow) it.rows > 1 && at in it.row until it.row + it.rows else it.cols > 1 && at in it.col until it.col + it.cols }) return null
        val removedId = if (op.isRow) rowOrders[sheet][at] else colOrders[sheet][at]
        val mergesBefore = merges[sheet]
        val mergesAfter = mergesBefore.mapNotNull { op.merge(it) }
        val shifted = shifts(sheet, op) ?: return null
        val start = outcome()
        val cmd = object : EditCommand {
            override fun undo() {
                if (op.isRow) rowOrders[sheet].insert(at, removedId) else colOrders[sheet].insert(at, removedId)
                ops[sheet].removeAt(ops[sheet].lastIndex)
                merges[sheet] = mergesBefore
                shifted.undo()
                refresh(sheet, shifted)
            }

            override fun redo() {
                if (op.isRow) rowOrders[sheet].removeAt(at) else colOrders[sheet].removeAt(at)
                ops[sheet].add(op)
                merges[sheet] = mergesAfter
                shifted.redo()
                refresh(sheet, shifted)
            }
        }
        cmd.redo()
        return keeping(start, cmd)
    }

    /** What inserting or deleting a row or column does to formulas, names and tables; null when a table cannot do without it. */
    private fun shifts(sheet: Int, op: SheetOp): Shifts? {
        val next = tables.map { (if (it.sheet == sheet) it.after(op) else it) ?: return null }
        // Tables that lose a column, and which.
        val lost = if (op.isRow || op.delta > 0) emptyMap() else tables.withIndex().filter { (_, t) -> t.sheet == sheet && op.at in t.range.firstCol..t.range.lastCol }.associate { (i, t) -> i to op.at - t.range.firstCol }
        fun shift(on: Int, text: String, table: Int, file: Boolean): String {
            val moved = FormulaShifter.shift(text, op.isRow, op.at, op.delta, target = baseSheets[sheet].name, own = on == sheet)
            return if (lost.isEmpty()) moved else FormulaText.mapTables(moved) { name, inner -> withoutColumn(lost, name, inner, table, file) }
        }
        return Shifts(sheet, op, next, inFormula = { on, x -> shift(on, x, -1, file = false) }, inName = { shift(-1, it, -1, file = true) }, inTable = { t, x -> shift(tables[t].sheet, x, t, file = true) })
    }

    /**
     * What a reference to a table becomes without the column that [lost] has for it; null when it stays. One to several
     * columns is to those that are left. [here] is the table a formula is kept with, or -1.
     */
    private fun withoutColumn(lost: Map<Int, Int>, name: String?, inner: String, here: Int, file: Boolean): String? {
        val t = if (name == null) here else tables.indexOfFirst { it.name.equals(name, ignoreCase = true) }
        val gone = lost[t] ?: return null
        val part = TablePart.parse(inner) ?: return null
        val table = tableOf(t)
        val first = part.first?.let { table.column(it) } ?: return null
        val last = part.last?.let { table.column(it) } ?: first
        if (first != gone && last != gone) return null
        if (first == last) return "#REF!"
        val step = if (first < last) 1 else -1
        val columns = tables[t].columns
        fun kept(c: String) = when (table.column(c)) {
            gone -> columns[if (gone == first) gone + step else gone - step].name
            else -> c
        }
        return "${name.orEmpty()}[${part.withColumns(::kept).write(file)}]"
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
        if (old == name) return Shifts(-1, null, next, { _, x -> x }, { it }, { _, x -> x })
        return Shifts(-1, null, next, inFormula = { _, x -> renamed(-1, x, file = false) }, inName = { renamed(-1, it, file = true) }, inTable = { on, x -> renamed(on, x, file = true) })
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
        if (value !is XlsxCellValue.Formula) return value
        if (FormulaText.variables(raw)?.let { FormulaText.fold(it) } == null) return XlsxCellValue.Text(raw)
        if ('[' !in raw) return value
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
     * A change to the tables and to the text of formulas, on all sheets, and of the defined names. [inFormula] gives the
     * new text of a cell's formula, by its sheet, [inName] that of a name, and [inTable] that of one kept with a table.
     */
    private inner class Shifts(
        val sheet: Int, val op: SheetOp?, val newTables: List<SheetTable>,
        inFormula: (Int, String) -> String, inName: (String) -> String, inTable: (Int, String) -> String,
    ) {
        private inner class Moved(val sheet: Int, val key: Long, val edited: Boolean, val old: String, val new: String)

        private val formulas = ArrayList<Moved>()
        private val oldNames = nameTexts
        private val newNames = if (nameTexts.isEmpty()) nameTexts else nameTexts.map { inName("=$it").substring(1) }
        private val oldTables = changedTables
        private val nextTables: List<SheetTable>
        val movesNames: Boolean

        init {
            val goneRow = if (op != null && op.isRow && op.delta < 0) rowOrders[sheet][op.at] else null
            val goneCol = if (op != null && !op.isRow && op.delta < 0) op.at else null
            for (i in 0 until totalSheets) {
                if (baseFormulas[i].isEmpty() && edits[i].isEmpty()) continue
                val visibleRows = rowOrders[i].toSet()
                fun visit(k: Long, raw: String, edited: Boolean) {
                    if (raw.length <= 1 || raw[0] != '=') return
                    val rId = keyRowId(k)
                    val col = colOf(i, k)
                    if (rId == goneRow && i == sheet || rId !in visibleRows || col < 0 || i == sheet && col == goneCol) return
                    val next = inFormula(i, raw)
                    if (next != raw) formulas.add(Moved(i, k, edited, raw, next))
                }
                for ((k, raw) in baseFormulas[i]) visit(k, movedFormulas[i][k] ?: raw, edited = false)
                for ((k, raw) in edits[i]) visit(k, raw, edited = true)
            }
            nextTables = newTables.mapIndexed { t, table ->
                fun text(f: String?) = f?.let { inTable(t, "=$it").substring(1) }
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

    private fun putRawById(sheetIndex: Int, rowId: Int, colId: Int, raw: String) {
        val k = idKey(rowId, colId)
        if (raw == baseRawById(sheetIndex, rowId, colId) && (sheetIndex to k) !in clearedArrays) edits[sheetIndex].remove(k) else edits[sheetIndex][k] = raw
        computed[sheetIndex].remove(k)
        val col = colOrders[sheetIndex].indexOf(colId)
        usedCols[sheetIndex] = max(usedCols[sheetIndex], col + 1)
        val row = rowOrders[sheetIndex].indexOf(rowId)
        if (row >= 0 && col >= 0) touched.add(longArrayOf(sheetIndex.toLong(), row.toLong(), col.toLong()))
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
            filled[sheet][XlsxSheetPatcher.cellKey(row, col)]?.let { s -> return s.value(row, col).let { if (it === STALE) throw NoValue() else it } }
            val order = rowOrders[sheet]
            if (row >= order.size) return null
            val rId = order[row]
            val colId = colOrders[sheet][col]
            val k = idKey(rId, colId)
            computed[sheet][k]?.let { if (it === STALE) throw NoValue() else return it }
            edits[sheet][k]?.let { raw ->
                return when (val v = input(sheet, k, raw)) {
                    XlsxCellValue.Clear -> null
                    is XlsxCellValue.Text -> v.text
                    is XlsxCellValue.Number -> v.value
                    is XlsxCellValue.Bool -> v.value
                    is XlsxCellValue.Formula, is XlsxCellValue.Filled -> throw NoValue()
                }
            }
            if (rId < 0 || colId < 0) return null
            when (fill(sheet, k)) {
                Fill.GONE -> return null
                Fill.UNKNOWN -> throw NoValue()
                else -> Unit
            }
            val cell = baseSheets[sheet].cell(rId, colId) ?: return null
            return when (cell.kind) {
                CellKind.BOOLEAN -> cell.text == "TRUE"
                CellKind.NUMBER -> if (!cell.number.isNaN()) cell.number else NumberFormatter.parseNumber(cell.text)
                CellKind.ERROR -> FormulaError.of(cell.text)
                CellKind.EMPTY -> null
                CellKind.TEXT -> cell.text
            }
        }

        override fun rowCount(sheet: Int) = max(rowOrders[sheet].size, filledRows[sheet])
        override fun colCount(sheet: Int) = max(usedCols[sheet], filledCols[sheet])
        override fun isHidden(sheet: Int, row: Int): Boolean {
            if (row >= rowOrders[sheet].size) return false
            val rId = rowOrders[sheet][row]
            return rId in 0 until baseSheets[sheet].rowCount && baseSheets[sheet].rowHeightsPt[rId] == 0f && rId !in rowHeightEdits[sheet]
        }

        override fun formula(sheet: Int, row: Int, col: Int) = graph.get(sheet, row, col)?.formula

        override fun formulaText(sheet: Int, row: Int, col: Int): String? {
            // Of cells that an array formula fills only the first has it, and one entered for a range is shown in braces.
            arrayCells(sheet, row, col)?.let { if (it.fixed || it.row != row || it.col != col) throw NoValue() }
            if (graph.get(sheet, row, col) == null) return null
            val k = keyAt(sheet, row, col)
            return edits[sheet][k] ?: movedFormulas[sheet][k] ?: baseFormulas[sheet][k]
        }

        override fun spilled(sheet: Int, row: Int, col: Int): CellArea? {
            if (graph.get(sheet, row, col)?.array?.dynamic != true) return null
            val cells = arrayCells(sheet, row, col) ?: return CellArea(sheet, row, col, row, col)
            return CellArea(sheet, row, col, row + cells.rows - 1, col + cells.cols - 1)
        }
    }

    private val scope = object : FormulaScope {
        private val sheets = HashMap<String, Int>().apply { baseSheets.forEachIndexed { i, s -> putIfAbsentCompat(s.name.lowercase(), i) } }
        private val names = HashMap<Pair<String, Int>, Int>().apply { parsed.names.forEachIndexed { i, n -> putIfAbsentCompat(n.name.lowercase() to n.sheet, i) } }

        override val tabs get() = parsed.tabs
        private val places = baseSheets.map { s -> parsed.tabs.indexOfFirst { it.equals(s.name, ignoreCase = true) } }
        override fun tab(sheet: Int) = places[sheet]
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

    /** Tells the graph which formula, if any, is in the cell of a row and column now at [row] and [col]. */
    private fun track(sheet: Int, row: Int, col: Int, k: Long) {
        val edited = edits[sheet][k]
        val text = if (edited == null) movedFormulas[sheet][k] ?: baseFormulas[sheet][k] else edited.takeIf { input(sheet, k, it) is XlsxCellValue.Formula }
        val formula = text?.let { FormulaParser.parse(it, scope, sheet, row, col, typed = edited != null) }
        graph.set(sheet, row, col, formula, formula?.let { arraySize(sheet, k, row, col, it) })
    }

    /** The cells that the formula now in a cell fills, if it is an array formula. */
    private fun arraySize(sheet: Int, k: Long, row: Int, col: Int, formula: Formula): FormulaGraph.ArraySize? {
        val base = baseArrays[sheet][k]?.takeIf { (sheet to k) !in clearedArrays }
        val edited = k in edits[sheet]
        if (base != null && (!edited || (base.fixed && !base.single))) return if (base.fixed) FormulaGraph.ArraySize(base.rows, base.cols) else FormulaGraph.ArraySize.DYNAMIC
        if (!edited || !formula.needsArray) return null
        // One that took the values of its own row, as those of older files do, still does when it is changed.
        val before = if (formula.givesArray || k in baseArrays[sheet]) null else baseFormulas[sheet][k]
        if (before != null && FormulaParser.parse(before, scope, sheet, row, col, typed = false).needsArray) return null
        return FormulaGraph.ArraySize.DYNAMIC
    }

    private fun buildGraph() {
        graph.clear()
        valueless.clear()
        for (i in 0 until totalSheets) {
            val keys = baseFormulas[i].keys + edits[i].keys
            if (keys.isEmpty()) continue
            val rows = buildRowIdToVisual(rowOrders[i])
            for (k in keys) {
                val col = colOf(i, k)
                if (col < 0) continue
                track(i, rows[keyRowId(k)] ?: continue, col, k)
                if (k !in baseFormulas[i]) continue
                val kind = baseSheets[i].cell(keyRowId(k), keyCol(k))?.kind ?: CellKind.EMPTY
                // Files have #VALUE! for #SPILL!, which goes when what is in the way does.
                if (kind == CellKind.EMPTY || (kind == CellKind.ERROR && baseArrays[i][k]?.fixed == false)) valueless.add(i to k)
            }
        }
        graphReady = true
    }

    // ---------------------------------------------------------------------- arrays

    private fun measure(sheet: Int) {
        filledRows[sheet] = spills[sheet].values.maxOfOrNull { if (it.values == null) 0 else it.row + it.rows } ?: 0
        filledCols[sheet] = spills[sheet].values.maxOfOrNull { if (it.values == null) 0 else it.col + it.cols } ?: 0
    }

    private fun putSpill(sheet: Int, k: Long, spill: Spill?) {
        val old = if (spill == null) spills[sheet].remove(k) else spills[sheet].put(k, spill)
        for ((s, put) in listOf(old to false, spill to true)) {
            if (s?.values == null) continue
            for (r in s.row until s.row + s.rows) for (c in s.col until s.col + s.cols) XlsxSheetPatcher.cellKey(r, c).let {
                // After rows have moved, two may want the same cell until they are worked out again.
                if (put) filled[sheet][it] = s else if (filled[sheet][it] === s) filled[sheet].remove(it)
            }
        }
        if (old != null || spill != null) measure(sheet)
    }

    /** Finds the places of the arrays again after rows or columns of a sheet have moved. */
    private fun placeSpills(sheet: Int) {
        val rows = buildRowIdToVisual(rowOrders[sheet])
        lostArrays[sheet] = baseArrays[sheet].keys.filterTo(HashSet()) { keyRowId(it) !in rows || colOf(sheet, it) < 0 }
        filled[sheet].clear()
        val all = spills[sheet].toMap()
        spills[sheet].clear()
        for ((k, s) in all) {
            s.row = rows[keyRowId(k)] ?: continue
            s.col = colOf(sheet, k)
            if (s.col < 0) continue
            putSpill(sheet, k, s)
        }
        measure(sheet)
    }

    /** Whether a cell has content of its own, or that of another array than the one of [holder]. */
    private fun isTaken(sheet: Int, row: Int, col: Int, holder: Long): Boolean {
        // Even in its own cells there may be something, after rows or columns have moved.
        if (filled[sheet][XlsxSheetPatcher.cellKey(row, col)].let { it != null && it !== spills[sheet][holder] }) return true
        if (row >= rowOrders[sheet].size) return false
        val k = keyAt(sheet, row, col)
        edits[sheet][k]?.let { return it.isNotEmpty() }
        if (keyRowId(k) < 0 || keyCol(k) < 0) return false
        if (k in baseFormulas[sheet]) return true
        return when (fill(sheet, k)) {
            Fill.NONE -> (baseSheets[sheet].cell(keyRowId(k), keyCol(k))?.kind ?: CellKind.EMPTY) != CellKind.EMPTY
            Fill.GONE -> false
            else -> filledInFile[sheet][k] != holder
        }
    }

    /** The values of an array formula, and the cells they fill. */
    private fun spillOf(e: FormulaGraph.Entry, k: Long, run: FormulaRun): Spill {
        val size = e.array!!
        var x: Any = e.formula.evalArray(run, e.sheet, e.row, e.col)
        fun make(rows: Int, cols: Int, blocked: Boolean = false): Spill {
            if (!blocked && rows.toLong() * cols > FormulaArrays.MAX_CELLS) throw NoValue()
            val g = x as? Grid
            val values = if (blocked) null else Array(rows * cols) { i ->
                // In a range given for it, a single row or column is repeated, and what is over has no value.
                val r = if (g?.rows == 1) 0 else i / cols
                val c = if (g?.cols == 1) 0 else i % cols
                if (g == null) x else if (r >= g.rows || c >= g.cols) FormulaError.NA else Formula.result(g.get(r, c))
            }
            return Spill(e.row, e.col, rows, cols, !size.dynamic, values)
        }
        fun readsItself(rows: Int, cols: Int) = CellArea(e.sheet, e.row, e.col, e.row + rows - 1, e.col + cols - 1).let { all -> e.formula.areas.any { it.touches(all) } }
        if (!size.dynamic) {
            if (readsItself(size.rows, size.cols)) x = FormulaError.REF
            return make(size.rows, size.cols)
        }
        val g = x as? Grid ?: return make(1, 1)
        if (e.row + g.rows > SheetBuilder.MAX_ROWS || e.col + g.cols > SheetBuilder.MAX_COLS) return make(1, 1, blocked = true)
        if (readsItself(g.rows, g.cols)) {
            x = FormulaError.REF
            return make(1, 1)
        }
        val whole = make(g.rows, g.cols)
        val range = CellRange(e.row, e.col, e.row + g.rows - 1, e.col + g.cols - 1)
        val blocked = expected?.blocked?.contains(e.sheet to k) == true || merges[e.sheet].any { it.touches(range) } || tables.any { it.sheet == e.sheet && it.range.touches(range) } ||
            (range.firstRow..range.lastRow).any { r -> (range.firstCol..range.lastCol).any { c -> (r != e.row || c != e.col) && isTaken(e.sheet, r, c, k) } }
        return if (blocked) make(g.rows, g.cols, blocked = true) else whole
    }

    /** Works out an array formula. The cells whose values change with it, but for its own, are added to [out]. */
    private fun workOutArray(e: FormulaGraph.Entry, run: FormulaRun, stuck: Boolean, out: MutableList<CellArea>) {
        val k = keyAt(e.sheet, e.row, e.col)
        val old = spills[e.sheet][k]
        val base = baseArrays[e.sheet][k]?.takeIf { !it.single && old == null }
        val before = computed[e.sheet][k]
        val new = try {
            if (stuck) null else spillOf(e, k, run)
        } catch (_: NoValue) {
            val size = e.array!!
            // That it is not known has to be told to the cells too, unless they still are as in the file.
            if (k in edits[e.sheet] && size.rows * size.cols > 1) Spill(e.row, e.col, size.rows, size.cols, true, Array(size.rows * size.cols) { STALE })
            else Spill(e.row, e.col, 1, 1, e.array.dynamic.not(), arrayOf(STALE))
        } catch (_: StackOverflowError) {
            Spill(e.row, e.col, 1, 1, false, arrayOf(STALE))
        }
        val value = if (new == null) FormulaError.REF else if (new.values == null) FormulaError.SPILL else new.values[0]
        // From the file's values nothing is known to be the same.
        var from: CellArea? = if (base != null && (before == null || (before === STALE) != (value === STALE))) CellArea(e.sheet, e.row, e.col, e.row + base.rows - 1, e.col + base.cols - 1) else null
        fun add(r: Int, c: Int) {
            from = from?.let { CellArea(e.sheet, min(it.r0, r), min(it.c0, c), max(it.r1, r), max(it.c1, c)) } ?: CellArea(e.sheet, r, c, r, c)
        }
        for ((one, other) in listOf(old to new, new to old)) {
            if (one?.values == null) continue
            for (r in one.row until one.row + one.rows) for (c in one.col until one.col + one.cols) {
                if ((r != e.row || c != e.col) && one.value(r, c) != other?.value(r, c)) add(r, c)
            }
        }
        from?.let { out.add(it) }
        putSpill(e.sheet, k, new?.takeIf { it.rows * it.cols > 1 || it.values == null })
        computed[e.sheet][k] = value
    }

    /** Works out the formulas that depend on the cells touched and on the row or column moved, and adds their sheets to [changed]. */
    private fun recalculate(shifts: Shifts?, changed: MutableSet<Int>) {
        if (edits.all { it.isEmpty() } && ops.all { it.isEmpty() }) {
            // All is as in the file again, and so are the values.
            for (i in 0 until totalSheets) {
                if (computed[i].isNotEmpty()) changed.add(i)
                computed[i].clear()
                spills[i].clear()
                filled[i].clear()
                lostArrays[i] = emptySet()
                measure(i)
            }
            stuckArrays = emptySet()
            graphReady = false
            return
        }
        if (shifts != null && shifts.sheet >= 0) placeSpills(shifts.sheet)
        if (!graphReady || shifts != null) buildGraph() else {
            for ((sheet, row, col) in touched) track(sheet.toInt(), row.toInt(), col.toInt(), keyAt(sheet.toInt(), row.toInt(), col.toInt()))
        }
        var seeds = ArrayList(touched)
        var areas = ArrayList<CellArea>()
        for ((s, row, col) in touched) {
            val sheet = s.toInt()
            val k = keyAt(sheet, row.toInt(), col.toInt())
            if (graph.get(sheet, row.toInt(), col.toInt())?.array == null) {
                // An array formula that was here leaves its cells.
                spills[sheet][k]?.takeIf { it.values != null }?.let { areas.add(it.area(sheet)) }
                putSpill(sheet, k, null)
                baseArrays[sheet][k]?.let { areas.add(CellArea(sheet, row.toInt(), col.toInt(), row.toInt() + it.rows - 1, col.toInt() + it.cols - 1)) }
            }
            for (x in spills[sheet].values) if (!x.fixed && x.contains(row.toInt(), col.toInt())) seeds.add(longArrayOf(s, x.row.toLong(), x.col.toLong()))
        }
        // Those that did not come to anything may now, or have to again.
        val end = expected
        val again = HashSet(stuckArrays)
        if (end != null) for (i in 0 until totalSheets) for ((k, x) in spills[i].toMap()) {
            if (x.values == null) again.add(i to k) else if ((i to k) in end.blocked || (i to k) in end.stuck) {
                areas.add(x.area(i))
                putSpill(i, k, null)
                again.add(i to k)
            }
        }
        for ((i, k) in again) {
            val row = rowOrders[i].indexOf(keyRowId(k))
            val col = colOf(i, k)
            if (row >= 0 && col >= 0) seeds.add(longArrayOf(i.toLong(), row.toLong(), col.toLong()))
        }
        for ((i, k) in valueless) {
            if (k in computed[i] || k in edits[i]) continue
            val row = rowOrders[i].indexOf(keyRowId(k))
            val col = colOf(i, k)
            if (row >= 0 && col >= 0) seeds.add(longArrayOf(i.toLong(), row.toLong(), col.toLong()))
        }
        if (shifts != null) {
            for (e in graph.all) {
                val f = e.formula
                val op = shifts.op
                val moves = op != null && e.sheet == shifts.sheet && ((if (op.isRow) e.row else e.col) == op.at || f.usesPlace || e.array != null)
                if (moves || (f.usesNames && shifts.movesNames) || (op != null && f.areas.any { it.sheet == shifts.sheet && (if (op.isRow) it.r1 else it.c1) >= op.at }) ||
                    (e.sheet to keyAt(e.sheet, e.row, e.col)) in shifts.keys
                ) seeds.add(longArrayOf(e.sheet.toLong(), e.row.toLong(), e.col.toLong()))
            }
        }
        fun put(e: FormulaGraph.Entry, value: Any) {
            computed[e.sheet][keyAt(e.sheet, e.row, e.col)] = value
            changed.add(e.sheet)
        }
        val now = nowSerial(parsed.date1904)
        // Which cells an array fills is known only once it is worked out; what reads those comes after, in another round.
        val stuck = HashSet(end?.stuck.orEmpty())
        var round = 0
        while (true) {
            // Cells that others have left may be free for those that were blocked.
            for (i in 0 until totalSheets) for (x in spills[i].values) {
                if (x.values == null && x.area(i).let { all -> areas.any { it.touches(all) } }) seeds.add(longArrayOf(i.toLong(), x.row.toLong(), x.col.toLong()))
            }
            val out = ArrayList<CellArea>()
            val movers = HashSet<Pair<Int, Long>>()
            val run = FormulaRun(cells, now, parsed.date1904, scope, graph::settle)
            graph.recalculate(
                seeds, areas, again = round > 0,
                work = { e ->
                    if (e.array != null) {
                        val key = e.sheet to keyAt(e.sheet, e.row, e.col)
                        val size = out.size
                        workOutArray(e, run, key in stuck, out)
                        if (out.size > size) movers.add(key)
                        changed.add(e.sheet)
                    } else {
                        put(
                            e,
                            try {
                                e.formula.eval(run, e.sheet, e.row, e.col, false)
                            } catch (_: NoValue) {
                                STALE
                            } catch (_: StackOverflowError) {
                                STALE
                            },
                        )
                    }
                },
                circular = { e ->
                    if (e.array != null) {
                        val k = keyAt(e.sheet, e.row, e.col)
                        spills[e.sheet][k]?.takeIf { it.values != null }?.let { out.add(it.area(e.sheet)) }
                        putSpill(e.sheet, k, null)
                    }
                    put(e, if (parsed.iterates) STALE else FormulaError.REF)
                },
            )
            if (out.isEmpty() || round > 2 * MAX_ROUNDS) break
            // Arrays that keep changing one another go round in a circle.
            if (++round >= MAX_ROUNDS) stuck.addAll(movers)
            areas = out
            seeds = ArrayList()
        }
        stuckArrays = stuck
    }

    private fun formulaCell(value: Any, style: CellStyle, fmt: String?): SheetCell = when (value) {
        is Double -> NumberFormatter.format(value, fmt, parsed.date1904).let { SheetCell(it.text, CellKind.NUMBER, style, it.color, value, general = it.general) }
        is Boolean -> SheetCell(if (value) "TRUE" else "FALSE", CellKind.BOOLEAN, style)
        is FormulaError -> SheetCell(value.code, CellKind.ERROR, style)
        else -> SheetCell(NumberFormatter.formatText(value.toString(), fmt), CellKind.TEXT, style)
    }

    private fun cachedValue(value: Any): CachedValue? = when (value) {
        STALE -> null
        is Double -> CachedValue.Num(value)
        is Boolean -> CachedValue.Bool(value)
        // Files have the newer errors as this one.
        FormulaError.SPILL, FormulaError.CALC -> CachedValue.Err(FormulaError.VALUE.code)
        is FormulaError -> CachedValue.Err(value.code)
        else -> CachedValue.Str(value.toString())
    }

    private var movedRows: Triple<Int, Int, Array<SheetRow?>>? = null

    /** The rows of a sheet as opened, by row ID, with their cells in the columns they now are in. */
    private fun baseRows(sheet: Int): Array<SheetRow?> {
        val rows = baseSheets[sheet].rows
        val order = colOrders[sheet]
        if (order.isIdentity()) return rows
        movedRows?.let { (s, version, all) -> if (s == sheet && version == order.version) return all }
        val places = IntArray(baseSheets[sheet].colCount) { order.indexOf(it) }
        val lost = places.any { it < 0 }
        // The inserted columns that have the format of one of the file.
        val alike = colLike[sheet].keys.mapNotNull { id -> order.indexOf(id).takeIf { it >= 0 }?.let { at -> inFile(colLike[sheet], id)?.let { at to it } } }.sortedBy { it.first }
        fun formats(r: Int) = alike.mapNotNull { (at, like) -> formatOnly(sheet, r, like)?.let { at to it } }
        return Array(rows.size) { r ->
            val row = rows[r] ?: return@Array null
            val columns = IntArray(row.columns.size) { places.getOrElse(row.columns[it]) { _ -> order.indexOf(row.columns[it]) } }
            val added = formats(r)
            if (added.isNotEmpty()) {
                val all = TreeMap<Int, SheetCell>()
                for (i in columns.indices) if (columns[i] >= 0) all[columns[i]] = row.cells[i]
                all.putAll(added)
                return@Array SheetRow(all.keys.toIntArray(), all.values.toTypedArray())
            }
            if (!lost) return@Array SheetRow(columns, row.cells)
            val kept = columns.indices.filter { columns[it] >= 0 }
            if (kept.isEmpty()) null else SheetRow(IntArray(kept.size) { columns[kept[it]] }, Array(kept.size) { row.cells[kept[it]] })
        }.also { movedRows = Triple(sheet, order.version, it) }
    }

    /** An empty cell with the format of one of the file; null when nothing of it shows. */
    private fun formatOnly(sheet: Int, row: Int, col: Int): SheetCell? {
        val style = parsed.cellStyles[sheet][XlsxSheetPatcher.cellKey(row, col)]?.let { parsed.styles.getOrNull(it) } ?: return null
        return if (SheetBuilder.showsWhenEmpty(style)) SheetCell("", CellKind.EMPTY, style) else null
    }

    /** The cells of a row before edits, in the columns they now are in: of an inserted row only the format of the one it is like. */
    private fun rowBefore(sheet: Int, rowId: Int, rows: Array<SheetRow?>): SheetRow? {
        if (rowId >= 0) return rows.getOrNull(rowId)
        val like = inFile(rowLike[sheet], rowId) ?: return null
        val row = rows.getOrNull(like) ?: return null
        val cells = TreeMap<Int, SheetCell>()
        for (c in row.columns) {
            val col = inFile(colLike[sheet], colOrders[sheet][c]) ?: continue
            formatOnly(sheet, like, col)?.let { cells[c] = it }
        }
        return if (cells.isEmpty()) null else SheetRow(cells.keys.toIntArray(), cells.values.toTypedArray())
    }

    private fun rebuildSheet(sheetIndex: Int) {
        val baseSheet = baseSheets[sheetIndex]
        val order = rowOrders[sheetIndex]
        val ops = ops[sheetIndex]
        val sheetEdits = edits[sheetIndex]
        val sheetStyles = stylePatches[sheetIndex]
        val values = computed[sheetIndex]

        val sheetComments = commentEdits[sheetIndex]
        if (sheetEdits.isEmpty() && values.isEmpty() && sheetStyles.isEmpty() && sheetComments.isEmpty() && addedImages[sheetIndex].isEmpty() && merges[sheetIndex] === baseSheet.merges &&
            colWidthEdits[sheetIndex].isEmpty() && rowHeightEdits[sheetIndex].isEmpty() && ops.isEmpty() && order.size == baseRowCounts[sheetIndex] && order.isIdentity()) {
            replaceSheet(sheetIndex, baseSheet)
            return
        }

        val rowCount = max(order.size, filledRows[sheetIndex])
        val cols = colOrders[sheetIndex]
        val baseRows = baseRows(sheetIndex)
        // One put after the last column shows too.
        var maxCol = ops.fold(baseSheet.colCount) { n, op -> if (op.isRow || op.at > n || (op.delta < 0 && op.at == n)) n else n + op.delta } - 1
        val touchedColsByRowId = HashMap<Int, HashSet<Int>>()
        for ((k, raw) in sheetEdits) {
            val rId = keyRowId(k)
            val c = colOf(sheetIndex, k)
            if (c < 0) continue
            touchedColsByRowId.getOrPut(rId) { HashSet() }.add(c)
            if (raw.isNotEmpty() && c > maxCol) maxCol = c
        }
        for (k in values.keys + sheetStyles.keys) {
            val rId = keyRowId(k)
            val c = colOf(sheetIndex, k)
            if (c < 0) continue
            touchedColsByRowId.getOrPut(rId) { HashSet() }.add(c)
            if (c > maxCol) maxCol = c
        }

        val defaultColPt = SheetBuilder.charsToPt(8.43f + 0.71f)
        val setWidths = colWidthEdits[sheetIndex]
        fun colWidth(c: Int): Float {
            val id = cols[c]
            return setWidths[id]?.let { SheetBuilder.charsToPt(it) } ?: baseSheet.columnWidthsPt.getOrElse(if (id < 0) widthLike[sheetIndex][id] ?: -1 else id) { defaultColPt }
        }
        for (img in addedImages[sheetIndex]) {
            var last = img.colAfter(ops)
            var left = img.widthPt - colWidth(last)
            while (left > 0f && last < SheetBuilder.MAX_COLS - 1) left -= colWidth(++last)
            maxCol = max(maxCol, last)
        }
        for (id in setWidths.keys) maxCol = max(maxCol, cols.indexOf(id))
        maxCol = max(maxCol, filledCols[sheetIndex] - 1)
        for (m in merges[sheetIndex]) maxCol = max(maxCol, min(m.lastCol, SheetBuilder.MAX_COLS - 1))
        val colCount = max(0, maxCol + 1)
        val colWidths = FloatArray(colCount) { colWidth(it) }
        val rowHeights = FloatArray(rowCount)
        val rows = arrayOfNulls<SheetRow>(rowCount)

        java.util.Arrays.fill(rowHeights, DEFAULT_ROW_PT)
        for (vr in 0 until order.size) {
            val rId = order[vr]
            val touchedCols = touchedColsByRowId[rId]
            if (rId >= 0 && touchedCols == null) {
                rows[vr] = baseRows.getOrNull(rId)
                rowHeights[vr] = baseSheet.rowHeightsPt.getOrElse(rId) { 15f }
                continue
            }
            if (rId < 0 && touchedCols == null) {
                rows[vr] = rowBefore(sheetIndex, rId, baseRows)
                rowHeights[vr] = 15f
                continue
            }

            rowHeights[vr] = if (rId >= 0) baseSheet.rowHeightsPt.getOrElse(rId) { 15f } else 15f
            val map = TreeMap<Int, SheetCell>()
            rowBefore(sheetIndex, rId, baseRows)?.let { orig ->
                for (i in orig.columns.indices) map[orig.columns[i]] = orig.cells[i]
            }
            for (c in touchedCols!!) {
                val k = idKey(rId, cols[c])
                val styleIdx = baseStyleIdxById(sheetIndex, rId, cols[c])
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
                            map[c] = SheetCell(formatted.text, CellKind.NUMBER, cellStyle, formatted.color, typed.value, general = formatted.general)
                        }
                        is XlsxCellValue.Bool -> {
                            map[c] = SheetCell(if (typed.value) "TRUE" else "FALSE", CellKind.BOOLEAN, cellStyle)
                        }
                        // Only made for saving.
                        is XlsxCellValue.Filled -> Unit
                        is XlsxCellValue.Formula -> {
                            map[c] = SheetCell(typed.expr, CellKind.TEXT, cellStyle)
                        }
                    }
                } else if (stylePatch != null) {
                    val existing = map[c]
                    map[c] = if (existing != null) {
                        SheetCell(existing.text, existing.kind, cellStyle, existing.formatColor, existing.number, existing.bar, existing.general)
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
            // As when it is opened again: a new row has room for its largest font.
            if (rId < 0) rowHeights[vr] = max(rowHeights[vr], (map.values.maxOfOrNull { if (it.kind == CellKind.EMPTY) 0f else it.style.fontSizePt } ?: 0f) * SheetBuilder.LINE)
            rows[vr] = buildRow(map)
        }

        showArrays(sheetIndex, rows)

        for ((rId, height) in rowHeightEdits[sheetIndex]) {
            for (vr in 0 until order.size) if (order[vr] == rId) rowHeights[vr] = height
        }

        // What else is tied to cells moves with them.
        val links = if (ops.isEmpty()) baseSheet.links else baseSheet.links.mapNotNull { l -> ops.fold(l.range as CellRange?) { r, op -> r?.let { op.range(it) } }?.let { SheetLink(it, l.target) } }
        val comments = if (sheetComments.isEmpty() && ops.isEmpty()) baseSheet.comments else mergeComments(sheetIndex)
        // What is tied to the cells at both ends grows and shrinks with those between.
        val left = colWidths.runningFold(0f, Float::plus)
        val top = rowHeights.runningFold(0f, Float::plus)
        fun x(col: Int) = left[col.coerceIn(0, colCount)]
        fun y(row: Int) = top[row.coerceIn(0, rowCount)]
        fun row(r: Int) = ops.fold(r) { i, op -> op.anchorRow(i) }
        fun col(c: Int) = ops.fold(c) { i, op -> op.anchorCol(i) }
        class Place(val row: Int, val col: Int, val offsetXPt: Float, val offsetYPt: Float, val widthPt: Float, val heightPt: Float)
        fun place(row0: Int, col0: Int, dx: Float, dy: Float, widthPt: Float, heightPt: Float, end: SheetAnchorEnd?): Place {
            val r = row(row0)
            val c = col(col0)
            if (end == null) return Place(r, c, dx, dy, widthPt, heightPt)
            if (end.fixed) {
                val (atCol, inCol) = SheetEdges(colWidths, defaultColPt).locate(SheetEdges.columns(baseSheet).start(col0) + dx)
                val (atRow, inRow) = SheetEdges(rowHeights, DEFAULT_ROW_PT).locate(SheetEdges.rows(baseSheet).start(row0) + dy)
                return Place(atRow, atCol, inCol, inRow, widthPt, heightPt)
            }
            return Place(
                r, c, dx, dy,
                (x(max(c, col(end.col))) + end.offsetXPt - x(c) - dx).coerceAtLeast(1f),
                (y(max(r, row(end.row))) + end.offsetYPt - y(r) - dy).coerceAtLeast(1f),
            )
        }
        val images = baseSheet.images.map {
            val p = place(it.row, it.col, it.offsetXPt, it.offsetYPt, it.widthPt, it.heightPt, it.end)
            SheetImage(it.image, p.row, p.col, p.offsetXPt, p.offsetYPt, p.widthPt, p.heightPt, it.end)
        } + addedImages[sheetIndex].map { SheetImage(it.data, it.rowAfter(ops), it.colAfter(ops), 0f, 0f, it.widthPt, it.heightPt) }
        val charts = baseSheet.charts.map {
            val p = place(it.row, it.col, it.offsetXPt, it.offsetYPt, it.widthPt, it.heightPt, it.end)
            SheetChart(it.chart, p.row, p.col, p.offsetXPt, p.offsetYPt, p.widthPt, p.heightPt, it.end)
        }
        val diagrams = baseSheet.diagrams.map {
            val p = place(it.row, it.col, it.offsetXPt, it.offsetYPt, it.widthPt, it.heightPt, it.end)
            SheetDiagram(it.diagram, p.row, p.col, p.offsetXPt, p.offsetYPt, p.widthPt, p.heightPt, it.end)
        }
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
            frozenRows = ops.fold(baseSheet.frozenRows) { n, op -> op.frozen(n, rows = true) },
            frozenCols = ops.fold(baseSheet.frozenCols) { n, op -> op.frozen(n, rows = false) },
        )

        replaceSheet(sheetIndex, sheet)
    }

    /** Puts in [rows] the values that array formulas give other cells, and takes out those of the file they no longer give. */
    private fun showArrays(sheetIndex: Int, rows: Array<SheetRow?>) {
        val order = rowOrders[sheetIndex]
        val values = TreeMap<Int, HashMap<Int, Any?>>()
        if (filledInFile[sheetIndex].isNotEmpty()) {
            val rowOf = buildRowIdToVisual(order)
            for (k in filledInFile[sheetIndex].keys) {
                val row = rowOf[keyRowId(k)] ?: continue
                val col = colOf(sheetIndex, k)
                if (col >= 0 && k !in edits[sheetIndex] && fill(sheetIndex, k) == Fill.GONE) values.getOrPut(row) { HashMap() }[col] = null
            }
        }
        for (s in spills[sheetIndex].values) {
            if (s.values == null) continue
            for (r in s.row until s.row + s.rows) for (c in s.col until s.col + s.cols) if (r != s.row || c != s.col) values.getOrPut(r) { HashMap() }[c] = s.value(r, c)
        }
        for ((r, cells) in values) {
            val map = TreeMap<Int, SheetCell>()
            rows[r]?.let { for (i in it.columns.indices) map[it.columns[i]] = it.cells[i] }
            for ((c, value) in cells) {
                val rId = if (r < order.size) order[r] else -1
                val index = baseStyleIdxById(sheetIndex, rId, colOrders[sheetIndex][c])
                val style = if (r < order.size) cellStyle(sheetIndex, r, c) else CellStyle.DEFAULT
                if (value != null && value !== STALE) map[c] = formulaCell(value, style, parsed.xfFormats.getOrNull(index))
                else if (style != CellStyle.DEFAULT) map[c] = SheetCell("", CellKind.EMPTY, style) else map.remove(c)
            }
            rows[r] = buildRow(map)
        }
    }

    /** Live comments: originals mapped to their current rows with edits applied, then newly added ones. */
    private fun mergeComments(sheetIndex: Int): List<SheetComment> {
        val rowIdToVisual = buildRowIdToVisual(rowOrders[sheetIndex])
        val changes = commentEdits[sheetIndex]
        val out = ArrayList<SheetComment>()
        for ((k, list) in baseComments[sheetIndex]) {
            val vr = rowIdToVisual[keyRowId(k)] ?: continue
            val c = colOf(sheetIndex, k)
            if (c < 0) continue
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
            val c = colOf(sheetIndex, k)
            if (c >= 0) out.add(SheetComment(vr, c, change.author, change.text))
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
                if (rId !in rMap || colOf(i, k) < 0) continue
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
                if (new.totals > 0) for (c in new.columns.indices) {
                    val k = idKey(old.range.lastRow, colOrders[old.sheet][new.range.firstCol + c])
                    val raw = edits[old.sheet][k] ?: continue
                    totals[c] = input(old.sheet, k, raw).let { if (it is XlsxCellValue.Formula) XlsxCellValue.Formula(stored(old.sheet, it.expr), null) else it }
                }
                if (new != old || totals.isNotEmpty()) pkg.bytes(old.part)?.let { extraModified[old.part] = XlsxTables.patch(it, old, new, totals) }
            }
        }

        // 2. Build per-sheet surgical patches in final visual coordinates.
        val patches = HashMap<String, SheetPatch>()
        for (i in 0 until totalSheets) {
            if (edits[i].isEmpty() && computed[i].isEmpty() && movedFormulas[i].isEmpty() && stylePatches[i].isEmpty() && ops[i].isEmpty() && commentEdits[i].isEmpty() && addedImages[i].isEmpty() &&
                merges[i] === baseSheets[i].merges && colWidthEdits[i].isEmpty() && rowHeightEdits[i].isEmpty()
            ) continue
            val part = parsed.sheetParts[i]
            val rMap = rowMaps[i] ?: buildRowIdToVisual(rowOrders[i])
            /** Where a cell now is; null when its row or column has been deleted. */
            fun place(k: Long): Long? {
                val col = colOf(i, k)
                return if (col < 0) null else rMap[keyRowId(k)]?.let { XlsxSheetPatcher.cellKey(it, col) }
            }
            val commentChanges = HashMap<Long, CommentChange>(commentEdits[i].size * 2)
            for ((k, change) in commentEdits[i]) {
                commentChanges[place(k) ?: continue] = CommentChange(change.text, change.author)
            }
            val cellValues = HashMap<Long, XlsxCellValue>(edits[i].size * 2)
            for ((k, raw) in edits[i]) {
                val vk = place(k) ?: continue
                val classified = input(i, k, raw)
                cellValues[vk] = if (classified is XlsxCellValue.Formula) {
                    XlsxCellValue.Formula(stored(i, classified.expr), computed[i][k]?.let { cachedValue(it) }, arrayRef(i, k, vk))
                } else {
                    classified
                }
            }
            // Formulas of the file that spill may now fill other cells.
            for ((k, a) in baseArrays[i]) {
                if (a.fixed || k in edits[i]) continue
                val value = computed[i][k]?.takeIf { it !== STALE } ?: continue
                val vk = place(k) ?: continue
                cellValues[vk] = XlsxCellValue.Formula(stored(i, baseRawById(i, keyRowId(k), keyCol(k))), cachedValue(value), arrayRef(i, k, vk))
            }
            for (k in filledInFile[i].keys) {
                val vk = place(k) ?: continue
                if (k !in edits[i] && fill(i, k) == Fill.GONE) cellValues[vk] = XlsxCellValue.Clear
            }
            for (s in spills[i].values) {
                if (s.values == null) continue
                for (r in s.row until s.row + s.rows) for (c in s.col until s.col + s.cols) {
                    if (r != s.row || c != s.col) cellValues[XlsxSheetPatcher.cellKey(r, c)] = XlsxCellValue.Filled(cachedValue(s.value(r, c)!!))
                }
            }
            val pictures = addedImages[i].map { SheetPicture(it.source, it.rowAfter(ops[i]), it.colAfter(ops[i]), it.widthPt, it.heightPt) }
            val uneditedCaches = HashMap<Long, CachedValue?>()
            for ((k, value) in computed[i]) {
                if (k !in edits[i]) place(k)?.let { uneditedCaches[it] = cachedValue(value) }
            }
            val formulaTexts = HashMap<Long, String>()
            for ((k, text) in movedFormulas[i]) {
                if (k !in edits[i]) place(k)?.let { formulaTexts[it] = stored(i, text).substring(1) }
            }
            val resolvedStyles = HashMap<Long, Int>(stylePatches[i].size * 2)
            for ((k, patch) in stylePatches[i]) {
                val vk = place(k) ?: continue
                val baseIdx = baseStyleIdxById(i, keyRowId(k), keyCol(k))
                styleIndexMap[baseIdx to patch]?.let { resolvedStyles[vk] = it }
            }
            // Rows and columns alone move the file's own merged areas.
            val moved = baseSheets[i].merges.mapNotNull { m -> ops[i].fold(m as CellRange?) { r, op -> r?.let { op.merge(it) } } }
            val widths = HashMap<Int, Float>()
            for ((id, width) in colWidthEdits[i]) colOrders[i].indexOf(id).let { if (it >= 0) widths[it] = width }
            val heights = HashMap<Int, Float>()
            for ((rId, height) in rowHeightEdits[i]) rMap[rId]?.let { heights[it] = height }
            patches[part] = SheetPatch(
                cellValues, uneditedCaches, resolvedStyles, ops[i].toList(), commentChanges, pictures,
                merges = merges[i].takeIf { it.toSet() != moved.toSet() },
                colWidths = widths,
                rowHeights = heights,
                formulaTexts = formulaTexts,
                name = baseSheets[i].name,
                before = baseSheets[i],
                after = document.sheets.getOrNull(i),
            )
        }
        XlsxSheetPatcher.save(workingFile, target, parsed.mainPart, patches, streamThresholdBytes, extraModified)
    }

    /** A formula of [sheet] as files have it. */
    private fun stored(sheet: Int, formula: String) = FormulaText.stored(formula) { scope.name(it, sheet) != null || scope.table(it) != null }

    private fun arrayRef(sheet: Int, k: Long, place: Long): ArrayRef? {
        val row = XlsxSheetPatcher.keyRow(place)
        val col = XlsxSheetPatcher.keyCol(place)
        val size = graph.get(sheet, row, col)?.array ?: return null
        val s = spills[sheet][k]?.takeIf { it.values != null }
        val rows = if (size.dynamic) s?.rows ?: 1 else size.rows
        val cols = if (size.dynamic) s?.cols ?: 1 else size.cols
        return ArrayRef(CellRange(row, col, row + rows - 1, col + cols - 1), size.dynamic)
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

    /** As [IntOrder] for columns, of which there are as many as a sheet can have; those past the ones listed are as in the file. */
    private class ColOrder {
        private val ids = ArrayList<Int>()

        /** The column of the file that comes after [ids]. */
        private var next = 0
        private var places: HashMap<Int, Int>? = null

        /** Another one for each change. */
        var version = 0
            private set

        operator fun get(index: Int): Int = if (index < ids.size) ids[index] else next + index - ids.size

        fun indexOf(id: Int): Int {
            if (id >= next) return ids.size + id - next
            val all = places ?: HashMap<Int, Int>(ids.size * 2).also { map ->
                ids.forEachIndexed { i, x -> map[x] = i }
                places = map
            }
            return all[id] ?: -1
        }

        fun insert(index: Int, id: Int) {
            list(index)
            ids.add(index, id)
            changed()
        }

        fun removeAt(index: Int) {
            list(index + 1)
            ids.removeAt(index)
            changed()
        }

        fun isIdentity(): Boolean = ids.size == next && ids.indices.all { ids[it] == it }

        private fun list(count: Int) {
            while (ids.size < count) ids.add(next++)
        }

        private fun changed() {
            places = null
            version++
        }
    }

    companion object {
        /** Stands for the value of a formula that can no longer be told. */
        private val STALE = Any()

        /** How often arrays may change the cells that others are worked out from. */
        private const val MAX_ROUNDS = 100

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

        private fun idKey(rowId: Int, colId: Int): Long = (rowId.toLong() shl 32) or (colId.toLong() and 0xFFFFFFFFL)
        private fun keyRowId(k: Long): Int = (k shr 32).toInt()
        private fun keyCol(k: Long): Int = k.toInt()

        private fun buildRowIdToVisual(order: IntOrder): HashMap<Int, Int> {
            val map = HashMap<Int, Int>(order.size * 2)
            for (vr in 0 until order.size) map[order[vr]] = vr
            return map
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
