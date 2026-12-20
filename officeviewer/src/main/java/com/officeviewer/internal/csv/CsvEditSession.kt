package com.officeviewer.internal.csv

import com.officeviewer.internal.SheetBuilder
import com.officeviewer.internal.edit.EditCommand
import com.officeviewer.internal.edit.FormulaShifter
import com.officeviewer.internal.edit.SheetEditSession
import com.officeviewer.model.CellKind
import com.officeviewer.model.CellStyle
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.Sheet
import com.officeviewer.model.SheetCell
import com.officeviewer.model.SheetRow
import com.officeviewer.model.Workbook
import java.io.BufferedOutputStream
import java.io.BufferedWriter
import java.io.File
import java.io.FileOutputStream
import java.io.OutputStreamWriter
import java.nio.charset.Charset
import java.nio.charset.CharsetEncoder
import java.text.Normalizer
import java.util.TreeMap
import kotlin.math.max
import kotlin.math.min

/**
 * Sparse-overlay editing session for CSV and TSV files.
 *
 * Keeps [baseSheet] immutable and maps visual rows/columns to stable IDs (`>= 0` for original
 * rows/columns, `< 0` for inserted ones). Only edited cells live in [edits], so editing or saving
 * a 50,000-row (>2 MB) CSV never duplicates the full table of strings in memory.
 */
internal class CsvEditSession(
    private val baseSheet: Sheet,
    val meta: CsvMeta,
    private val baseRawOverrides: Map<Long, String>,
    private val workingFile: File? = null,
) : SheetEditSession {

    override val format: OfficeFormat get() = meta.format

    override val supportsRowEdit: Boolean = true
    override val supportsColEdit: Boolean = true

    override val suggestedMimeType: String
        get() = if (meta.format == OfficeFormat.TSV) "text/tab-separated-values" else "text/csv"

    override var document: Workbook = Workbook(meta.format, listOf(baseSheet))
        private set

    /** Visual row index -> stable row ID (`>= 0` in [baseSheet], `< 0` for inserted rows). */
    private val rowOrder = IntOrder(baseSheet.rowCount)

    /** Visual col index -> stable col ID (`>= 0` in [baseSheet], `< 0` for inserted cols). */
    private val colOrder = IntOrder(baseSheet.colCount)

    private var nextRowId = -1
    private var nextColId = -1

    /** Pre-extracted original formulas keyed by stable `idKey(rowId, colId)`. */
    private val baseFormulas: HashMap<Long, String> = HashMap<Long, String>().apply {
        for ((k, raw) in baseRawOverrides) {
            if (raw.length > 1 && raw[0] == '=') {
                val r = (k ushr 20).toInt()
                val c = (k and 0xFFFFFL).toInt()
                put(idKey(r, c), raw)
            }
        }
    }

    /** Sparse map of stable `idKey(rowId, colId)` -> raw edited text (`""` means cleared). */
    private val edits = HashMap<Long, String>()

    private fun baseRawById(rowId: Int, colId: Int): String {
        if (rowId < 0 || colId < 0) return ""
        return baseRawOverrides[CsvParser.cellKey(rowId, colId)] ?: baseSheet.cell(rowId, colId)?.text ?: ""
    }

    private fun rawById(rowId: Int, colId: Int): String = edits[idKey(rowId, colId)] ?: baseRawById(rowId, colId)

    override fun rawCell(sheetIndex: Int, row: Int, col: Int): String {
        if (sheetIndex != 0 || row < 0 || col < 0) return ""
        if (row >= rowOrder.size || col >= colOrder.size) return ""
        return rawById(rowOrder[row], colOrder[col])
    }

    override fun setCell(sheetIndex: Int, row: Int, col: Int, raw: String): EditCommand? {
        if (sheetIndex != 0 || row < 0 || col < 0) return null
        val clean = if ('\r' in raw) raw.replace("\r\n", "\n").replace('\r', '\n') else raw
        val old = rawCell(0, row, col)
        if (old == clean) return null

        val prevRows = rowOrder.size
        val prevCols = colOrder.size
        val addedRowIds = if (row >= prevRows) IntArray(row - prevRows + 1) { nextRowId-- } else EMPTY_INTS
        val addedColIds = if (col >= prevCols) IntArray(col - prevCols + 1) { nextColId-- } else EMPTY_INTS
        val targetRowId = if (row < prevRows) rowOrder[row] else addedRowIds.last()
        val targetColId = if (col < prevCols) colOrder[col] else addedColIds.last()

        val cmd = object : EditCommand {
            override fun undo() {
                putRawById(targetRowId, targetColId, old)
                if (addedRowIds.isNotEmpty()) rowOrder.truncate(prevRows)
                if (addedColIds.isNotEmpty()) colOrder.truncate(prevCols)
                rebuildDocument()
            }

            override fun redo() {
                for (id in addedRowIds) rowOrder.add(id)
                for (id in addedColIds) colOrder.add(id)
                putRawById(targetRowId, targetColId, clean)
                rebuildDocument()
            }
        }
        cmd.redo()
        return cmd
    }

    override fun insertRow(sheetIndex: Int, at: Int): EditCommand? {
        if (sheetIndex != 0 || at < 0) return null
        val idx = min(at, rowOrder.size)
        val newId = nextRowId--
        val shifted = computeFormulaShifts(isRow = true, at = idx, delta = 1, excludedId = Int.MIN_VALUE)
        val cmd = object : EditCommand {
            override fun undo() {
                rowOrder.removeAt(idx)
                for (s in shifted) putRawById(s.rowId, s.colId, s.oldFormula)
                rebuildDocument()
            }

            override fun redo() {
                rowOrder.insert(idx, newId)
                for (s in shifted) putRawById(s.rowId, s.colId, s.newFormula)
                rebuildDocument()
            }
        }
        cmd.redo()
        return cmd
    }

    override fun deleteRow(sheetIndex: Int, at: Int): EditCommand? {
        if (sheetIndex != 0 || at !in 0 until rowOrder.size) return null
        val removedId = rowOrder[at]
        val shifted = computeFormulaShifts(isRow = true, at = at, delta = -1, excludedId = removedId)
        val cmd = object : EditCommand {
            override fun undo() {
                rowOrder.insert(at, removedId)
                for (s in shifted) putRawById(s.rowId, s.colId, s.oldFormula)
                rebuildDocument()
            }

            override fun redo() {
                rowOrder.removeAt(at)
                for (s in shifted) putRawById(s.rowId, s.colId, s.newFormula)
                rebuildDocument()
            }
        }
        cmd.redo()
        return cmd
    }

    override fun insertCol(sheetIndex: Int, at: Int): EditCommand? {
        if (sheetIndex != 0 || at < 0) return null
        val idx = min(at, colOrder.size)
        val newId = nextColId--
        val shifted = computeFormulaShifts(isRow = false, at = idx, delta = 1, excludedId = Int.MIN_VALUE)
        val cmd = object : EditCommand {
            override fun undo() {
                colOrder.removeAt(idx)
                for (s in shifted) putRawById(s.rowId, s.colId, s.oldFormula)
                rebuildDocument()
            }

            override fun redo() {
                colOrder.insert(idx, newId)
                for (s in shifted) putRawById(s.rowId, s.colId, s.newFormula)
                rebuildDocument()
            }
        }
        cmd.redo()
        return cmd
    }

    override fun deleteCol(sheetIndex: Int, at: Int): EditCommand? {
        if (sheetIndex != 0 || at !in 0 until colOrder.size) return null
        val removedId = colOrder[at]
        val shifted = computeFormulaShifts(isRow = false, at = at, delta = -1, excludedId = removedId)
        val cmd = object : EditCommand {
            override fun undo() {
                colOrder.insert(at, removedId)
                for (s in shifted) putRawById(s.rowId, s.colId, s.oldFormula)
                rebuildDocument()
            }

            override fun redo() {
                colOrder.removeAt(at)
                for (s in shifted) putRawById(s.rowId, s.colId, s.newFormula)
                rebuildDocument()
            }
        }
        cmd.redo()
        return cmd
    }

    private class ShiftedFormula(val rowId: Int, val colId: Int, val oldFormula: String, val newFormula: String)

    /** Collects formula rewrites for all currently visible formulas without scanning non-formula cells. */
    private fun computeFormulaShifts(isRow: Boolean, at: Int, delta: Int, excludedId: Int): List<ShiftedFormula> {
        val out = ArrayList<ShiftedFormula>()
        var rowIds: HashSet<Int>? = null
        var colIds: HashSet<Int>? = null
        fun isVisible(rId: Int, cId: Int): Boolean {
            if (isRow && rId == excludedId) return false
            if (!isRow && cId == excludedId) return false
            val rs = rowIds ?: rowOrder.toSet().also { rowIds = it }
            val cs = colIds ?: colOrder.toSet().also { colIds = it }
            return rId in rs && cId in cs
        }
        fun visit(k: Long, raw: String) {
            if (raw.length <= 1 || raw[0] != '=') return
            val rId = keyRowId(k)
            val cId = keyColId(k)
            if (!isVisible(rId, cId)) return
            val next = FormulaShifter.shift(raw, isRow, at, delta)
            if (next != raw) out.add(ShiftedFormula(rId, cId, raw, next))
        }
        for ((k, raw) in baseFormulas) {
            if (k !in edits) visit(k, raw)
        }
        for ((k, raw) in edits) {
            visit(k, raw)
        }
        return out
    }

    private fun putRawById(rowId: Int, colId: Int, raw: String) {
        val k = idKey(rowId, colId)
        if (raw == baseRawById(rowId, colId)) edits.remove(k) else edits[k] = raw
    }

    private fun rebuildDocument() {
        val rowCount = rowOrder.size
        val colCount = colOrder.size
        val colsIdentity = colCount == baseSheet.colCount && colOrder.isIdentity()

        val defaultColPt = SheetBuilder.charsToPt(CsvParser.DEFAULT_CHARS)
        val colWidths = FloatArray(colCount) { vc ->
            val cId = colOrder[vc]
            if (cId >= 0 && cId < baseSheet.columnWidthsPt.size) baseSheet.columnWidthsPt[cId] else defaultColPt
        }
        val rowHeights = FloatArray(rowCount)

        // Map original baseSheet col index -> visual col index (-1 if deleted) when columns moved.
        val baseColToVisual: IntArray? = if (colsIdentity) {
            null
        } else {
            IntArray(baseSheet.colCount) { -1 }.also { map ->
                for (vc in 0 until colCount) {
                    val cId = colOrder[vc]
                    if (cId >= 0 && cId < map.size) map[cId] = vc
                }
            }
        }
        val colIdToVisual: HashMap<Int, Int>? = if (edits.isEmpty() && baseFormulas.isEmpty()) {
            null
        } else {
            HashMap<Int, Int>(colCount * 2).also { map ->
                for (vc in 0 until colCount) map[colOrder[vc]] = vc
            }
        }

        // Group sparse cell edits by stable rowId (only touches rows that actually have edits).
        val editsByRowId = HashMap<Int, ArrayList<Pair<Int, String>>>()
        for ((k, raw) in edits) {
            editsByRowId.getOrPut(keyRowId(k)) { ArrayList() }.add(keyColId(k) to raw)
        }

        val rows = arrayOfNulls<SheetRow>(rowCount)
        for (vr in 0 until rowCount) {
            val rId = rowOrder[vr]
            val rowEdits = editsByRowId[rId]
            if (rId >= 0 && colsIdentity && rowEdits == null) {
                // Fast zero-allocation path for untouched rows (keeps 50k-row CSVs fast and light).
                rows[vr] = baseSheet.rows.getOrNull(rId)
                rowHeights[vr] = baseSheet.rowHeightsPt.getOrElse(rId) { CsvParser.LINE_PT }
                continue
            }
            if (rId < 0 && rowEdits == null) {
                rows[vr] = null
                rowHeights[vr] = CsvParser.LINE_PT
                continue
            }

            val baseRow = if (rId >= 0) baseSheet.rows.getOrNull(rId) else null
            if (rowEdits == null && baseRow != null && baseColToVisual != null) {
                // Only column order changed: remap existing SheetCell references without copying strings.
                val remapped = remapRowCols(baseRow, baseColToVisual)
                rows[vr] = remapped
                rowHeights[vr] = rowHeightFor(remapped, baseSheet.rowHeightsPt.getOrElse(rId) { CsvParser.LINE_PT })
                continue
            }

            val map = TreeMap<Int, SheetCell>()
            if (baseRow != null) {
                if (baseColToVisual == null) {
                    for (i in baseRow.columns.indices) map[baseRow.columns[i]] = baseRow.cells[i]
                } else {
                    for (i in baseRow.columns.indices) {
                        val origC = baseRow.columns[i]
                        val vc = if (origC < baseColToVisual.size) baseColToVisual[origC] else -1
                        if (vc >= 0) map[vc] = baseRow.cells[i]
                    }
                }
            }
            if (rowEdits != null && colIdToVisual != null) {
                for ((cId, raw) in rowEdits) {
                    val vc = colIdToVisual[cId] ?: continue
                    if (raw.isEmpty()) {
                        map.remove(vc)
                    } else {
                        val cell = CsvParser.cell(raw)
                        map[vc] = cell
                        val need = SheetBuilder.charsToPt(
                            min(CsvParser.MAX_CHARS, max(CsvParser.DEFAULT_CHARS, CsvParser.longestLine(cell.text) + CsvParser.PADDING_CHARS + 0.5f)),
                        )
                        if (need > colWidths[vc]) colWidths[vc] = need
                    }
                }
            }
            val built = buildRow(map)
            rows[vr] = built
            rowHeights[vr] = rowHeightFromCells(built)
        }

        // Collect all visible active formulas without scanning non-formula cells.
        val formulas = ArrayList<Triple<Int, Int, String>>()
        if (baseFormulas.isNotEmpty() || edits.isNotEmpty()) {
            var rowIdToVisual: HashMap<Int, Int>? = null
            val rowsIdentity = rowCount == baseSheet.rowCount && rowOrder.isIdentity()
            fun visualRow(rId: Int): Int {
                if (rowsIdentity) return if (rId in 0 until rowCount) rId else -1
                val map = rowIdToVisual ?: HashMap<Int, Int>(rowCount * 2).also { m ->
                    for (vr in 0 until rowCount) m[rowOrder[vr]] = vr
                    rowIdToVisual = m
                }
                return map[rId] ?: -1
            }
            fun addIfFormula(k: Long, raw: String) {
                if (raw.length <= 1 || raw[0] != '=') return
                val vr = visualRow(keyRowId(k))
                val vc = colIdToVisual?.get(keyColId(k)) ?: -1
                if (vr >= 0 && vc >= 0) formulas.add(Triple(vr, vc, raw))
            }
            for ((k, raw) in baseFormulas) {
                if (k !in edits) addIfFormula(k, raw)
            }
            for ((k, raw) in edits) {
                addIfFormula(k, raw)
            }
        }

        // Clone any unedited row that contains a formula so evaluateFormulas never mutates baseSheet.
        for ((vr, _, _) in formulas) {
            val orig = rows[vr]
            val rId = rowOrder[vr]
            if (orig != null && rId >= 0 && orig === baseSheet.rows.getOrNull(rId)) {
                rows[vr] = SheetRow(orig.columns, orig.cells.copyOf())
            }
        }

        val sheet = Sheet(
            name = baseSheet.name,
            rows = rows,
            columnWidthsPt = colWidths,
            rowHeightsPt = rowHeights,
            merges = baseSheet.merges,
            showGridLines = baseSheet.showGridLines,
        )
        if (formulas.isNotEmpty()) {
            CsvParser.evaluateFormulas(sheet, formulas, decimalComma = meta.separator == ';')
        }
        document = Workbook(meta.format, listOf(sheet))
    }

    /**
     * Streams rows directly from [baseSheet] + sparse [edits] to [target] in O(1) extra memory
     * (never materializing a full 2D string table), preserving original metadata and RFC 4180 quoting.
     */
    override fun writeTo(target: File) {
        val rowCount = rowOrder.size
        val colCount = colOrder.size
        val colsIdentity = colCount == baseSheet.colCount && colOrder.isIdentity()
        val colIdToVisual = HashMap<Int, Int>(colCount * 2).apply {
            for (vc in 0 until colCount) put(colOrder[vc], vc)
        }
        val baseColToVisual: IntArray? = if (colsIdentity) {
            null
        } else {
            IntArray(baseSheet.colCount) { -1 }.also { map ->
                for (vc in 0 until colCount) {
                    val cId = colOrder[vc]
                    if (cId >= 0 && cId < map.size) map[cId] = vc
                }
            }
        }
        val editsByRowId = HashMap<Int, HashMap<Int, String>>()
        for ((k, raw) in edits) {
            val vc = colIdToVisual[keyColId(k)] ?: continue
            editsByRowId.getOrPut(keyRowId(k)) { HashMap() }[vc] = raw
        }

        val win1258 = meta.charset.name().equals("windows-1258", ignoreCase = true)
        val (outCharset, outBom) = chooseCharset(rowCount, editsByRowId, baseColToVisual, win1258)
        val useWin1258 = outCharset.name().equals("windows-1258", ignoreCase = true)

        BufferedOutputStream(FileOutputStream(target, false)).use { out ->
            if (outBom.isNotEmpty()) out.write(outBom)
            BufferedWriter(OutputStreamWriter(out, outCharset)).use { w ->
                var wroteAny = outBom.isNotEmpty()
                if (meta.sepDirectiveLine != null) {
                    w.write(meta.sepDirectiveLine)
                    w.write(meta.lineEnding)
                    wroteAny = true
                }
                for (vr in 0 until rowCount) {
                    val rId = rowOrder[vr]
                    val rowEdits = editsByRowId[rId]
                    val lastCol = lastNonEmptyVisualCol(rId, rowEdits, baseColToVisual)
                    for (vc in 0..lastCol) {
                        if (vc > 0) {
                            w.write(meta.separator.code)
                            wroteAny = true
                        }
                        val raw = rowEdits?.get(vc) ?: baseRawById(rId, colOrder[vc])
                        if (raw.isNotEmpty()) {
                            val prepared = if (useWin1258) toWindows1258(raw) else raw
                            writeField(w, prepared, vr, vc)
                            wroteAny = true
                        }
                    }
                    if (vr < rowCount - 1 || meta.trailingNewline) {
                        w.write(meta.lineEnding)
                        wroteAny = true
                    }
                }
                if (!wroteAny) w.write(meta.lineEnding)
            }
        }
    }

    override fun close() {
        workingFile?.delete()
    }

    private fun chooseCharset(
        rowCount: Int,
        editsByRowId: Map<Int, Map<Int, String>>,
        baseColToVisual: IntArray?,
        isWin1258: Boolean,
    ): Pair<Charset, ByteArray> {
        if (meta.charset == Charsets.UTF_8 || meta.charset == Charsets.UTF_16LE || meta.charset == Charsets.UTF_16BE) {
            return meta.charset to meta.bom
        }
        val enc = meta.charset.newEncoder()
        // Only edited values can introduce characters outside the file's original charset.
        for ((_, rowEdits) in editsByRowId) {
            for ((_, raw) in rowEdits) {
                if (raw.isEmpty()) continue
                val candidate = if (isWin1258) toWindows1258(raw) else raw
                if (!canEncodeAll(enc, candidate)) return Charsets.UTF_8 to ByteArray(0)
            }
        }
        // Fallback check on untouched cells only if base sheet is small or non-standard charset.
        if (editsByRowId.isEmpty() && rowCount <= 2000) {
            for (vr in 0 until rowCount) {
                val rId = rowOrder[vr]
                val lastCol = lastNonEmptyVisualCol(rId, null, baseColToVisual)
                for (vc in 0..lastCol) {
                    val raw = baseRawById(rId, colOrder[vc])
                    if (raw.isEmpty()) continue
                    val candidate = if (isWin1258) toWindows1258(raw) else raw
                    if (!canEncodeAll(enc, candidate)) return Charsets.UTF_8 to ByteArray(0)
                }
            }
        }
        return meta.charset to meta.bom
    }

    private fun lastNonEmptyVisualCol(
        rowId: Int,
        rowEdits: Map<Int, String>?,
        baseColToVisual: IntArray?,
    ): Int {
        var last = -1
        val baseRow = if (rowId >= 0) baseSheet.rows.getOrNull(rowId) else null
        if (baseRow != null) {
            if (baseColToVisual == null) {
                for (i in baseRow.columns.lastIndex downTo 0) {
                    val vc = baseRow.columns[i]
                    if (rowEdits != null && vc in rowEdits) {
                        if (rowEdits[vc]!!.isNotEmpty()) {
                            last = vc
                            break
                        }
                    } else {
                        last = vc
                        break
                    }
                }
            } else {
                for (i in baseRow.columns.indices) {
                    val origC = baseRow.columns[i]
                    val vc = if (origC < baseColToVisual.size) baseColToVisual[origC] else -1
                    if (vc < 0) continue
                    if (rowEdits != null && vc in rowEdits) {
                        if (rowEdits[vc]!!.isNotEmpty() && vc > last) last = vc
                    } else if (vc > last) {
                        last = vc
                    }
                }
            }
        }
        if (rowEdits != null) {
            for ((vc, raw) in rowEdits) {
                if (raw.isNotEmpty() && vc > last) last = vc
            }
        }
        return last
    }

    private fun writeField(w: BufferedWriter, value: String, row: Int, col: Int) {
        val needsQuote = meta.separator in value ||
            '"' in value ||
            '\n' in value ||
            '\r' in value ||
            (row == 0 && col == 0 && meta.sepDirectiveLine == null && value.length == 5 && value.startsWith("sep=", ignoreCase = true))
        if (!needsQuote) {
            w.write(value)
            return
        }
        w.write('"'.code)
        for (i in value.indices) {
            val ch = value[i]
            if (ch == '"') w.write("\"\"") else w.write(ch.code)
        }
        w.write('"'.code)
    }

    /** Primitive IntArray list for row/column ordering (avoids boxing 50k+ Integers on large CSVs). */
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

        private fun idKey(rowId: Int, colId: Int): Long = (rowId.toLong() shl 32) or (colId.toLong() and 0xFFFFFFFFL)
        private fun keyRowId(k: Long): Int = (k shr 32).toInt()
        private fun keyColId(k: Long): Int = k.toInt()

        private fun remapRowCols(baseRow: SheetRow, baseColToVisual: IntArray): SheetRow? {
            var count = 0
            for (i in baseRow.columns.indices) {
                val c = baseRow.columns[i]
                if (c < baseColToVisual.size && baseColToVisual[c] >= 0) count++
            }
            if (count == 0) return null
            val cols = IntArray(count)
            val cells = arrayOfNulls<SheetCell>(count)
            var out = 0
            for (i in baseRow.columns.indices) {
                val c = baseRow.columns[i]
                val vc = if (c < baseColToVisual.size) baseColToVisual[c] else -1
                if (vc >= 0) {
                    cols[out] = vc
                    cells[out] = baseRow.cells[i]
                    out++
                }
            }
            @Suppress("UNCHECKED_CAST")
            return SheetRow(cols, cells as Array<SheetCell>)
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

        private fun rowHeightFromCells(row: SheetRow?): Float {
            if (row == null) return CsvParser.LINE_PT
            var maxLines = 1
            for (cell in row.cells) {
                if ('\n' in cell.text) {
                    val lines = 1 + cell.text.count { it == '\n' }
                    if (lines > maxLines) maxLines = lines
                }
            }
            return min(CsvParser.MAX_ROW_PT, maxLines * CsvParser.LINE_PT)
        }

        private fun rowHeightFor(row: SheetRow?, fallback: Float): Float =
            if (row == null) CsvParser.LINE_PT else max(CsvParser.LINE_PT, min(fallback, rowHeightFromCells(row)))

        private fun isVietnameseTone(ch: Char): Boolean =
            ch == '\u0300' || ch == '\u0301' || ch == '\u0303' || ch == '\u0309' || ch == '\u0323'

        /**
         * Windows-1258 stores Vietnamese letters as a composed vowel (`â`, `ă`, `ê`, `ô`, `ơ`, `ư`, `đ`)
         * followed by a separate combining tone mark (`\u0300`, `\u0301`, `\u0303`, `\u0309`, `\u0323`).
         */
        internal fun toWindows1258(text: String): String {
            var changed = false
            val sb = StringBuilder(text.length + 8)
            val nonTones = StringBuilder(4)
            val tones = StringBuilder(2)
            for (i in text.indices) {
                val ch = text[i]
                if (ch.code < 0x80) {
                    sb.append(ch)
                    continue
                }
                val nfd = Normalizer.normalize(ch.toString(), Normalizer.Form.NFD)
                if (nfd.length > 1 && nfd.any { isVietnameseTone(it) }) {
                    nonTones.setLength(0)
                    tones.setLength(0)
                    for (j in nfd.indices) {
                        val c = nfd[j]
                        if (isVietnameseTone(c)) tones.append(c) else nonTones.append(c)
                    }
                    sb.append(Normalizer.normalize(nonTones.toString(), Normalizer.Form.NFC))
                    sb.append(tones)
                    changed = true
                } else {
                    sb.append(ch)
                }
            }
            return if (changed) sb.toString() else text
        }

        private fun canEncodeAll(encoder: CharsetEncoder, s: String): Boolean {
            encoder.reset()
            return encoder.canEncode(s)
        }
    }
}
