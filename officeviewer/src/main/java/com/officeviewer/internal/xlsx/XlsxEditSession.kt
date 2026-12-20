package com.officeviewer.internal.xlsx

import com.officeviewer.internal.CfFormula
import com.officeviewer.internal.NumberFormatter
import com.officeviewer.internal.SheetBuilder
import com.officeviewer.internal.edit.EditCommand
import com.officeviewer.internal.edit.SheetEditSession
import com.officeviewer.model.CellKind
import com.officeviewer.model.CellStyle
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.Sheet
import com.officeviewer.model.SheetCell
import com.officeviewer.model.SheetRow
import com.officeviewer.model.Workbook
import java.io.File
import java.util.Calendar
import java.util.TimeZone
import java.util.TreeMap
import kotlin.math.max

/**
 * Surgical XLSX editing session backed by an immutable baseline copy ([workingFile]) of the source
 * package.
 *
 * Keeps untouched sheets, rows, styles, charts, images, SmartArt, macros, and extensions intact;
 * on edit, updates only the affected sheet snapshot and recalculates supported formulas live; on
 * save, patches only modified XML parts via [XlsxSheetPatcher].
 */
internal class XlsxEditSession(
    private val parsed: XlsxParseResult,
    private val workingFile: File,
    private val streamThresholdBytes: Long = XlsxSheetPatcher.DEFAULT_STREAM_THRESHOLD_BYTES,
) : SheetEditSession {

    override val format: OfficeFormat = OfficeFormat.XLSX

    override val suggestedMimeType: String = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

    override var document: Workbook = parsed.workbook
        private set

    private val sheetCount = parsed.workbook.sheets.size

    /** Sparse per-sheet cell edits: `(row shl 20) or col -> raw text` (`""` means cleared). */
    private val edits = Array(sheetCount) { HashMap<Long, String>() }

    /** Per-sheet freshly computed formula caches (`null` = unsupported formula -> omit stale `<v>`). */
    private val formulaCaches = Array(sheetCount) { HashMap<Long, CachedValue?>() }

    private fun baseRaw(sheetIndex: Int, row: Int, col: Int): String {
        val k = XlsxSheetPatcher.cellKey(row, col)
        parsed.formulas[sheetIndex][k]?.let { return it }
        val cell = parsed.workbook.sheets[sheetIndex].cell(row, col) ?: return ""
        return when {
            cell.kind == CellKind.NUMBER && !cell.number.isNaN() -> XlsxSheetPatcher.formatXmlNumber(cell.number)
            cell.kind == CellKind.EMPTY -> ""
            else -> cell.text
        }
    }

    override fun rawCell(sheetIndex: Int, row: Int, col: Int): String {
        if (sheetIndex !in 0 until sheetCount || row < 0 || col < 0) return ""
        val k = XlsxSheetPatcher.cellKey(row, col)
        return edits[sheetIndex][k] ?: baseRaw(sheetIndex, row, col)
    }

    override fun setCell(sheetIndex: Int, row: Int, col: Int, raw: String): EditCommand? {
        if (sheetIndex !in 0 until sheetCount || row < 0 || col < 0) return null
        val clean = if ('\r' in raw) raw.replace("\r\n", "\n").replace('\r', '\n') else raw
        val old = rawCell(sheetIndex, row, col)
        if (old == clean) return null
        val cmd = object : EditCommand {
            override fun undo() {
                putRaw(sheetIndex, row, col, old)
                rebuildSheet(sheetIndex)
            }

            override fun redo() {
                putRaw(sheetIndex, row, col, clean)
                rebuildSheet(sheetIndex)
            }
        }
        cmd.redo()
        return cmd
    }

    private fun putRaw(sheetIndex: Int, row: Int, col: Int, raw: String) {
        val k = XlsxSheetPatcher.cellKey(row, col)
        if (raw == baseRaw(sheetIndex, row, col)) edits[sheetIndex].remove(k) else edits[sheetIndex][k] = raw
    }

    private fun rebuildSheet(sheetIndex: Int) {
        val baseSheet = parsed.workbook.sheets[sheetIndex]
        val sheetEdits = edits[sheetIndex]
        val cacheMap = formulaCaches[sheetIndex]
        cacheMap.clear()

        if (sheetEdits.isEmpty()) {
            replaceSheet(sheetIndex, baseSheet)
            return
        }

        var maxRow = baseSheet.rowCount - 1
        var maxCol = baseSheet.colCount - 1
        val editsByRow = HashMap<Int, ArrayList<Pair<Int, String>>>()
        for ((k, raw) in sheetEdits) {
            val r = XlsxSheetPatcher.keyRow(k)
            val c = XlsxSheetPatcher.keyCol(k)
            editsByRow.getOrPut(r) { ArrayList() }.add(c to raw)
            if (raw.isNotEmpty()) {
                if (r > maxRow) maxRow = r
                if (c > maxCol) maxCol = c
            }
        }
        val rowCount = max(0, maxRow + 1)
        val colCount = max(0, maxCol + 1)
        val rows = baseSheet.rows.copyOf(rowCount)
        val defaultColPt = SheetBuilder.charsToPt(8.43f + 0.71f)
        val colWidths = FloatArray(colCount) { c ->
            if (c < baseSheet.columnWidthsPt.size) baseSheet.columnWidthsPt[c] else defaultColPt
        }
        val rowHeights = FloatArray(rowCount) { r ->
            if (r < baseSheet.rowHeightsPt.size) baseSheet.rowHeightsPt[r] else 15f
        }

        val stylesForSheet = parsed.cellStyles[sheetIndex]
        for ((r, rowEdits) in editsByRow) {
            if (r >= rowCount) continue
            val map = TreeMap<Int, SheetCell>()
            baseSheet.rows.getOrNull(r)?.let { orig ->
                for (i in orig.columns.indices) map[orig.columns[i]] = orig.cells[i]
            }
            for ((c, raw) in rowEdits) {
                val styleIdx = stylesForSheet[XlsxSheetPatcher.cellKey(r, c)] ?: 0
                val cellStyle = parsed.styles.getOrNull(styleIdx) ?: CellStyle.DEFAULT
                val numFmt = parsed.xfFormats.getOrNull(styleIdx)
                val typed = classifyInput(raw)
                when (typed) {
                    XlsxCellValue.Clear -> {
                        if (styleIdx > 0) {
                            map[c] = SheetCell("", CellKind.EMPTY, cellStyle)
                        } else {
                            map.remove(c)
                        }
                    }
                    is XlsxCellValue.Text -> {
                        val effectiveStyle = if ('\n' in typed.text && !cellStyle.wrap) cellStyle.copy(wrap = true) else cellStyle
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
                        // Temporary placeholder until CfFormula evaluation below replaces it.
                        map[c] = SheetCell(typed.expr, CellKind.TEXT, cellStyle)
                    }
                }
            }
            rows[r] = buildRow(map)
        }

        // Collect all active formulas on this sheet (original unedited + edited formulas).
        val activeFormulas = HashMap<Long, String>()
        for ((k, expr) in parsed.formulas[sheetIndex]) {
            if (k !in sheetEdits) activeFormulas[k] = expr
        }
        for ((k, raw) in sheetEdits) {
            if (raw.length > 1 && raw[0] == '=') activeFormulas[k] = raw
        }

        // Clone untouched formula rows so evaluation never mutates parsed.workbook.
        for (k in activeFormulas.keys) {
            val r = XlsxSheetPatcher.keyRow(k)
            if (r < rowCount && r !in editsByRow) {
                val orig = rows[r]
                if (orig != null && orig === baseSheet.rows.getOrNull(r)) {
                    rows[r] = SheetRow(orig.columns, orig.cells.copyOf())
                }
            }
        }

        val sheet = Sheet(
            name = baseSheet.name,
            rows = rows,
            columnWidthsPt = colWidths,
            rowHeightsPt = rowHeights,
            merges = baseSheet.merges,
            showGridLines = baseSheet.showGridLines,
            images = baseSheet.images,
            charts = baseSheet.charts,
            diagrams = baseSheet.diagrams,
            links = baseSheet.links,
            comments = baseSheet.comments,
            frozenRows = baseSheet.frozenRows,
            frozenCols = baseSheet.frozenCols,
        )

        if (activeFormulas.isNotEmpty()) {
            evaluateSheetFormulas(sheet, sheetIndex, activeFormulas, cacheMap)
        }
        replaceSheet(sheetIndex, sheet)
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
        val stylesForSheet = parsed.cellStyles[sheetIndex]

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

        for ((k, _) in formulaMap) {
            val r = XlsxSheetPatcher.keyRow(k)
            val c = XlsxSheetPatcher.keyCol(k)
            val ast = parseAst(k)
            if (ast == null) {
                // Unsupported formula: omit stale <v> on save so Excel recalculates on open.
                cacheOut[k] = null
                continue
            }
            val styleIdx = stylesForSheet[k] ?: 0
            val style = parsed.styles.getOrNull(styleIdx) ?: CellStyle.DEFAULT
            val fmt = parsed.xfFormats.getOrNull(styleIdx)
            val v = valueOf(r, c)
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
            cacheOut[k] = cached
            val rowObj = sheet.rows.getOrNull(r) ?: continue
            val idx = rowObj.columns.binarySearch(c)
            if (idx >= 0) rowObj.cells[idx] = cell
        }
    }

    private fun replaceSheet(sheetIndex: Int, sheet: Sheet) {
        val next = document.sheets.toMutableList()
        next[sheetIndex] = sheet
        document = Workbook(OfficeFormat.XLSX, next, document.activeSheet)
    }

    override fun writeTo(target: File) {
        val patches = HashMap<String, SheetPatch>()
        for (i in 0 until sheetCount) {
            if (edits[i].isEmpty()) continue
            val part = parsed.sheetParts[i]
            val cellValues = HashMap<Long, XlsxCellValue>(edits[i].size * 2)
            for ((k, raw) in edits[i]) {
                val classified = classifyInput(raw)
                cellValues[k] = if (classified is XlsxCellValue.Formula) {
                    XlsxCellValue.Formula(classified.expr, formulaCaches[i][k])
                } else {
                    classified
                }
            }
            // Pass formulaCaches for all remaining unedited formulas on this sheet so stale <v> is updated/cleared.
            val uneditedCaches = HashMap<Long, CachedValue?>()
            for ((k, cv) in formulaCaches[i]) {
                if (k !in cellValues) uneditedCaches[k] = cv
            }
            patches[part] = SheetPatch(cellValues, uneditedCaches)
        }
        XlsxSheetPatcher.save(workingFile, target, parsed.mainPart, patches, streamThresholdBytes)
    }

    override fun close() {
        workingFile.delete()
    }

    companion object {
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
