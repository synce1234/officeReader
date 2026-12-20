package com.officeviewer.internal.csv

import com.officeviewer.internal.SheetBuilder
import com.officeviewer.internal.edit.EditCommand
import com.officeviewer.internal.edit.SheetEditSession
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
import kotlin.math.max
import kotlin.math.min

/**
 * Sparse-overlay editing session for CSV and TSV files.
 *
 * Keeps [baseSheet] immutable and stores only edited cells in [edits], rebuilding a fresh
 * [Workbook] snapshot with recalculated formulas on each change. Serialization preserves the
 * original charset (upgrading Windows-1258 to UTF-8 if needed), BOM, separator, `sep=` line,
 * line ending, and RFC 4180 quoting.
 */
internal class CsvEditSession(
    private val baseSheet: Sheet,
    val meta: CsvMeta,
    private val baseRawOverrides: Map<Long, String>,
    private val workingFile: File? = null,
) : SheetEditSession {

    override val format: OfficeFormat get() = meta.format

    override val suggestedMimeType: String
        get() = if (meta.format == OfficeFormat.TSV) "text/tab-separated-values" else "text/csv"

    override var document: Workbook = Workbook(meta.format, listOf(baseSheet))
        private set

    /** Sparse map of `(row, col)` key -> raw edited text (`""` means cleared). */
    private val edits = HashMap<Long, String>()

    private fun baseRaw(row: Int, col: Int): String {
        val k = CsvParser.cellKey(row, col)
        return baseRawOverrides[k] ?: baseSheet.cell(row, col)?.text ?: ""
    }

    override fun rawCell(sheetIndex: Int, row: Int, col: Int): String {
        if (sheetIndex != 0 || row < 0 || col < 0) return ""
        val k = CsvParser.cellKey(row, col)
        return edits[k] ?: baseRaw(row, col)
    }

    override fun setCell(sheetIndex: Int, row: Int, col: Int, raw: String): EditCommand? {
        if (sheetIndex != 0 || row < 0 || col < 0) return null
        val clean = if ('\r' in raw) raw.replace("\r\n", "\n").replace('\r', '\n') else raw
        val old = rawCell(0, row, col)
        if (old == clean) return null
        val cmd = object : EditCommand {
            override fun undo() {
                putRaw(row, col, old)
                rebuildDocument()
            }

            override fun redo() {
                putRaw(row, col, clean)
                rebuildDocument()
            }
        }
        cmd.redo()
        return cmd
    }

    private fun putRaw(row: Int, col: Int, raw: String) {
        val k = CsvParser.cellKey(row, col)
        if (raw == baseRaw(row, col)) edits.remove(k) else edits[k] = raw
    }

    private fun rebuildDocument() {
        var maxRow = baseSheet.rowCount - 1
        var maxCol = baseSheet.colCount - 1
        val editsByRow = HashMap<Int, ArrayList<Pair<Int, String>>>()
        for ((k, raw) in edits) {
            val r = (k ushr 20).toInt()
            val c = (k and 0xFFFFFL).toInt()
            editsByRow.getOrPut(r) { ArrayList() }.add(c to raw)
            if (raw.isNotEmpty()) {
                if (r > maxRow) maxRow = r
                if (c > maxCol) maxCol = c
            }
        }
        val rowCount = max(0, maxRow + 1)
        val colCount = max(0, maxCol + 1)
        val rows = baseSheet.rows.copyOf(rowCount)
        val defaultColPt = SheetBuilder.charsToPt(CsvParser.DEFAULT_CHARS)
        val colWidths = FloatArray(colCount) { c ->
            if (c < baseSheet.columnWidthsPt.size) baseSheet.columnWidthsPt[c] else defaultColPt
        }
        val rowHeights = FloatArray(rowCount) { r ->
            if (r < baseSheet.rowHeightsPt.size) baseSheet.rowHeightsPt[r] else CsvParser.LINE_PT
        }

        // Apply sparse cell edits to fresh SheetRow instances without mutating baseSheet.
        for ((r, rowEdits) in editsByRow) {
            if (r >= rowCount) continue
            val map = sortedRowMap(baseSheet.rows.getOrNull(r))
            for ((c, raw) in rowEdits) {
                if (raw.isEmpty()) {
                    map.remove(c)
                } else {
                    val cell = CsvParser.cell(raw)
                    map[c] = cell
                    if (c < colWidths.size) {
                        val need = SheetBuilder.charsToPt(
                            min(CsvParser.MAX_CHARS, max(CsvParser.DEFAULT_CHARS, CsvParser.longestLine(cell.text) + CsvParser.PADDING_CHARS + 0.5f)),
                        )
                        if (need > colWidths[c]) colWidths[c] = need
                    }
                    if ('\n' in cell.text) {
                        val h = min(CsvParser.MAX_ROW_PT, (1 + cell.text.count { it == '\n' }) * CsvParser.LINE_PT)
                        if (h > rowHeights[r]) rowHeights[r] = h
                    }
                }
            }
            rows[r] = buildRow(map)
        }

        // Collect all active formulas (original unedited formulas + edited formulas).
        val formulas = ArrayList<Triple<Int, Int, String>>()
        for ((k, raw) in baseRawOverrides) {
            if (k !in edits && raw.length > 1 && raw[0] == '=') {
                val r = (k ushr 20).toInt()
                val c = (k and 0xFFFFFL).toInt()
                if (r < rowCount) formulas.add(Triple(r, c, raw))
            }
        }
        for ((k, raw) in edits) {
            if (raw.length > 1 && raw[0] == '=') {
                val r = (k ushr 20).toInt()
                val c = (k and 0xFFFFFL).toInt()
                if (r < rowCount) formulas.add(Triple(r, c, raw))
            }
        }

        // Clone any unedited row that contains a formula so evaluateFormulas never mutates baseSheet.
        for ((r, _, _) in formulas) {
            if (r !in editsByRow) {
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
        )
        if (formulas.isNotEmpty()) {
            CsvParser.evaluateFormulas(sheet, formulas, decimalComma = meta.separator == ';')
        }
        document = Workbook(meta.format, listOf(sheet))
    }

    override fun writeTo(target: File) {
        val editsByRow = HashMap<Int, HashMap<Int, String>>()
        var maxNonEmptyEditedRow = -1
        for ((k, raw) in edits) {
            val r = (k ushr 20).toInt()
            val c = (k and 0xFFFFFL).toInt()
            editsByRow.getOrPut(r) { HashMap() }[c] = raw
            if (raw.isNotEmpty() && r > maxNonEmptyEditedRow) maxNonEmptyEditedRow = r
        }
        val writeRows = max(baseSheet.rowCount, maxNonEmptyEditedRow + 1)

        val win1258 = meta.charset.name().equals("windows-1258", ignoreCase = true)
        val (outCharset, outBom) = chooseCharset(writeRows, editsByRow, win1258)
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
                for (r in 0 until writeRows) {
                    val lastCol = lastNonEmptyCol(r, editsByRow[r])
                    for (c in 0..lastCol) {
                        if (c > 0) {
                            w.write(meta.separator.code)
                            wroteAny = true
                        }
                        val raw = rawCell(0, r, c)
                        if (raw.isNotEmpty()) {
                            val prepared = if (useWin1258) toWindows1258(raw) else raw
                            writeField(w, prepared, r, c)
                            wroteAny = true
                        }
                    }
                    if (r < writeRows - 1 || meta.trailingNewline) {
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
        writeRows: Int,
        editsByRow: Map<Int, Map<Int, String>>,
        isWin1258: Boolean,
    ): Pair<Charset, ByteArray> {
        if (meta.charset == Charsets.UTF_8 || meta.charset == Charsets.UTF_16LE || meta.charset == Charsets.UTF_16BE) {
            return meta.charset to meta.bom
        }
        val enc = meta.charset.newEncoder()
        for (r in 0 until writeRows) {
            val lastCol = lastNonEmptyCol(r, editsByRow[r])
            for (c in 0..lastCol) {
                val raw = rawCell(0, r, c)
                if (raw.isEmpty()) continue
                val candidate = if (isWin1258) toWindows1258(raw) else raw
                if (!canEncodeAll(enc, candidate)) {
                    // Upgrade to UTF-8 so characters outside Windows-1258 / ISO-8859-1 are never lost.
                    return Charsets.UTF_8 to ByteArray(0)
                }
            }
        }
        return meta.charset to meta.bom
    }

    private fun lastNonEmptyCol(row: Int, rowEdits: Map<Int, String>?): Int {
        var last = -1
        val baseRow = baseSheet.rows.getOrNull(row)
        if (baseRow != null) {
            for (i in baseRow.columns.lastIndex downTo 0) {
                val c = baseRow.columns[i]
                if (rowEdits != null && c in rowEdits) {
                    if (rowEdits[c]!!.isNotEmpty()) {
                        last = c
                        break
                    }
                } else {
                    last = c
                    break
                }
            }
        }
        if (rowEdits != null) {
            for ((c, raw) in rowEdits) {
                if (raw.isNotEmpty() && c > last) last = c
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

    companion object {
        private fun sortedRowMap(row: SheetRow?): java.util.TreeMap<Int, SheetCell> {
            val map = java.util.TreeMap<Int, SheetCell>()
            if (row != null) {
                for (i in row.columns.indices) map[row.columns[i]] = row.cells[i]
            }
            return map
        }

        private fun buildRow(map: java.util.TreeMap<Int, SheetCell>): SheetRow? {
            if (map.isEmpty()) return null
            val cols = IntArray(map.size)
            val cells = Array(map.size) { SheetCell("", com.officeviewer.model.CellKind.EMPTY, com.officeviewer.model.CellStyle.DEFAULT) }
            var i = 0
            for ((c, cell) in map) {
                cols[i] = c
                cells[i] = cell
                i++
            }
            return SheetRow(cols, cells)
        }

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
