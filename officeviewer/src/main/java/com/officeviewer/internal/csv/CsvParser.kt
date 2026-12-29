package com.officeviewer.internal.csv

import com.officeviewer.ReadProgress
import com.officeviewer.internal.CfFormula
import com.officeviewer.internal.NumberFormatter
import com.officeviewer.internal.SheetBuilder
import com.officeviewer.model.CellKind
import com.officeviewer.model.CellStyle
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.Sheet
import com.officeviewer.model.SheetCell
import com.officeviewer.model.Workbook
import java.io.File
import java.io.FilterInputStream
import java.io.InputStream
import java.io.InputStreamReader
import java.io.RandomAccessFile
import java.nio.ByteBuffer
import java.nio.charset.CharacterCodingException
import java.nio.charset.Charset
import java.nio.charset.CodingErrorAction
import java.text.Normalizer
import java.util.Calendar
import java.util.TimeZone
import kotlin.math.max
import kotlin.math.min

/** Formatting metadata preserved when saving an edited CSV/TSV file. */
internal class CsvMeta(
    val charset: Charset,
    val bom: ByteArray,
    val separator: Char,
    val sepDirectiveLine: String?,
    val lineEnding: String,
    val trailingNewline: Boolean,
    val format: OfficeFormat,
)

/** Parsed workbook plus metadata needed only when editing a CSV/TSV file. */
internal class CsvParseResult(
    val workbook: Workbook,
    val meta: CsvMeta,
    /** Raw text for cells whose displayed [SheetCell.text] differs from the source (formulas, lowercase booleans). */
    val rawOverrides: HashMap<Long, String>,
)

/**
 * Reads comma-, semicolon- or tab-separated text into a one-sheet [Workbook], as Excel opens it.
 * Quoted fields may hold separators, doubled quotes and line breaks. The encoding is UTF-8 or
 * UTF-16 when the text says so (a byte order mark, or valid UTF-8), else Windows-1258 (Vietnamese).
 */
internal class CsvParser(
    private val file: File,
    /** The sheet's name, as Excel names it after the file. */
    private val sheetName: String,
    /** The separator, when the file's type names it (TSV); null to detect it. */
    private val separator: Char?,
    private val progress: ReadProgress?,
) {
    fun parse(): Workbook = parseInternal(captureMeta = false).workbook

    fun parseEditable(): CsvParseResult = parseInternal(captureMeta = true)

    private fun parseInternal(captureMeta: Boolean): CsvParseResult {
        val size = file.length()
        val head = ByteArray(min(size, HEAD_BYTES.toLong()).toInt())
        file.inputStream().use { input ->
            var n = 0
            while (n < head.size) {
                val r = input.read(head, n, head.size - n)
                if (r < 0) break
                n += r
            }
        }
        val (charset, bom) = encoding(head, head.size.toLong() == size)
        val headText = String(head, bom, head.size - bom, charset)
        var skipFirstLine = false
        val sep = separator ?: directive(headText)?.also { skipFirstLine = true } ?: detectSeparator(headText)
        val format = if (sep == '\t') OfficeFormat.TSV else OfficeFormat.CSV
        // Windows-1258 writes most Vietnamese letters as a base letter and a combining tone mark.
        val normalize = charset.name().equals("windows-1258", ignoreCase = true)
        val rawOverrides = if (captureMeta) HashMap<Long, String>() else null

        val b = SheetBuilder(sheetName.take(31).ifBlank { "Sheet1" })
        val widths = FloatArray(MAX_WIDTH_COLS)
        var widthsDone = false
        fun applyWidths() {
            widthsDone = true
            for (c in widths.indices) {
                if (widths[c] > 0f) b.setColumnWidth(c, SheetBuilder.charsToPt(min(MAX_CHARS, max(DEFAULT_CHARS, widths[c] + PADDING_CHARS + 0.5f))), false)
            }
        }
        val preview = size >= PREVIEW_BYTES && progress != null
        val formulas = ArrayList<Triple<Int, Int, String>>()

        val counting = CountingStream(file.inputStream())
        counting.skip(bom.toLong())
        var lastReported = -1
        fun report() {
            val p = progress ?: return
            val pct = if (size > 0) (counting.count * 100 / size).toInt() else 100
            if (pct != lastReported) {
                lastReported = pct
                p.onProgress(pct / 100f)
            }
        }

        val decoder = charset.newDecoder()
            .onMalformedInput(CodingErrorAction.REPLACE)
            .onUnmappableCharacter(CodingErrorAction.REPLACE)
        InputStreamReader(counting, decoder).use { reader ->
            val buf = CharArray(BUFFER_CHARS)
            val field = StringBuilder()
            var row = 0
            var col = 0
            var quoted = false // inside a quoted part of a field
            var quoteSeen = false // a quote inside a quoted part: doubled, or the end of the part
            var wasQuoted = false
            var afterCr = false
            var skipping = skipFirstLine
            var rowLines = 1 // most lines of a cell in this row

            fun endField() {
                if (!skipping && field.isNotEmpty()) {
                    var text = if (field.length > MAX_CELL_CHARS) field.substring(0, MAX_CELL_CHARS) else field.toString()
                    if (normalize) text = Normalizer.normalize(text, Normalizer.Form.NFC)
                    if ('\r' in text) text = text.replace("\r\n", "\n").replace('\r', '\n')
                    if (text.length > 1 && text[0] == '=') {
                        formulas.add(Triple(row, col, text))
                        rawOverrides?.put(cellKey(row, col), text)
                    }
                    val built = cell(text)
                    if (rawOverrides != null && built.text != text) rawOverrides[cellKey(row, col)] = text
                    b.addCell(row, col, built)
                    // A row grows to show every line of its cells, as Excel does when it opens the file.
                    val lines = 1 + text.count { it == '\n' }
                    if (lines > rowLines) {
                        rowLines = lines
                        b.setRowHeight(row, min(MAX_ROW_PT, lines * LINE_PT), false)
                    }
                    if (row < WIDTH_ROWS && col < MAX_WIDTH_COLS) widths[col] = max(widths[col], longestLine(text).toFloat())
                }
                field.setLength(0)
                wasQuoted = false
                col++
            }

            fun endRow() {
                endField()
                if (skipping) {
                    skipping = false
                } else {
                    row++
                    if (row == WIDTH_ROWS && !widthsDone) applyWidths()
                    if (preview && row == PREVIEW_ROWS) {
                        if (!widthsDone) applyWidths()
                        progress?.onPreview(Workbook(format, listOf(b.build())))
                    }
                    if (row % 1024 == 0) report()
                }
                col = 0
                rowLines = 1
            }

            read@ while (true) {
                val n = reader.read(buf)
                if (n < 0) break
                for (i in 0 until n) {
                    val c = buf[i]
                    if (quoted) {
                        if (!quoteSeen) {
                            if (c == '"') quoteSeen = true else field.append(c)
                            continue
                        }
                        quoteSeen = false
                        if (c == '"') {
                            field.append('"')
                            continue
                        }
                        quoted = false // the quoted part ended; this character is read as usual
                    }
                    if (afterCr) {
                        afterCr = false
                        if (c == '\n') continue
                    }
                    when (c) {
                        sep -> endField()
                        '\n' -> endRow()
                        '\r' -> {
                            endRow()
                            afterCr = true
                        }
                        '"' -> if (field.isEmpty() && !wasQuoted) {
                            quoted = true
                            wasQuoted = true
                        } else {
                            field.append(c)
                        }
                        else -> field.append(c)
                    }
                }
                if (row >= SheetBuilder.MAX_ROWS) break@read
            }
            // The last line needs no line break.
            if (field.isNotEmpty() || col > 0 || wasQuoted) endRow()
        }
        if (!widthsDone) applyWidths()
        val sheet = b.build()
        if (formulas.isNotEmpty()) evaluateFormulas(sheet, formulas, decimalComma = sep == ';')
        progress?.onProgress(1f)
        val book = Workbook(format, listOf(sheet))
        val meta = if (captureMeta) {
            CsvMeta(
                charset = charset,
                bom = head.copyOf(bom),
                separator = sep,
                sepDirectiveLine = if (skipFirstLine) headText.substringBefore('\n').trimEnd('\r') else null,
                lineEnding = detectLineEnding(headText),
                trailingNewline = hasTrailingNewline(file, size, charset),
                format = format,
            )
        } else {
            CsvMeta(charset, ByteArray(0), sep, null, "\n", false, format)
        }
        return CsvParseResult(book, meta, rawOverrides ?: HashMap())
    }

    private fun detectLineEnding(text: String): String {
        for (i in text.indices) {
            if (text[i] == '\n') return if (i > 0 && text[i - 1] == '\r') "\r\n" else "\n"
            if (text[i] == '\r') return if (i + 1 < text.length && text[i + 1] == '\n') "\r\n" else "\n"
        }
        return "\n"
    }

    private fun hasTrailingNewline(file: File, size: Long, charset: Charset): Boolean {
        if (size <= 0L) return false
        val tailLen = min(4L, size).toInt()
        val tail = ByteArray(tailLen)
        try {
            RandomAccessFile(file, "r").use { raf ->
                raf.seek(size - tailLen)
                raf.readFully(tail)
            }
        } catch (_: Exception) {
            return false
        }
        val s = String(tail, charset)
        return s.endsWith('\n') || s.endsWith('\r')
    }

    /** The encoding and the length of its byte order mark. [whole] says [head] is the whole file. */
    private fun encoding(head: ByteArray, whole: Boolean): Pair<Charset, Int> {
        fun starts(vararg b: Int) = head.size >= b.size && b.indices.all { head[it].toInt() and 0xFF == b[it] }
        return when {
            starts(0xEF, 0xBB, 0xBF) -> Charsets.UTF_8 to 3
            starts(0xFF, 0xFE) -> Charsets.UTF_16LE to 2
            starts(0xFE, 0xFF) -> Charsets.UTF_16BE to 2
            isUtf8(head, whole) -> Charsets.UTF_8 to 0
            else -> windows1258() to 0
        }
    }

    private fun isUtf8(head: ByteArray, whole: Boolean): Boolean {
        // The head may end in the middle of a character: allow up to 3 bytes cut off.
        val cuts = if (whole) 0..0 else 0..min(3, head.size)
        return cuts.any { cut ->
            try {
                Charsets.UTF_8.newDecoder()
                    .onMalformedInput(CodingErrorAction.REPORT)
                    .onUnmappableCharacter(CodingErrorAction.REPORT)
                    .decode(ByteBuffer.wrap(head, 0, head.size - cut))
                true
            } catch (e: CharacterCodingException) {
                false
            }
        }
    }

    private fun windows1258(): Charset = try {
        Charset.forName("windows-1258")
    } catch (e: Exception) {
        Charsets.ISO_8859_1
    }

    private class CountingStream(input: InputStream) : FilterInputStream(input) {
        var count = 0L
            private set

        override fun read(): Int = super.read().also { if (it >= 0) count++ }

        override fun read(b: ByteArray, off: Int, len: Int): Int = super.read(b, off, len).also { if (it > 0) count += it }

        override fun skip(n: Long): Long = super.skip(n).also { count += it }
    }

    companion object {
        private const val HEAD_BYTES = 64 * 1024
        private const val BUFFER_CHARS = 64 * 1024
        private const val MAX_CELL_CHARS = 32_767
        /** Column widths fit the text of the first rows, up to [MAX_CHARS] characters. */
        private const val WIDTH_ROWS = 2000
        private const val MAX_WIDTH_COLS = 1024
        internal const val MAX_CHARS = 60f
        /** Excel's default column, 8.43 characters, as stored with its padding. */
        internal const val DEFAULT_CHARS = 9.14f
        internal const val PADDING_CHARS = 0.71f
        /** Height of one line of 11pt text, Excel's default row; rows stop growing at Excel's largest. */
        internal const val LINE_PT = 15f
        internal const val MAX_ROW_PT = 409f
        /** A file this large is shown after its first [PREVIEW_ROWS] rows are read. */
        private const val PREVIEW_BYTES = 2L * 1024 * 1024
        private const val PREVIEW_ROWS = 200

        private val PLAIN = CellStyle()
        private val WRAP = CellStyle(wrap = true)

        private val CANDIDATES = charArrayOf(',', ';', '\t')

        /** Excel's "sep=;" first line, which names the separator. */
        fun directive(text: String): Char? {
            val first = text.substringBefore('\n').trimEnd('\r')
            return if (first.length == 5 && first.startsWith("sep=", ignoreCase = true)) first[4] else null
        }

        /**
         * The separator that splits the first lines most evenly into more than one field: among
         * `,`, `;` and tab, the one found the same number of times on the most lines.
         */
        fun detectSeparator(text: String): Char {
            val lines = splitLines(text, 50)
            var best = ','
            var bestScore = -1.0
            for (c in CANDIDATES) {
                val counts = lines.map { line -> countOutsideQuotes(line, c) }.filter { it > 0 }
                if (counts.isEmpty()) continue
                val common = counts.groupingBy { it }.eachCount().maxByOrNull { it.value } ?: continue
                // Lines that agree count most; more fields break ties.
                val score = common.value.toDouble() / lines.size * 1000 + common.key
                if (score > bestScore) {
                    bestScore = score
                    best = c
                }
            }
            return best
        }

        /** Up to [max] non-blank lines; a line break inside quotes does not end a line. */
        private fun splitLines(text: String, max: Int): List<String> {
            val out = ArrayList<String>()
            var quoted = false
            var start = 0
            for (i in text.indices) {
                val c = text[i]
                if (c == '"') quoted = !quoted
                if (!quoted && c == '\n') {
                    out.add(text.substring(start, i).trimEnd('\r'))
                    start = i + 1
                    if (out.size == max) break
                }
            }
            // The rest may be cut off by the end of the head; use it only when there is nothing else.
            if (out.isEmpty() && start < text.length) out.add(text.substring(start))
            return out.filter { it.isNotBlank() }
        }

        private fun countOutsideQuotes(line: String, sep: Char): Int {
            var quoted = false
            var n = 0
            for (c in line) {
                if (c == '"') quoted = !quoted else if (c == sep && !quoted) n++
            }
            return n
        }

        /**
         * Whether Excel would read [t] as a number, a date or a time, and so right-align it: "-12",
         * "1.234,5", ".5", "1e-3", "12%", "17/12/2026", "2026-12-17 08:30", "8:30:15".
         * Scanned by hand: a regular expression for each of a million cells is slow on Android.
         */
        fun looksLikeNumber(t: String): Boolean {
            val c = t[0]
            if (!(c.isDigit() || c == '+' || c == '-' || c == '.' || c == ',')) return false
            return isNumber(t) || isDateTime(t)
        }

        /** The end of the run of ASCII digits from [from]. */
        private fun digits(t: String, from: Int, end: Int = t.length): Int {
            var i = from
            while (i < end && t[i] in '0'..'9') i++
            return i
        }

        private fun isNumber(t: String): Boolean {
            var end = t.length
            if (t[end - 1] == '%') end--
            var i = if (t[0] == '+' || t[0] == '-') 1 else 0
            if (i >= end) return false
            // Digit groups split by single dots or commas; ".5" may start with one.
            var groups = 0
            var leadingSep = false
            if (t[i] == '.' || t[i] == ',') {
                leadingSep = true
                i++
            }
            while (true) {
                val j = digits(t, i, end)
                if (j == i) return false
                groups++
                i = j
                if (i < end && (t[i] == '.' || t[i] == ',') && !leadingSep) {
                    i++
                    continue
                }
                break
            }
            if (i == end) return true
            // An exponent: e or E, a sign, digits.
            if (t[i] != 'e' && t[i] != 'E') return false
            i++
            if (i < end && (t[i] == '+' || t[i] == '-')) i++
            val j = digits(t, i, end)
            return j > i && j == end
        }

        private fun isDateTime(t: String): Boolean {
            val n = t.length
            fun time(from: Int): Boolean {
                var i = digits(t, from)
                if (i - from !in 1..2 || i >= n || t[i] != ':') return false
                val m = digits(t, i + 1)
                if (m - i - 1 != 2) return false
                i = m
                if (i == n) return true
                if (t[i] != ':') return false
                val sec = digits(t, i + 1)
                return sec - i - 1 == 2 && sec == n
            }
            if (time(0)) return true
            var i = digits(t, 0)
            if (i - 0 !in 1..4 || i >= n || t[i] !in "-/.") return false
            val sep = t[i]
            val m = digits(t, i + 1)
            if (m - i - 1 !in 1..2 || m >= n || t[m] != sep) return false
            i = digits(t, m + 1)
            if (i - m - 1 !in 1..4) return false
            if (i == n) return true
            return t[i] == ' ' && time(i + 1)
        }

        internal fun longestLine(s: String): Int {
            var best = 0
            var cur = 0
            for (c in s) {
                if (c == '\n') {
                    best = max(best, cur)
                    cur = 0
                } else {
                    cur++
                }
            }
            return max(best, cur)
        }

        private const val DAY_MS = 86_400_000L

        /** 1899-12-30 UTC: day 0 of Excel's 1900 serial calendar. */
        private val EXCEL_EPOCH: Long = Calendar.getInstance(TimeZone.getTimeZone("UTC")).apply {
            clear()
            set(1899, Calendar.DECEMBER, 30)
        }.timeInMillis

        internal fun cellKey(r: Int, c: Int): Long = (r.toLong() shl 20) or (c.toLong() and 0xFFFFFL)

        internal fun cell(text: String): SheetCell {
            val t = text.trim()
            val kind = when {
                t.isEmpty() -> CellKind.TEXT
                t.equals("TRUE", ignoreCase = true) || t.equals("FALSE", ignoreCase = true) -> CellKind.BOOLEAN
                looksLikeNumber(t) -> CellKind.NUMBER
                else -> CellKind.TEXT
            }
            val shown = if (kind == CellKind.BOOLEAN) t.uppercase() else text
            return SheetCell(shown, kind, if ('\n' in text) WRAP else PLAIN, general = kind == CellKind.NUMBER)
        }

        /** Evaluates cells starting with '=' using [CfFormula]; unsupported formulas stay as raw text. */
        internal fun evaluateFormulas(sheet: Sheet, formulas: List<Triple<Int, Int, String>>, decimalComma: Boolean) {
            val formulaMap = HashMap<Long, String>(formulas.size)
            for ((r, c, expr) in formulas) formulaMap[cellKey(r, c)] = expr
            val parsed = HashMap<Long, CfFormula?>(formulas.size)
            val cache = HashMap<Long, Any?>(formulas.size)
            val visiting = HashSet<Long>()
            val today = todaySerial()

            fun parseFormula(key: Long): CfFormula? = parsed.getOrPut(key) {
                try {
                    CfFormula.parse(formulaMap[key]!!)
                } catch (_: CfFormula.Unsupported) {
                    null
                }
            }

            fun valueOf(r: Int, c: Int): Any? {
                val key = cellKey(r, c)
                if (key in formulaMap) {
                    if (key in cache) return cache[key]
                    val f = parseFormula(key) ?: return formulaMap[key]
                    if (!visiting.add(key)) return CfFormula.CfError
                    val v = f.eval(CfFormula.Context(0, 0, r, c, today, ::valueOf))
                    visiting.remove(key)
                    cache[key] = v
                    return v
                }
                val cell = sheet.cell(r, c) ?: return null
                return when (cell.kind) {
                    CellKind.BOOLEAN -> cell.text == "TRUE"
                    CellKind.NUMBER -> parseNumericOrDate(cell.text, decimalComma) ?: cell.text
                    CellKind.ERROR -> CfFormula.CfError
                    CellKind.EMPTY -> null
                    CellKind.TEXT -> cell.text
                }
            }

            for ((r, c, _) in formulas) {
                val key = cellKey(r, c)
                if (parseFormula(key) == null) continue
                val out = when (val v = valueOf(r, c)) {
                    null -> SheetCell("0", CellKind.NUMBER, PLAIN, number = 0.0, general = true)
                    is Double -> if (v.isNaN() || v.isInfinite()) {
                        SheetCell("#NUM!", CellKind.ERROR, PLAIN)
                    } else {
                        SheetCell(NumberFormatter.format(v, "General").text, CellKind.NUMBER, PLAIN, number = v, general = true)
                    }
                    is Boolean -> SheetCell(if (v) "TRUE" else "FALSE", CellKind.BOOLEAN, PLAIN)
                    is String -> SheetCell(v, CellKind.TEXT, if ('\n' in v) WRAP else PLAIN)
                    CfFormula.CfError -> SheetCell("#VALUE!", CellKind.ERROR, PLAIN)
                    else -> SheetCell(v.toString(), CellKind.TEXT, PLAIN)
                }
                val rowObj = sheet.rows.getOrNull(r) ?: continue
                val idx = rowObj.columns.binarySearch(c)
                if (idx >= 0) rowObj.cells[idx] = out
                if (c < sheet.columnWidthsPt.size) {
                    val need = SheetBuilder.charsToPt(min(MAX_CHARS, max(DEFAULT_CHARS, longestLine(out.text) + PADDING_CHARS + 0.5f)))
                    if (need > sheet.columnWidthsPt[c]) sheet.columnWidthsPt[c] = need
                }
                if (r < sheet.rowHeightsPt.size && '\n' in out.text) {
                    val h = min(MAX_ROW_PT, (1 + out.text.count { it == '\n' }) * LINE_PT)
                    if (h > sheet.rowHeightsPt[r]) sheet.rowHeightsPt[r] = h
                }
            }
        }

        private fun todaySerial(): Double {
            val now = Calendar.getInstance()
            val utc = Calendar.getInstance(TimeZone.getTimeZone("UTC")).apply {
                clear()
                set(now.get(Calendar.YEAR), now.get(Calendar.MONTH), now.get(Calendar.DAY_OF_MONTH))
            }
            return ((utc.timeInMillis - EXCEL_EPOCH) / DAY_MS).toDouble()
        }

        /** Parses a CSV number, percentage, date or time into an Excel numeric/serial value, or null. */
        internal fun parseNumericOrDate(raw: String, decimalComma: Boolean): Double? {
            val t = raw.trim()
            if (t.isEmpty()) return null
            if (isNumber(t)) return parseNumberValue(t, decimalComma)
            if (isDateTime(t)) return parseDateTimeValue(t)
            return null
        }

        private fun parseNumberValue(t: String, decimalComma: Boolean): Double? {
            val pct = t.endsWith('%')
            val body = if (pct) t.substring(0, t.length - 1) else t
            val expIdx = body.indexOfFirst { it == 'e' || it == 'E' }
            val mantissa = if (expIdx >= 0) body.substring(0, expIdx) else body
            val expPart = if (expIdx >= 0) body.substring(expIdx) else ""
            val dots = mantissa.count { it == '.' }
            val commas = mantissa.count { it == ',' }
            val normalized = when {
                dots == 0 && commas == 0 -> mantissa
                dots > 0 && commas > 0 -> {
                    val lastDot = mantissa.lastIndexOf('.')
                    val lastComma = mantissa.lastIndexOf(',')
                    if (lastComma > lastDot) mantissa.replace(".", "").replace(',', '.')
                    else mantissa.replace(",", "")
                }
                commas > 1 -> mantissa.replace(",", "")
                dots > 1 -> mantissa.replace(".", "")
                commas == 1 -> {
                    val idx = mantissa.indexOf(',')
                    val left = mantissa.substring(0, idx).trimStart('+', '-')
                    val right = mantissa.substring(idx + 1)
                    val isThousands = !decimalComma && right.length == 3 && left.length in 1..3 && left != "0"
                    if (isThousands) mantissa.replace(",", "") else mantissa.replace(',', '.')
                }
                else -> { // dots == 1
                    val idx = mantissa.indexOf('.')
                    val left = mantissa.substring(0, idx).trimStart('+', '-')
                    val right = mantissa.substring(idx + 1)
                    val isThousands = decimalComma && right.length == 3 && left.length in 1..3 && left != "0"
                    if (isThousands) mantissa.replace(".", "") else mantissa
                }
            }
            val v = NumberFormatter.parseNumber(normalized + expPart) ?: return null
            return if (pct) v / 100.0 else v
        }

        private fun parseDateTimeValue(t: String): Double? {
            fun parseTime(s: String): Double? {
                val p = s.split(':')
                if (p.size !in 2..3) return null
                val h = p[0].toIntOrNull() ?: return null
                val m = p[1].toIntOrNull() ?: return null
                val sec = if (p.size == 3) p[2].toIntOrNull() ?: return null else 0
                if (h !in 0..23 || m !in 0..59 || sec !in 0..59) return null
                return (h * 3600 + m * 60 + sec) / 86400.0
            }
            if (':' in t && ' ' !in t) return parseTime(t)
            val space = t.indexOf(' ')
            val datePart = if (space >= 0) t.substring(0, space) else t
            val timeFrac = if (space >= 0) parseTime(t.substring(space + 1)) ?: return null else 0.0
            val sep = datePart.firstOrNull { it in "-/." } ?: return null
            val parts = datePart.split(sep)
            if (parts.size != 3) return null
            val a = parts[0].toIntOrNull() ?: return null
            val b = parts[1].toIntOrNull() ?: return null
            val c = parts[2].toIntOrNull() ?: return null
            val year: Int
            val month: Int
            val day: Int
            if (parts[0].length == 4) {
                year = a; month = b; day = c
            } else {
                year = if (parts[2].length == 2) (if (c < 30) 2000 + c else 1900 + c) else c
                if (a > 12) {
                    day = a; month = b
                } else if (b > 12) {
                    month = a; day = b
                } else {
                    day = a; month = b
                }
            }
            if (year !in 1900..9999 || month !in 1..12 || day !in 1..31) return null
            val utc = Calendar.getInstance(TimeZone.getTimeZone("UTC")).apply {
                isLenient = false
                clear()
                set(year, month - 1, day)
            }
            val millis = try {
                utc.timeInMillis
            } catch (_: Exception) {
                return null
            }
            return ((millis - EXCEL_EPOCH) / DAY_MS).toDouble() + timeFrac
        }
    }
}
