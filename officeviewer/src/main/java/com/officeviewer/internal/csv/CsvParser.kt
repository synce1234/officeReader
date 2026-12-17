package com.officeviewer.internal.csv

import com.officeviewer.ReadProgress
import com.officeviewer.internal.SheetBuilder
import com.officeviewer.model.CellKind
import com.officeviewer.model.CellStyle
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.SheetCell
import com.officeviewer.model.Workbook
import java.io.File
import java.io.FilterInputStream
import java.io.InputStream
import java.io.InputStreamReader
import java.nio.ByteBuffer
import java.nio.charset.CharacterCodingException
import java.nio.charset.Charset
import java.nio.charset.CodingErrorAction
import java.text.Normalizer
import kotlin.math.max
import kotlin.math.min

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
    fun parse(): Workbook {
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
                    b.addCell(row, col, cell(text))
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
        progress?.onProgress(1f)
        return Workbook(format, listOf(b.build()))
    }

    private fun cell(text: String): SheetCell {
        val t = text.trim()
        val kind = when {
            t.isEmpty() -> CellKind.TEXT
            t.equals("TRUE", ignoreCase = true) || t.equals("FALSE", ignoreCase = true) -> CellKind.BOOLEAN
            looksLikeNumber(t) -> CellKind.NUMBER
            else -> CellKind.TEXT
        }
        val shown = if (kind == CellKind.BOOLEAN) t.uppercase() else text
        return SheetCell(shown, kind, if ('\n' in text) WRAP else PLAIN)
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
        private const val MAX_CHARS = 60f
        /** Excel's default column, 8.43 characters, as stored with its padding. */
        private const val DEFAULT_CHARS = 9.14f
        private const val PADDING_CHARS = 0.71f
        /** Height of one line of 11pt text, Excel's default row; rows stop growing at Excel's largest. */
        private const val LINE_PT = 15f
        private const val MAX_ROW_PT = 409f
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

        private fun longestLine(s: String): Int {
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
    }
}
