package com.officeviewer.internal.xls

import com.officeviewer.OfficeReadException
import com.officeviewer.internal.Colors
import com.officeviewer.internal.ColorResolver
import com.officeviewer.internal.CondFormat
import com.officeviewer.internal.NumberFormatter
import com.officeviewer.internal.SheetBuilder
import com.officeviewer.internal.Theme
import com.officeviewer.internal.chart.ChartCells
import com.officeviewer.internal.chart.ChartParser
import com.officeviewer.internal.chart.ChartParts
import com.officeviewer.internal.crypto.LegacyCipher
import com.officeviewer.internal.crypto.XorObfuscation
import com.officeviewer.internal.crypto.withExcelPassword
import com.officeviewer.internal.diagram.OfficeArt
import com.officeviewer.internal.diagram.SavedDiagram
import com.officeviewer.internal.doc.Blip
import com.officeviewer.internal.export.XlsxCell
import com.officeviewer.internal.export.XlsxColumns
import com.officeviewer.internal.export.XlsxContent
import com.officeviewer.internal.export.XlsxName
import com.officeviewer.internal.export.XlsxRow
import com.officeviewer.internal.export.XlsxSheetContent
import com.officeviewer.internal.ole.CompoundFile
import com.officeviewer.internal.ole.LE
import com.officeviewer.internal.withCharts
import com.officeviewer.internal.xlsx.XlsxChartCells
import com.officeviewer.internal.xlsx.XlsxParser
import com.officeviewer.internal.xlsx.XlsxSheetPatcher
import com.officeviewer.internal.xml.Xml
import com.officeviewer.model.BorderLine
import com.officeviewer.model.Borders
import com.officeviewer.model.CellHAlign
import com.officeviewer.model.CellKind
import com.officeviewer.model.CellRange
import com.officeviewer.model.CellStyle
import com.officeviewer.model.Chart
import com.officeviewer.model.Diagram
import com.officeviewer.model.ImageData
import com.officeviewer.model.LinkTarget
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.Sheet
import com.officeviewer.model.SheetCell
import com.officeviewer.model.SheetComment
import com.officeviewer.model.VAlign
import com.officeviewer.model.Workbook
import java.io.ByteArrayOutputStream
import java.nio.charset.Charset
import java.util.IdentityHashMap
import java.util.TreeMap

/** Parses Excel 97-2003 (BIFF8) workbooks. Of the drawings on sheets, only charts and SmartArt are read. */
internal class XlsParser(private val data: ByteArray, private val password: String? = null) : XlsChartBook {
    constructor(cf: CompoundFile, password: String? = null) : this(
        cf.stream("Workbook") ?: cf.stream("Book") ?: throw OfficeReadException("Missing Workbook stream"),
        password,
    )

    private class Record(val type: Int, val body: ByteArray, val bounds: IntArray)

    private class Xf(val font: Int, val fmt: Int, val raw: ByteArray)

    internal companion object {
        /** The kind of a stream of records that is a chart. */
        private const val CHART_STREAM = 0x0020

        /** Size of a chart sheet that does not say its own, in points. */
        private const val CHART_WIDTH = 640f
        private const val CHART_HEIGHT = 420f
        private const val EMU_PER_PT = 12700f

        private val STATES = listOf(null, "hidden", "veryHidden")

        /** The format of cells that have none of their own. */
        private const val DEFAULT_XF = 15

        private fun key(row: Int, col: Int) = XlsxSheetPatcher.cellKey(row, col)

        private val URL_MONIKER = byteArrayOf(
            0xE0.toByte(), 0xC9.toByte(), 0xEA.toByte(), 0x79, 0xF9.toByte(), 0xBA.toByte(), 0xCE.toByte(), 0x11,
            0x8C.toByte(), 0x82.toByte(), 0x00, 0xAA.toByte(), 0x00, 0x4B, 0xA9.toByte(), 0x0B,
        )
        private val FILE_MONIKER = byteArrayOf(0x03, 0x03, 0, 0, 0, 0, 0, 0, 0xC0.toByte(), 0, 0, 0, 0, 0, 0, 0x46)

        /**
         * An HLINK record: its cells and where they go. The address is a URL or file moniker or a
         * plain string, and the place in the workbook a location string; other monikers are skipped.
         */
        fun hyperlink(d: ByteArray): Pair<CellRange, LinkTarget>? {
            if (d.size < 32) return null
            val range = CellRange(LE.u16(d, 0), LE.u16(d, 4), LE.u16(d, 2), LE.u16(d, 6))
            val flags = LE.i32(d, 28)
            var o = 32
            fun string(): String {
                val n = LE.i32(d, o).coerceIn(0, (d.size - o - 4) / 2)
                o += 4
                return LE.utf16(d, o, n).also { o += n * 2 }.trimEnd('\u0000')
            }
            if (flags and 0x10 != 0) string() // display name
            if (flags and 0x80 != 0) string() // target frame
            var url: String? = null
            if (flags and 0x01 != 0) {
                if (flags and 0x100 != 0) {
                    url = string()
                } else {
                    val clsid = d.copyOfRange(o, minOf(o + 16, d.size))
                    o += 16
                    when {
                        clsid.contentEquals(URL_MONIKER) -> {
                            val len = LE.i32(d, o).coerceIn(0, d.size - o - 4)
                            url = LE.utf16z(d, o + 4, len / 2)
                            o += 4 + len
                        }
                        clsid.contentEquals(FILE_MONIKER) -> {
                            val up = LE.u16(d, o)
                            val ansiLen = LE.i32(d, o + 2).coerceIn(0, d.size - o - 6)
                            var path = String(d, o + 6, ansiLen, Charset.forName("windows-1252")).trimEnd('\u0000')
                            o += 6 + ansiLen + 2 + 2 + 20
                            val uniSize = LE.i32(d, o)
                            o += 4
                            if (uniSize > 0) {
                                val bytes = LE.i32(d, o).coerceIn(0, d.size - o - 6)
                                path = LE.utf16(d, o + 6, bytes / 2)
                                o += uniSize
                            }
                            url = "../".repeat(up) + path
                        }
                        // Another kind of moniker: its length is unknown, so nothing after it can be read.
                        else -> return null
                    }
                }
            }
            val location = if (flags and 0x08 != 0 && o + 4 <= d.size) string() else null
            val target = when {
                !url.isNullOrBlank() -> LinkTarget.Url(if (location.isNullOrBlank()) url else "$url#$location")
                !location.isNullOrBlank() -> LinkTarget.Cell(location)
                else -> return null
            }
            return range to target
        }
    }

    private class BoundSheet(val pos: Int, val name: String, val state: Int, val worksheet: Boolean, /** A chart that is a sheet of its own. */ val chart: Boolean)

    /** What a sheet holds beyond what is shown, for writing it in another format. */
    private class Extras {
        val cells = TreeMap<Int, TreeMap<Int, XlsxCell>>()
        val columns = ArrayList<XlsxColumns>()
        val rows = TreeMap<Int, XlsxRow>()
        var codeName: String? = null

        fun add(c: XlsxCell) {
            cells.getOrPut(c.row) { TreeMap() }[c.col] = c
        }
    }

    private val fonts = ArrayList<XlsFont>()
    private val formats = HashMap<Int, String>()
    private val xfs = ArrayList<Xf>()
    private val palette = Colors.PALETTE.copyOf()
    private var sst: List<String> = emptyList()
    override var date1904 = false
        private set
    private var activeTab = 0
    private val styleCache = HashMap<Int, CellStyle>()

    private val cp1252: Charset = try {
        Charset.forName("windows-1252")
    } catch (e: Exception) {
        Charsets.ISO_8859_1
    }

    /** Number formats by the look that comes with them, for charts. */
    private val cellFormats = IdentityHashMap<CellStyle, String?>()

    private val formulas = XlsFormulas(::unicodeString, wholeLines = true)

    fun parse(): Workbook {
        val all = boundSheets()
        formulas.sheets = all.map { s -> s.name.takeIf { s.worksheet } }
        val out = ArrayList<Sheet>()
        var active = 0
        all.forEachIndexed { index, s ->
            if (s.state != 0 || !s.worksheet && !s.chart) return@forEachIndexed
            val sheet = (if (s.chart) readChartSheet(s) else readSheet(s)) ?: return@forEachIndexed
            if (index == activeTab) active = out.size
            out.add(sheet)
        }
        if (out.isEmpty()) throw OfficeReadException("The workbook has no visible worksheets")
        return Workbook(OfficeFormat.XLS, withCharts(all, out).map { it.first }, active)
    }

    /** The workbook with its hidden sheets, formulas and number formats, to be written as XLSX. */
    fun content(): XlsxContent = content(dataOnly = false)

    /** The same to go with the macros of the file, which formulas can then use. */
    fun contentWithMacros(): XlsxContent {
        formulas.keepsMacros = true
        return content()
    }

    private var codeName: String? = null

    private fun codeName(d: ByteArray) = unicodeString(d, LE.u16(d, 0), 3)

    /** With [dataOnly] only the sheets of cells, without charts: what a chart kept elsewhere needs of its workbook. */
    fun content(dataOnly: Boolean): XlsxContent {
        val all = boundSheets()
        formulas.sheets = all.map { s -> s.name.takeIf { s.worksheet } }
        val chartSheets = all.filter { it.chart && !dataOnly }.mapNotNull { s -> readChartSheet(s)?.let { s to it } }.toMap()
        val kept = all.withIndex().filter { it.value.worksheet || it.value in chartSheets }
        // The data may be on a sheet that was hidden behind the chart.
        val showAll = dataOnly && kept.isNotEmpty() && kept.none { it.value.state == 0 }
        fun state(s: BoundSheet) = if (showAll) null else STATES.getOrNull(s.state)
        if (!showAll && kept.none { it.value.state == 0 }) throw OfficeReadException("The workbook has no visible worksheets")
        val read = kept.map { (_, s) ->
            chartSheets[s]?.let { return@map XlsxSheetContent(sheet = it, state = state(s)) }
            val extras = Extras()
            lateinit var builder: SheetBuilder
            val rules = ArrayList<CondFormat>()
            val sheet = readSheet(s, extras, drawings = !dataOnly) {
                builder = it
                rules.addAll(it.conditionalFormats)
                it.conditionalFormats.clear()
            }
            XlsxSheetContent(
                sheet = sheet,
                cells = extras.cells.values.flatMap { it.values },
                state = state(s),
                defaultColWidthPt = builder.defaultColWidthPt,
                defaultRowHeightPt = builder.defaultRowHeightPt,
                columns = extras.columns,
                rows = extras.rows,
                formats = rules,
                codeName = extras.codeName,
            )
        }
        val sheets = if (dataOnly) read else read.zip(withCharts(all, read.map { it.sheet })) { s, (sheet, charts) -> s.with(sheet, charts) }
        val places = kept.withIndex().associate { (place, s) -> s.index to place }
        return XlsxContent(
            sheets = sheets,
            active = places[activeTab]?.takeIf { sheets[it].state == null } ?: sheets.indexOfFirst { it.state == null },
            base = style(DEFAULT_XF),
            date1904 = date1904,
            names = formulas.names.mapNotNull { n ->
                val sheet = if (n.sheet < 0) -1 else places[n.sheet] ?: return@mapNotNull null
                val text = n.text?.takeUnless { it.startsWith("_xlfn") } ?: return@mapNotNull null
                XlsxName(text, sheet, n.formula ?: return@mapNotNull null, n.hidden)
            }.distinctBy { it.name.lowercase() to it.sheet },
            codeName = codeName,
        )
    }

    /** Reads the workbook's own records: styles, strings, names and where the sheets are. */
    private fun boundSheets(): List<BoundSheet> {
        if (LE.u16(data, 0) != 0x0809) throw OfficeReadException("Not an Excel workbook")
        if (LE.u16(data, 4) != 0x0600) throw OfficeReadException("Excel 95 and older files are not supported", reason = OfficeReadException.Reason.OLD_VERSION)

        val sheets = ArrayList<BoundSheet>()
        var pos = 0
        while (pos + 4 <= data.size) {
            val start = pos
            val (rec, next) = record(pos)
            pos = next
            val b = rec.body
            when (rec.type) {
                0x002F -> {
                    if (b.size < 6) throw OfficeReadException("Encryption header is too short", reason = OfficeReadException.Reason.DAMAGED)
                    if (LE.u16(b, 0) == 0) {
                        val xor = withExcelPassword(password) { XorObfuscation.open(key = LE.u16(b, 2), verifier = LE.u16(b, 4), it) }
                        decryptWorkbook(pos, xor::decodeXls)
                    } else {
                        val cipher = withExcelPassword(password) { LegacyCipher.open(b, 2, b.size - 2, it) }
                        decryptWorkbook(pos) { data, offset, length, _ -> cipher.decryptRecord(data, offset, length, 1024) }
                    }
                }
                0x0022 -> date1904 = LE.u16(b, 0) == 1
                0x003D -> activeTab = LE.u16(b, 10)
                0x0031 -> fonts.add(font(b))
                // FORMAT: u16 ifmt, u16 cch, u8 flags, characters.
                0x041E -> formats[LE.u16(b, 0)] = unicodeString(b, LE.u16(b, 2), 5)
                0x00E0 -> xfs.add(Xf(LE.u16(b, 0), LE.u16(b, 2), b))
                0x0092 -> {
                    val n = LE.u16(b, 0)
                    for (i in 0 until n) {
                        if (8 + i >= palette.size) break
                        palette[8 + i] = Colors.rgb(LE.u8(b, 2 + i * 4), LE.u8(b, 3 + i * 4), LE.u8(b, 4 + i * 4))
                    }
                }
                0x0085 -> sheets.add(
                    BoundSheet(
                        pos = LE.i32(b, 0),
                        name = shortString(b, 6),
                        state = LE.u8(b, 4) and 0x03,
                        worksheet = LE.u8(b, 5) == 0,
                        chart = LE.u8(b, 5) == 2,
                    ),
                )
                0x00FC -> sst = readSst(rec)
                0x00EB -> drawingGroup.add(start)
                0x01BA -> codeName = codeName(b)
                // THEME: a header (12) and a version (4), then the theme, unless it is the usual one. It goes on in CONTINUEFRT12.
                0x0896 -> themeParts.add(b.copyOfRange(minOf(16, b.size), b.size))
                0x087F -> if (themeParts.isNotEmpty()) themeParts.add(b.copyOfRange(minOf(12, b.size), b.size))
                0x000A -> break
                else -> formulas.record(rec.type, b)
            }
        }
        return sheets
    }

    override fun font(record: ByteArray) = XlsFont(
        name = shortString(record, 14),
        sizePt = LE.u16(record, 0) / 20f,
        bold = LE.u16(record, 6) >= 600,
        italic = LE.u16(record, 2) and 0x02 != 0,
        underline = LE.u8(record, 10) != 0,
        strike = LE.u16(record, 2) and 0x08 != 0,
        icv = LE.u16(record, 4),
    )

    /** Decrypts all encrypted BIFF8 record bodies after FILEPASS in-place, with [decrypt]: data, offset, length, size of the record. */
    private fun decryptWorkbook(startPos: Int, decrypt: (ByteArray, Int, Int, Int) -> Unit) {
        var p = startPos
        while (p + 4 <= data.size) {
            val type = LE.u16(data, p)
            val len = LE.u16(data, p + 2)
            val bodyStart = p + 4
            val bodyEnd = minOf(bodyStart + len, data.size)
            when (type) {
                0x0809, 0x002F, 0x00E1, 0x0194, 0x0195, 0x0196, 0x0138 -> Unit // never encrypted
                // BOUNDSHEET keeps its 4-byte sheet offset (lbPlyPos) in plaintext.
                0x0085 -> if (bodyEnd > bodyStart + 4) decrypt(data, bodyStart + 4, bodyEnd - bodyStart - 4, len)
                else -> decrypt(data, bodyStart, bodyEnd - bodyStart, len)
            }
            p = bodyStart + len
        }
    }

    /** Reads the record at [pos] together with any CONTINUE records that follow it. */
    private fun record(pos: Int): Pair<Record, Int> {
        val type = LE.u16(data, pos)
        val len = LE.u16(data, pos + 2)
        var p = pos + 4 + len
        val parts = ArrayList<ByteArray>()
        parts.add(data.copyOfRange(pos + 4, (pos + 4 + len).coerceAtMost(data.size)))
        while (p + 4 <= data.size && LE.u16(data, p) == 0x003C) {
            val l = LE.u16(data, p + 2)
            parts.add(data.copyOfRange(p + 4, (p + 4 + l).coerceAtMost(data.size)))
            p += 4 + l
        }
        if (parts.size == 1) return Record(type, parts[0], IntArray(0)) to p
        val body = ByteArray(parts.sumOf { it.size })
        val bounds = IntArray(parts.size - 1)
        var o = 0
        parts.forEachIndexed { i, part ->
            if (i > 0) bounds[i - 1] = o
            System.arraycopy(part, 0, body, o, part.size)
            o += part.size
        }
        return Record(type, body, bounds) to p
    }

    /** ShortXLUnicodeString: u8 cch, u8 flags, characters. */
    private fun shortString(b: ByteArray, o: Int): String = unicodeString(b, LE.u8(b, o), o + 2)

    /** Decodes [cch] characters starting at [start]; the flags byte is at [start] - 1. */
    private fun unicodeString(b: ByteArray, cch: Int, start: Int): String {
        val wide = LE.u8(b, start - 1) and 0x01 != 0
        if (wide) return LE.utf16(b, start, cch)
        val s = start.coerceIn(0, b.size)
        val end = (start + cch).coerceIn(s, b.size)
        return String(b, s, end - s, cp1252)
    }

    private fun readSst(rec: Record): List<String> {
        val b = rec.body
        val bounds = rec.bounds.toHashSet()
        val n = LE.i32(b, 4).coerceIn(0, 5_000_000)
        val out = ArrayList<String>(n.coerceAtMost(100_000))
        var p = 8
        val sb = StringBuilder()
        for (k in 0 until n) {
            if (p + 3 > b.size) break
            val cch = LE.u16(b, p)
            val flags = LE.u8(b, p + 2)
            p += 3
            var wide = flags and 0x01 != 0
            val runs = if (flags and 0x08 != 0) LE.u16(b, p).also { p += 2 } else 0
            val ext = if (flags and 0x04 != 0) LE.i32(b, p).also { p += 4 } else 0
            sb.setLength(0)
            var left = cch
            while (left > 0 && p < b.size) {
                // A string split across CONTINUE records restarts with a new flags byte.
                if (p in bounds) {
                    wide = LE.u8(b, p) and 0x01 != 0
                    p++
                }
                if (wide) {
                    sb.append(LE.u16(b, p).toChar())
                    p += 2
                } else {
                    sb.append(String(b, p, 1, cp1252))
                    p += 1
                }
                left--
            }
            p += runs * 4 + ext.coerceAtLeast(0)
            out.add(sb.toString())
        }
        return out
    }

    // ---------------------------------------------------------------- styles

    override fun color(icv: Int): Int? = if (icv >= 64) null else palette.getOrNull(icv)

    /** Font index 4 is never written, so indices above it are shifted by one. */
    private fun fontAt(index: Int): XlsFont? = fonts.getOrNull(if (index >= 4) index - 1 else index)

    private fun border(dg: Int, icv: Int): BorderLine? {
        if (dg == 0) return null
        val w = when (dg) {
            7 -> 0.5f
            2, 8, 10, 12, 13 -> 1.5f
            5, 6 -> 2.25f
            else -> 0.75f
        }
        val dashed = dg == 3 || dg == 4 || dg in 8..13
        return BorderLine(w, color(icv) ?: Colors.BLACK, dashed)
    }

    private fun style(ixfe: Int): CellStyle = styleCache.getOrPut(ixfe) { readStyle(ixfe).also { cellFormats[it] = fmt(ixfe) } }

    private fun readStyle(ixfe: Int): CellStyle {
        val xf = xfs.getOrNull(ixfe) ?: return CellStyle.DEFAULT
        val b = xf.raw
        val font = fontAt(xf.font)
        val alc = LE.u8(b, 6)
        val b1 = LE.i32(b, 10)
        val b2 = LE.i32(b, 14)
        val fill = LE.u16(b, 18)
        val fls = (b2 ushr 26) and 0x3F
        val fore = fill and 0x7F
        val back = (fill ushr 7) and 0x7F
        return CellStyle(
            fontName = font?.name,
            fontSizePt = font?.sizePt ?: 10f,
            bold = font?.bold ?: false,
            italic = font?.italic ?: false,
            underline = font?.underline ?: false,
            strike = font?.strike ?: false,
            color = font?.let { if (it.icv == 0x7FFF) null else color(it.icv) },
            fill = when (fls) {
                0 -> null
                1 -> color(fore) ?: Colors.WHITE
                else -> color(fore)?.let { Colors.mix(it, color(back) ?: Colors.WHITE, 0.5f) }
            },
            hAlign = when (alc and 0x07) {
                1 -> CellHAlign.LEFT
                2 -> CellHAlign.CENTER
                3 -> CellHAlign.RIGHT
                4 -> CellHAlign.FILL
                5, 7 -> CellHAlign.JUSTIFY
                6 -> CellHAlign.CENTER_CONTINUOUS
                else -> CellHAlign.GENERAL
            },
            vAlign = when ((alc ushr 4) and 0x07) {
                0 -> VAlign.TOP
                1, 3, 4 -> VAlign.CENTER
                else -> VAlign.BOTTOM
            },
            wrap = alc and 0x08 != 0,
            indent = LE.u8(b, 8) and 0x0F,
            borders = Borders(
                top = border((b1 ushr 8) and 0xF, b2 and 0x7F),
                left = border(b1 and 0xF, (b1 ushr 16) and 0x7F),
                bottom = border((b1 ushr 12) and 0xF, (b2 ushr 7) and 0x7F),
                right = border((b1 ushr 4) and 0xF, (b1 ushr 23) and 0x7F),
            ),
        )
    }

    private fun fmt(ixfe: Int): String? {
        val id = xfs.getOrNull(ixfe)?.fmt ?: return null
        return formats[id] ?: NumberFormatter.builtin(id)
    }

    private fun number(v: Double, ixfe: Int): SheetCell {
        val r = NumberFormatter.format(v, fmt(ixfe), date1904)
        return SheetCell(r.text, CellKind.NUMBER, style(ixfe), r.color, v, general = r.general)
    }

    private fun text(s: String, ixfe: Int): SheetCell =
        SheetCell(NumberFormatter.formatText(s, fmt(ixfe)), if (s.isEmpty()) CellKind.EMPTY else CellKind.TEXT, style(ixfe))

    private fun rk(v: Int): Double {
        val d = if (v and 0x02 != 0) {
            (v shr 2).toDouble()
        } else {
            java.lang.Double.longBitsToDouble((v.toLong() and 0xFFFFFFFCL) shl 32)
        }
        return if (v and 0x01 != 0) d / 100.0 else d
    }

    // ---------------------------------------------------------------- sheets

    /** [extras] takes in what [Sheet] does not hold; [beforeBuild] sees all that was read. */
    private fun readSheet(s: BoundSheet, extras: Extras? = null, drawings: Boolean = true, beforeBuild: (SheetBuilder) -> Unit = {}): Sheet {
        val b = SheetBuilder(s.name)
        var frozen = false // WINDOW2 says the panes are frozen
        val cfs = XlsConditionalFormats(::color, ::border, if (extras != null) formulas else XlsFormulas(::unicodeString))
        var commentObjId: Int? = null
        val commentTexts = HashMap<Int, String>()
        class PendingNote(val row: Int, val col: Int, val objId: Int, val author: String)
        val notes = ArrayList<PendingNote>()
        b.defaultColWidthPt = 48f
        b.defaultRowHeightPt = 12.75f
        var pos = s.pos
        var pendingFormula: Triple<Int, Int, Int>? = null
        // Formulas several cells share are stored once, after the first of them.
        class Shared(val row: Int, val col: Int)
        val shared = HashMap<Long, ByteArray>()
        val sharing = ArrayList<Pair<Pair<Int, Int>, Shared>>()
        val formulaText = HashMap<Long, String>()
        var lastFormula = 0 to 0
        fun add(row: Int, col: Int, xf: Int, cell: SheetCell, raw: String = cell.text) {
            b.addCell(row, col, cell)
            extras?.add(XlsxCell(row, col, cell.kind, raw, cell.number, cell.style, fmt(xf)))
        }
        // The place of the last shape, the one of the chart being read, and its records.
        var shape: ByteArray? = null
        var chartAt: ByteArray? = null
        var chart: ArrayList<XlsChartRecord>? = null
        val charts = ArrayList<Pair<ByteArray, List<XlsChartRecord>>>()
        val smartArt = ArrayList<Pair<ByteArray, OfficeArt.Shape>>()
        var drawing: ByteArray? = null
        var depth = 0
        while (pos + 4 <= data.size) {
            val (rec, next) = record(pos)
            pos = next
            val d = rec.body
            if (rec.type == 0x0809) depth++
            if (rec.type == 0x000A) {
                depth--
                if (depth <= 0) break
                if (depth == 1) {
                    chart?.let { records -> chartAt?.let { charts.add(it to records) } }
                    chart = null
                    chartAt = null
                }
            }
            if (depth > 1) {
                if (rec.type == 0x0809) {
                    if (depth == 2 && LE.u16(d, 2) == CHART_STREAM && chartAt != null) chart = ArrayList()
                } else {
                    chart?.add(XlsChartRecord(rec.type, d))
                }
                continue
            }
            when (rec.type) {
                0x0055 -> {
                    val px = kotlin.math.ceil((LE.u16(d, 0) * 7 + 5) / 8.0).toInt() * 8
                    b.defaultColWidthPt = px * 0.75f
                }
                0x0099 -> b.defaultColWidthPt = SheetBuilder.charsToPt(LE.u16(d, 0) / 256f)
                0x0225 -> b.defaultRowHeightPt = LE.u16(d, 2) / 20f
                0x01BA -> extras?.codeName = codeName(d)
                0x023E -> {
                    val flags = LE.u16(d, 0)
                    b.showGridLines = flags and 0x0002 != 0
                    frozen = flags and 0x0008 != 0
                }
                // PANE: with frozen panes, the columns and rows of the top-left pane.
                0x0041 -> if (frozen && d.size >= 4) {
                    b.frozenCols = LE.u16(d, 0)
                    b.frozenRows = LE.u16(d, 2)
                }
                0x007D -> {
                    val first = LE.u16(d, 0)
                    val last = LE.u16(d, 2).coerceAtMost(255)
                    val w = SheetBuilder.charsToPt(LE.u16(d, 4) / 256f)
                    val hidden = LE.u16(d, 8) and 0x0001 != 0
                    for (c in first..last) b.setColumnWidth(c, w, hidden)
                    if (first <= last) extras?.columns?.add(XlsxColumns(first, last, LE.u16(d, 4) / 256f, hidden))
                }
                0x0208 -> {
                    val flags = LE.i32(d, 12)
                    val h = (LE.u16(d, 6) and 0x7FFF) / 20f
                    b.setRowHeight(LE.u16(d, 0), h, flags and 0x20 != 0)
                    extras?.rows?.put(LE.u16(d, 0), XlsxRow(h, custom = flags and 0x40 != 0, hidden = flags and 0x20 != 0))
                }
                0x01B8 -> hyperlink(d)?.let { (range, target) -> b.addLink(range, target) }
                0x00EC -> {
                    shape = XlsChart.anchor(d)
                    drawing = d
                }
                // OBJ: ftCmo subrecord (0x0015), object type 0x19 is a cell comment, 0x05 a chart, whose records follow.
                0x005D -> {
                    val type = if (d.size >= 10 && LE.u16(d, 0) == 0x0015) LE.u16(d, 4) else -1
                    commentObjId = if (type == 0x19) LE.u16(d, 6) else null
                    chartAt = shape.takeIf { type == 0x05 }
                    if (type == 0x08 && drawings) drawing?.let { smartArt(it) }?.let { smartArt.add(it) }
                    // More of the drawing may come in CONTINUE records of the object.
                    drawing = rec.bounds.firstOrNull()?.let { d.copyOfRange(it, d.size) }
                    shape = drawing?.let { XlsChart.anchor(it) }
                }
                // TXO: text of the preceding OBJ (stored in its first CONTINUE record).
                0x01B6 -> commentObjId?.let { id ->
                    commentTexts[id] = readTxoText(rec)
                    commentObjId = null
                }
                // NOTE: cell (row, col), object id matching OBJ/TXO, and author name.
                0x001C -> if (d.size >= 11) {
                    val row = LE.u16(d, 0)
                    val col = LE.u16(d, 2)
                    val objId = LE.u16(d, 6)
                    val author = unicodeString(d, LE.u16(d, 8), 11).trim()
                    notes.add(PendingNote(row, col, objId, author))
                }
                0x01B0 -> cfs.begin(d)
                0x01B1 -> cfs.rule(d)
                0x00E5 -> {
                    val n = LE.u16(d, 0)
                    for (i in 0 until n) {
                        val o = 2 + i * 8
                        b.addMerge(CellRange(LE.u16(d, o), LE.u16(d, o + 4), LE.u16(d, o + 2), LE.u16(d, o + 6)))
                    }
                }
                0x0201 -> add(LE.u16(d, 0), LE.u16(d, 2), LE.u16(d, 4), SheetCell("", CellKind.EMPTY, style(LE.u16(d, 4))))
                0x00BE -> {
                    val row = LE.u16(d, 0)
                    val first = LE.u16(d, 2)
                    val count = (d.size - 6) / 2
                    for (i in 0 until count) {
                        val xf = LE.u16(d, 4 + i * 2)
                        add(row, first + i, xf, SheetCell("", CellKind.EMPTY, style(xf)))
                    }
                }
                0x0203 -> add(LE.u16(d, 0), LE.u16(d, 2), LE.u16(d, 4), number(LE.f64(d, 6), LE.u16(d, 4)))
                0x027E -> add(LE.u16(d, 0), LE.u16(d, 2), LE.u16(d, 4), number(rk(LE.i32(d, 6)), LE.u16(d, 4)))
                0x00BD -> {
                    val row = LE.u16(d, 0)
                    val first = LE.u16(d, 2)
                    val count = (d.size - 6) / 6
                    for (i in 0 until count) {
                        val o = 4 + i * 6
                        add(row, first + i, LE.u16(d, o), number(rk(LE.i32(d, o + 2)), LE.u16(d, o)))
                    }
                }
                0x00FD -> {
                    val raw = sst.getOrNull(LE.i32(d, 6)) ?: ""
                    add(LE.u16(d, 0), LE.u16(d, 2), LE.u16(d, 4), text(raw, LE.u16(d, 4)), raw)
                }
                // LABEL / RSTRING: row, col, xf, u16 cch, u8 flags, characters.
                0x0204, 0x00D6 -> {
                    val raw = unicodeString(d, LE.u16(d, 6), 9)
                    add(LE.u16(d, 0), LE.u16(d, 2), LE.u16(d, 4), text(raw, LE.u16(d, 4)), raw)
                }
                0x0205 -> {
                    val v = LE.u8(d, 6)
                    val xf = LE.u16(d, 4)
                    val cell = if (LE.u8(d, 7) == 0) {
                        SheetCell(if (v != 0) "TRUE" else "FALSE", CellKind.BOOLEAN, style(xf))
                    } else {
                        SheetCell(XlsFormulas.errorText(v), CellKind.ERROR, style(xf))
                    }
                    add(LE.u16(d, 0), LE.u16(d, 2), xf, cell)
                }
                0x0006 -> {
                    val row = LE.u16(d, 0)
                    val col = LE.u16(d, 2)
                    val xf = LE.u16(d, 4)
                    if (LE.u16(d, 12) == 0xFFFF) {
                        when (LE.u8(d, 6)) {
                            0 -> pendingFormula = Triple(row, col, xf)
                            1 -> add(row, col, xf, SheetCell(if (LE.u8(d, 8) != 0) "TRUE" else "FALSE", CellKind.BOOLEAN, style(xf)))
                            2 -> add(row, col, xf, SheetCell(XlsFormulas.errorText(LE.u8(d, 8)), CellKind.ERROR, style(xf)))
                            else -> add(row, col, xf, SheetCell("", CellKind.EMPTY, style(xf)))
                        }
                    } else {
                        add(row, col, xf, number(LE.f64(d, 6), xf))
                    }
                    if (extras != null) {
                        lastFormula = row to col
                        // The cached result (8), flags (2) and a spare (4) come before the formula.
                        if (LE.u8(d, 22) == 0x01) {
                            sharing.add((row to col) to Shared(LE.u16(d, 23), LE.u16(d, 25)))
                        } else {
                            formulas.text(d, 22, LE.u16(d, 20), row, col)?.let { formulaText[key(row, col)] = it }
                        }
                    }
                }
                0x04BC -> shared[key(lastFormula.first, lastFormula.second)] = d
                // STRING: cached text result of the preceding formula.
                0x0207 -> pendingFormula?.let { (row, col, xf) ->
                    val raw = unicodeString(d, LE.u16(d, 0), 3)
                    add(row, col, xf, text(raw, xf), raw)
                    pendingFormula = null
                }
            }
        }
        for ((at, from) in sharing) {
            val d = shared[key(from.row, from.col)] ?: continue
            formulas.text(d, 10, LE.u16(d, 8), at.first, at.second)?.let { formulaText[key(at.first, at.second)] = it }
        }
        for ((k, formula) in formulaText) {
            val c = extras?.cells?.get(XlsxSheetPatcher.keyRow(k))?.get(XlsxSheetPatcher.keyCol(k)) ?: continue
            extras.add(XlsxCell(c.row, c.col, c.kind, c.text, c.number, c.style, c.format, formula))
        }
        for (n in notes) {
            val text = XlsxParser.stripAuthorPrefix(commentTexts[n.objId].orEmpty(), n.author)
            b.addComment(SheetComment(n.row, n.col, n.author, text))
        }
        b.conditionalFormats.addAll(cfs.formats())
        fun place(at: ByteArray, image: ImageData? = null, chart: Chart? = null, diagram: (Float, Float) -> Diagram? = { _, _ -> null }) {
            fun x(o: Int) = LE.i16(at, o + 2).coerceIn(0, 1024) / 1024f * b.columnWidth(LE.u16(at, o))
            fun y(o: Int) = LE.i16(at, o + 2).coerceIn(0, 256) / 256f * b.rowHeight(LE.u16(at, o))
            val (row, col) = LE.u16(at, 6) to LE.u16(at, 2)
            val (toRow, toCol) = LE.u16(at, 14) to LE.u16(at, 10)
            val width = (col until toCol).sumOf { b.columnWidth(it).toDouble() }.toFloat() + x(10) - x(2)
            val height = (row until toRow).sumOf { b.rowHeight(it).toDouble() }.toFloat() + y(14) - y(6)
            val shown = diagram(width, height)
            if (shown != null || chart != null || image != null) {
                b.addImage(SheetBuilder.Anchor(if (shown == null) image else null, row, col, x(2), y(6), toRow, toCol, x(10), y(14), null, null, chart, shown))
            }
        }
        for ((at, records) in charts) place(at, chart = pending(XlsChart(this, records)))
        for ((at, art) in smartArt) {
            place(at, image = picture(art.picture)) { w, h ->
                SavedDiagram.read(art, w * EMU_PER_PT, h * EMU_PER_PT, theme, stretches = true, copying = extras != null)
            }
        }
        b.date1904 = date1904
        beforeBuild(b)
        return b.build()
    }

    // ---------------------------------------------------------------- SmartArt

    /** Where the records with the pictures of the workbook start. */
    private val drawingGroup = ArrayList<Int>()
    private val pictures by lazy { joined(drawingGroup.map { record(it).first.body }) }

    /** The theme Excel 2007 and later keep in the file for themselves. */
    private val themeParts = ArrayList<ByteArray>()
    private val theme: Theme by lazy { joined(themeParts).takeIf { it.isNotEmpty() }?.let { SavedDiagram.theme(it) } ?: Theme.DEFAULT }

    private fun joined(parts: List<ByteArray>): ByteArray = ByteArrayOutputStream(parts.sumOf { it.size }).also { out -> parts.forEach { out.write(it) } }.toByteArray()

    /** The shape that ends the records [d] of a drawing, with its place, when it is the picture of a SmartArt. */
    private fun smartArt(d: ByteArray): Pair<ByteArray, OfficeArt.Shape>? {
        val shape = OfficeArt.lastShape(d)?.takeIf { !it.hidden && SavedDiagram.isDiagram(it) } ?: return null
        return shape.anchor?.let { it to shape }
    }

    private fun picture(number: Int): ImageData? =
        if (number <= 0) null else OfficeArt.pictureAt(pictures, number)?.let { Blip.decode(pictures, it) }

    // ---------------------------------------------------------------- charts

    /** Charts on the sheets read so far. They are worked out when all sheets are: their cells may be on any. */
    private val waiting = IdentityHashMap<Chart, XlsChart>()

    private fun pending(source: XlsChart) = Chart(null, emptyList(), emptyList(), null).also { waiting[it] = source }

    /** A chart that is a sheet of its own, as a sheet with nothing else on it; null when it cannot be read. */
    private fun readChartSheet(s: BoundSheet): Sheet? {
        val source = chartOf(s) ?: return null
        val (width, height) = source.size ?: (CHART_WIDTH to CHART_HEIGHT)
        val b = SheetBuilder(s.name)
        b.showGridLines = false
        b.addImage(SheetBuilder.Anchor(null, 0, 0, 0f, 0f, null, null, 0f, 0f, width, height, pending(source)))
        return b.build()
    }

    private fun chartOf(s: BoundSheet): XlsChart? {
        if (LE.u16(data, s.pos) != 0x0809 || LE.u16(data, s.pos + 6) != CHART_STREAM) return null
        val records = ArrayList<XlsChartRecord>()
        var pos = record(s.pos).second
        while (pos + 4 <= data.size) {
            val (rec, next) = record(pos)
            if (rec.type == 0x000A) break
            pos = next
            records.add(XlsChartRecord(rec.type, rec.body))
        }
        return XlsChart(this, records)
    }

    /**
     * The chart the workbook opens on, for one embedded in a document, which shows that sheet; null when it is
     * a sheet of cells, even with charts on it.
     */
    fun activeChart(): XlsChart? {
        val all = boundSheets()
        formulas.sheets = all.map { s -> s.name.takeIf { s.worksheet } }
        val chart = all.getOrNull(activeTab)?.takeIf { it.chart }?.let { chartOf(it) } ?: return null
        findCellsIn(all)
        return chart
    }

    /** A sheet that is not shown is only read when a chart needs it. */
    private fun findCellsIn(all: List<BoundSheet>) {
        findSheet = { name ->
            read.getOrPut(name) { all.firstOrNull { it.worksheet && it.name.lowercase() == name }?.let { readSheet(it) } }
        }
    }

    /** [sheets] with the charts that were [waiting], and the chart part of each; null for one of an unknown kind. */
    private fun withCharts(all: List<BoundSheet>, sheets: List<Sheet>): List<Pair<Sheet, List<String?>>> {
        if (waiting.isEmpty()) return sheets.map { it to emptyList() }
        for (s in sheets) read[s.name.lowercase()] = s
        findCellsIn(all)
        val parser = ChartParser(ColorResolver(Theme.DEFAULT))
        return sheets.map { s ->
            val parts = ArrayList<String?>()
            s.withCharts { c ->
                val part = try {
                    waiting[c]?.xml()
                } catch (e: RuntimeException) {
                    null
                }
                parts.add(part)
                part?.let { parser.parse(Xml.parse(it.byteInputStream())) }
                    ?: ChartParts.unsupported()
            } to parts
        }
    }

    private val read = HashMap<String, Sheet?>()
    private var findSheet: (String) -> Sheet? = { null }

    override val fontCount: Int get() = fonts.size
    override fun font(index: Int): XlsFont? = fontAt(index)
    override fun numberFormat(id: Int): String? = formats[id] ?: NumberFormatter.builtin(id)
    override fun string(b: ByteArray, cch: Int, start: Int): String = unicodeString(b, cch, start)
    override fun formula(b: ByteArray, start: Int, length: Int): String? = formulas.text(b, start, length)

    override fun cells(hidden: Boolean): ChartCells = XlsxChartCells(
        sheet = { findSheet(it.lowercase()) },
        names = formulas.names.mapNotNull { n -> n.text?.lowercase()?.let { name -> n.formula?.let { name to it } } }.toMap(),
        format = { cellFormats[it] },
        hidden = hidden,
    )

    /** Text of a TXO record: cchText characters in the CONTINUE records after the 18-byte header. */
    private fun readTxoText(rec: Record): String {
        val b = rec.body
        if (b.size < 18 || rec.bounds.isEmpty()) return ""
        val cch = LE.u16(b, 10)
        if (cch == 0) return ""
        val bounds = rec.bounds.toHashSet()
        var p = rec.bounds[0]
        if (p >= b.size) return ""
        var wide = LE.u8(b, p++) and 0x01 != 0
        val sb = StringBuilder(cch)
        var left = cch
        while (left > 0 && p < b.size) {
            if (p in bounds) {
                wide = LE.u8(b, p++) and 0x01 != 0
            }
            if (wide) {
                if (p + 2 > b.size) break
                sb.append(LE.u16(b, p).toChar())
                p += 2
            } else {
                sb.append(String(b, p, 1, cp1252))
                p += 1
            }
            left--
        }
        return sb.toString()
    }
}
