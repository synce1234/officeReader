package com.officeviewer.internal.xls

import com.officeviewer.internal.Colors
import com.officeviewer.internal.chart.ChartCell
import com.officeviewer.internal.chart.ChartCells
import com.officeviewer.internal.NumberFormatter
import com.officeviewer.internal.export.XlsxCell
import com.officeviewer.internal.export.XlsxColumns
import com.officeviewer.internal.export.XlsxContent
import com.officeviewer.internal.export.XlsxRow
import com.officeviewer.internal.export.XlsxSheetContent
import com.officeviewer.internal.ole.LE
import com.officeviewer.model.CellKind
import com.officeviewer.model.CellStyle
import com.officeviewer.model.Sheet
import java.nio.charset.Charset

/**
 * A chart of Microsoft Graph (MS-OGRAPH), the program Word and PowerPoint 97–2003 make charts with. Its records
 * are those of an Excel chart, but its numbers are in a data sheet of its own, which series refer to by row or
 * by column: they are turned into references to cells, for [XlsChart] to read them as it does Excel's.
 */
internal class GraphChart private constructor(private val data: ByteArray) : XlsChartBook {
    private val fonts = ArrayList<XlsFont>()
    private val formats = HashMap<Int, String>()
    private val palette = Colors.PALETTE.copyOf()
    private val sheet = HashMap<Pair<Int, Int>, ChartCell>()
    private var seriesInRows = true
    private var leftOutRows = IntArray(0)
    private var leftOutCols = IntArray(0)
    private val references = HashMap<String, List<Pair<Int, Int>>>()

    private var chartAt = -1
    override var date1904 = false
        private set

    // All fonts are kept together here: none are the chart's own.
    override val fontCount: Int get() = Int.MAX_VALUE

    /** The chart; null when the stream holds none. */
    private fun chart(): XlsChart? {
        each(0) { type, b -> if (type == BOUND_SHEET) chartAt = LE.i32(b, 0) else shared(type, b) }
        if (chartAt <= 0 || LE.u16(data, chartAt) != BOF || LE.u16(data, chartAt + 6) != CHART_STREAM) return null

        val records = ArrayList<XlsChartRecord>()
        each(chartAt) { type, b ->
            when (type) {
                NUMBER -> put(b, ChartCell("", LE.f64(b, 7).takeIf { it.isFinite() }, format(b)))
                LABEL -> put(b, ChartCell(string(b, LE.u8(b, 7), 9), null, format(b)))
                ORIENT -> seriesInRows = LE.u8(b, 0) != 0
                EXCLUDE_ROWS -> leftOutRows = bounds(b)
                EXCLUDE_COLUMNS -> leftOutCols = bounds(b)
                else -> if (!shared(type, b) && (type == CHART || records.isNotEmpty())) records.add(XlsChartRecord(type, b))
            }
        }
        if (records.isEmpty()) return null
        return XlsChart(this, withReferences(records))
    }

    private fun put(b: ByteArray, cell: ChartCell) {
        sheet[LE.u16(b, 0) to LE.u16(b, 2)] = cell
    }

    private fun format(b: ByteArray) = LE.u16(b, 5).takeIf { it != 0 }?.let { numberFormat(it) }

    private fun bounds(b: ByteArray) = IntArray(b.size / 2) { LE.u16(b, it * 2) }

    /** Where rows or columns start to be plotted, then where they stop, and so on by turns. */
    private fun plotted(bounds: IntArray, i: Int) = bounds.isEmpty() || bounds.count { it <= i } % 2 == 1

    /** Records either of the two substreams may hold. */
    private fun shared(type: Int, b: ByteArray): Boolean {
        when (type) {
            0x0022 -> date1904 = LE.u16(b, 0) == 1
            0x0031 -> fonts.add(font(b))
            0x041E -> formats[LE.u16(b, 0)] = string(b, LE.u16(b, 2), 5)
            0x0092 -> for (i in 0 until minOf(LE.u16(b, 0), palette.size - 8)) {
                palette[8 + i] = Colors.rgb(LE.u8(b, 2 + i * 4), LE.u8(b, 3 + i * 4), LE.u8(b, 4 + i * 4))
            }
            else -> return false
        }
        return true
    }

    private fun each(start: Int, use: (Int, ByteArray) -> Unit) {
        var pos = start
        while (pos + 4 <= data.size) {
            val type = LE.u16(data, pos)
            if (type == EOF) return
            var body = body(pos)
            pos += 4 + LE.u16(data, pos + 2)
            while (pos + 4 <= data.size && LE.u16(data, pos) == CONTINUE) {
                body += body(pos)
                pos += 4 + LE.u16(data, pos + 2)
            }
            use(type, body)
        }
    }

    private fun body(pos: Int): ByteArray {
        val from = pos + 4
        return data.copyOfRange(from, (from + LE.u16(data, pos + 2)).coerceAtMost(data.size))
    }

    /** [records] with the rows and columns series refer to as formulas, in the place Excel keeps those. */
    private fun withReferences(records: List<XlsChartRecord>): List<XlsChartRecord> {
        val open = ArrayList<Int>()
        var last = 0
        var series = ByteArray(0)
        return records.map { r ->
            when (r.type) {
                BEGIN -> open.add(last)
                END -> open.removeLastOrNull()
            }
            last = r.type
            if (r.type == SERIES) series = r.body
            when {
                r.type == BRAI -> {
                    val kind = LE.u8(r.body, 0)
                    val line = LE.u16(r.body, 6)
                    val count = LE.u16(series, if (kind == CATEGORIES) 4 else 6)
                    val refers = open.lastOrNull() == SERIES && LE.u8(r.body, 1) in 1..2 && cellsOf(kind, line, count).any { it in sheet }
                    XlsChartRecord(
                        r.type,
                        r.body.copyOf(6) + if (refers) token(kind, line, count) else ByteArray(2),
                    ).also { it.body[1] = if (refers) 2 else 1 }
                }
                else -> r
            }
        }
    }

    /** What [formula] reads back, after its length. */
    private fun token(vararg values: Int): ByteArray =
        byteArrayOf((values.size * 2).toByte(), 0) + values.flatMap { listOf(it.toByte(), (it shr 8).toByte()) }

    /** The data sheet as a workbook of its own, for a copy of the chart; what is not plotted is hidden there. */
    fun content(): XlsxContent {
        val used = sheet.keys.filter { (row, col) -> row < MAX_LINE && col < MAX_LINE }.sortedWith(compareBy({ it.first }, { it.second }))
        val style = CellStyle(fontName = "Arial", fontSizePt = 10f)
        fun leftOut(bounds: IntArray, last: Int?) = (1..(last ?: 0)).filterNot { plotted(bounds, it) }
        return XlsxContent(
            sheets = listOf(
                XlsxSheetContent(
                    sheet = Sheet(SHEET, emptyArray(), FloatArray(0), FloatArray(0), emptyList()),
                    cells = used.map { at ->
                        val c = sheet.getValue(at)
                        XlsxCell(at.first, at.second, if (c.number != null) CellKind.NUMBER else CellKind.TEXT, c.text, c.number ?: 0.0, style, c.format)
                    },
                    columns = leftOut(leftOutCols, used.maxOfOrNull { it.second }).map { XlsxColumns(it, it, 9f, hidden = true) },
                    rows = leftOut(leftOutRows, used.maxOfOrNull { it.first }).associateWith { XlsxRow(15f, custom = false, hidden = true) },
                ),
            ),
            base = style,
            date1904 = date1904,
        )
    }

    /** The first [count] plotted cells of row or column [line], or for [kind] 0 the one with the name of its series. */
    private fun cellsOf(kind: Int, line: Int, count: Int): List<Pair<Int, Int>> {
        if (kind == 0) return listOf(at(line, 0))
        val leftOut = if (seriesInRows) leftOutCols else leftOutRows
        return (1..MAX_LINE).asSequence().filter { plotted(leftOut, it) }.take(count).map { at(line, it) }.toList()
    }

    private fun at(line: Int, i: Int) = if (seriesInRows) line to i else i to line

    // ---------------------------------------------------------------- what the chart asks for

    override fun color(icv: Int): Int? = if (icv >= 64) null else palette.getOrNull(icv)

    /** Font index 4 is never used, so those above it are one off. */
    override fun font(index: Int): XlsFont? = fonts.getOrNull(if (index >= 4) index - 1 else index)

    override fun font(record: ByteArray) = XlsFont(
        name = string(record, LE.u8(record, 14), 16),
        sizePt = LE.u16(record, 0) / 20f,
        bold = LE.u16(record, 6) >= 600,
        italic = LE.u16(record, 2) and 0x02 != 0,
        underline = LE.u8(record, 10) != 0,
        strike = LE.u16(record, 2) and 0x08 != 0,
        icv = LE.u16(record, 4),
    )

    override fun numberFormat(id: Int): String? = formats[id] ?: NumberFormatter.builtin(id)

    override fun string(b: ByteArray, cch: Int, start: Int): String {
        if (LE.u8(b, start - 1) and 1 != 0) return LE.utf16(b, start, cch)
        val from = start.coerceIn(0, b.size)
        return String(b, from, cch.coerceIn(0, b.size - from), cp1252)
    }

    override fun formula(b: ByteArray, start: Int, length: Int): String? {
        val cells = cellsOf(LE.u16(b, start), LE.u16(b, start + 2), LE.u16(b, start + 4))
        if (cells.isEmpty()) return null
        fun name(c: Pair<Int, Int>) = "$" + column(c.second) + "$" + (c.first + 1)
        val f = SHEET + "!" + name(cells.first()) + if (cells.size > 1) ":" + name(cells.last()) else ""
        references[f] = cells
        return f
    }

    private fun column(i: Int): String = if (i < 26) "${'A' + i}" else column(i / 26 - 1) + ('A' + i % 26)

    override val hidesLeftOut get() = leftOutRows.isNotEmpty() || leftOutCols.isNotEmpty()

    override fun cells(hidden: Boolean) = ChartCells { formula, _ -> references[formula]?.map { sheet[it] ?: ChartCell("", null, null) } }

    companion object {
        /** What the data sheet is called in the references of the chart. */
        const val SHEET = "Sheet1"

        private const val VERSION = 0x0680

        /** The data sheet has at most 4000 rows and columns. */
        private const val MAX_LINE = 4000

        /** The part of a series, as numbered in BRAI, that is its categories. */
        private const val CATEGORIES = 2

        private const val CHART_STREAM = 0x8000

        private const val NUMBER = 0x0003
        private const val LABEL = 0x0004
        private const val EOF = 0x000A
        private const val CONTINUE = 0x003C
        private const val BOUND_SHEET = 0x0085
        private const val BOF = 0x0809
        private const val CHART = 0x1002
        private const val SERIES = 0x1003
        private const val BEGIN = 0x1033
        private const val END = 0x1034
        private const val BRAI = 0x1051
        private const val EXCLUDE_ROWS = 0x1053
        private const val EXCLUDE_COLUMNS = 0x1054
        private const val ORIENT = 0x1055

        private val cp1252 = Charset.forName("windows-1252")

        /** Whether [workbook] was written by Graph rather than by Excel. */
        fun isGraph(workbook: ByteArray): Boolean = LE.u16(workbook, 0) == BOF && LE.u16(workbook, 4) == VERSION

        /** The chart of a Graph object, from its Workbook stream, and what holds its data sheet. */
        fun read(workbook: ByteArray): Pair<XlsChart, GraphChart>? =
            if (isGraph(workbook)) GraphChart(workbook).let { g -> g.chart()?.let { it to g } } else null
    }
}
