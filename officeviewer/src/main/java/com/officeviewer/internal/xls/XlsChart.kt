package com.officeviewer.internal.xls

import com.officeviewer.internal.Colors
import com.officeviewer.internal.chart.ChartCell
import com.officeviewer.internal.chart.ChartCells
import com.officeviewer.internal.export.PackageWriter.Companion.esc
import com.officeviewer.internal.export.PackageWriter.Companion.hex
import com.officeviewer.internal.ole.LE
import kotlin.math.pow
import kotlin.math.roundToInt

/** A record of a chart, with those between the Begin and End that follow it. */
internal class XlsChartRecord(val type: Int, val body: ByteArray) {
    val children = ArrayList<XlsChartRecord>()

    fun first(type: Int): XlsChartRecord? = children.firstOrNull { it.type == type }

    fun all(type: Int): List<XlsChartRecord> = children.filter { it.type == type }

    /** The first record of [type] after [record], as long as none like [record] comes before it. */
    fun after(record: XlsChartRecord, type: Int): XlsChartRecord? =
        children.drop(children.indexOf(record) + 1).takeWhile { it.type != record.type }.firstOrNull { it.type == type }
}

internal class XlsFont(
    val name: String,
    val sizePt: Float,
    val bold: Boolean,
    val italic: Boolean,
    val underline: Boolean,
    val strike: Boolean,
    val icv: Int,
)

/** What a chart uses of the workbook it is in. */
internal interface XlsChartBook {
    val date1904: Boolean

    /** How many fonts the workbook has: higher numbers are fonts of the chart itself. */
    val fontCount: Int

    fun color(icv: Int): Int?
    fun font(index: Int): XlsFont?
    fun font(record: ByteArray): XlsFont
    fun numberFormat(id: Int): String?

    /** Text of [cch] characters at [start], the flags byte just before it. */
    fun string(b: ByteArray, cch: Int, start: Int): String

    /** The formula of [length] bytes at [start]; null for one with no equivalent, as to another file. */
    fun formula(b: ByteArray, start: Int, length: Int): String?

    /** The cells charts refer to, with or without those in hidden rows and columns. */
    fun cells(hidden: Boolean): ChartCells

    /** Whether cells the chart leaves out are hidden in the workbook its copy gets, so that they stay left out. */
    val hidesLeftOut: Boolean get() = false
}

/**
 * Turns the records of an Excel 97–2003 chart into the DrawingML part (c:chartSpace) XLSX has for one, so
 * that it is shown and converted alike. Colors and sizes left to Excel are written out as Excel 2003 picks
 * them: those of a DrawingML chart would be different ones.
 */
internal class XlsChart(private val book: XlsChartBook, records: List<XlsChartRecord>) {
    private val root = XlsChartRecord(0, ByteArray(0))
    private val chart: XlsChartRecord?
    private val fonts = ArrayList<XlsFont>()

    /** Values kept in the chart, for data that is not on its sheet: by kind (as in BRAI), then series, then point. */
    private val cache = HashMap<Int, HashMap<Int, HashMap<Int, ChartCell>>>()

    init {
        val open = arrayListOf(root)
        var kind = 0
        for (r in records) {
            when (r.type) {
                BEGIN -> open.add(open.last().children.lastOrNull() ?: open.last())
                END -> if (open.size > 1) open.removeAt(open.size - 1)
                0x0031 -> fonts.add(book.font(r.body))
                SI_INDEX -> kind = LE.u16(r.body, 0)
                0x0203 -> keep(kind, r.body, ChartCell("", LE.f64(r.body, 6).takeIf { it.isFinite() }, null))
                0x0204 -> keep(kind, r.body, ChartCell(book.string(r.body, LE.u16(r.body, 6), 9), null, null))
                else -> open.last().children.add(r)
            }
        }
        chart = root.first(CHART)
    }

    private fun keep(kind: Int, d: ByteArray, cell: ChartCell) {
        if (kind != 0) cache.getOrPut(kind) { HashMap() }.getOrPut(LE.u16(d, 2)) { HashMap() }[LE.u16(d, 0)] = cell
    }

    /** Width and height of a chart that is a sheet of its own, in points; null when the file has none. */
    val size: Pair<Float, Float>?
        get() = chart?.body?.let { LE.i32(it, 8) / 65536f to LE.i32(it, 12) / 65536f }?.takeIf { it.first >= 10f && it.second >= 10f }

    /** How many times larger than the file says its text is to be, for a chart shown at another size than its own. */
    var scale = 1f

    private class Series(val index: Int, val order: Int, val record: XlsChartRecord)

    /** Formats of a point, a series or a chart group; what one lacks the next has. */
    private class Look(records: List<XlsChartRecord>) {
        private val formats = records.map { it.children }
        private fun find(type: Int) = formats.firstNotNullOfOrNull { f -> f.firstOrNull { it.type == type } }

        val line = find(LINE_FORMAT)?.body

        /** With the fill that goes with it, from the same place. */
        val area: Pair<ByteArray, ByteArray?>? = formats.firstNotNullOfOrNull { f ->
            f.firstOrNull { it.type == AREA_FORMAT }?.let { a -> a.body to f.firstOrNull { it.type == GEL_FRAME }?.body }
        }
        val marker = find(MARKER_FORMAT)?.body
        val smooth = find(SER_FMT)?.let { LE.u16(it.body, 0) and 1 != 0 } == true
        val explosion = find(PIE_FORMAT)?.let { LE.i16(it.body, 0) } ?: 0
        val shape = find(BAR_SHAPE)?.body
        val label = find(ATTACHED_LABEL)?.let { LE.u16(it.body, 0) }
    }

    private class Label(
        val value: Boolean,
        val percent: Boolean,
        val category: Boolean,
        val series: Boolean,
        val bubble: Boolean,
        val deleted: Boolean = false,
        val text: XlsChartRecord? = null,
        val separator: String? = null,
    ) {
        val shows: Boolean get() = !deleted && (value || percent || category || series || bubble)
    }

    private val plotVisibleOnly = chart?.first(SHT_PROPS)?.let { LE.u16(it.body, 0) and 2 != 0 } ?: true
    private val cells: ChartCells by lazy { book.cells(hidden = !plotVisibleOnly) }

    /** The kinds of group [plotArea] can write. */
    private val kinds = setOf(BAR, LINE, PIE, AREA, SCATTER, RADAR, RADAR_AREA, SURFACE, BOP_POP)

    /** The chart part; null when the file does not hold a chart of a known kind. */
    fun xml(): String? {
        val c = chart ?: return null
        val parents = c.all(AXIS_PARENT)
        val groups = parents.flatMap { it.all(CHART_FORMAT) }
        if (groups.none { g -> g.children.any { it.type in kinds } }) return null

        val all = c.all(SERIES).mapIndexed { i, r ->
            val own = r.all(DATA_FORMAT).firstOrNull { LE.u16(it.body, 0) == WHOLE }
            Series(i, own?.let { LE.u16(it.body, 4) } ?: i, r)
        }
        val shown = all.filter { it.record.first(SER_PARENT) == null }.sortedBy { it.order }
        val texts = c.all(TEXT)
        val legend = (groups + c.all(DATA_TABLE)).firstNotNullOfOrNull { it.first(LEGEND) }
        val view = groups.firstNotNullOfOrNull { it.first(CHART_3D) }

        val sb = StringBuilder()
        sb.append("<c:chartSpace xmlns:c=\"$C\" xmlns:a=\"$A\" xmlns:r=\"$R\">")
        if (book.date1904) sb.append("<c:date1904 val=\"1\"/>")
        sb.append("<c:roundedCorners val=\"0\"/><c:chart>")
        val title = title(texts.firstOrNull { linkedTo(it) == 1 }, automatic = shown.size == 1)
        sb.append(title ?: "").append("<c:autoTitleDeleted val=\"${if (title == null) 1 else 0}\"/>")
        view?.let { sb.append(view3D(it.body)) }
        sb.append("<c:plotArea><c:layout/>")
        val axes = StringBuilder()
        parents.forEachIndexed { i, p ->
            val formats = p.all(CHART_FORMAT)
            for (g in formats) {
                val number = LE.u16(g.body, 18)
                val series = shown.filter { s -> (s.record.first(SER_TO_CRT)?.let { LE.u16(it.body, 0) } ?: 0) == number }
                sb.append(group(g, series, all, texts, ids(i)))
            }
            if (formats.isNotEmpty()) axes.append(axes(p, ids(i), i > 0))
        }
        sb.append(axes)
        c.first(DATA_TABLE)?.let { t ->
            val f = LE.u16(t.body, 0)
            val flags = listOf("showHorzBorder", "showVertBorder", "showOutline", "showKeys")
            sb.append(flags.withIndex().joinToString("", "<c:dTable>", "</c:dTable>") { (i, n) -> flag(n, f shr i and 1 != 0) })
        }
        parents.firstNotNullOfOrNull { p -> p.first(PLOT_AREA)?.let { p.after(it, FRAME) } }?.let { sb.append(frame(it)) }
        sb.append("</c:plotArea>")
        if (legend != null && c.first(DATA_TABLE)?.first(LEGEND) == null) sb.append(legend(legend, shown))
        val blanks = when (c.first(SHT_PROPS)?.let { LE.u8(it.body, 2) }) {
            1 -> "zero"
            2 -> "span"
            else -> "gap"
        }
        sb.append(flag("plotVisOnly", plotVisibleOnly || book.hidesLeftOut)).append("<c:dispBlanksAs val=\"$blanks\"/></c:chart>")
        sb.append(c.first(FRAME)?.let { frame(it) } ?: "<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>")
        val base = c.children.zipWithNext().firstOrNull { (a, b) -> a.type == DEFAULT_TEXT && b.type == TEXT && b.first(FONT_X) != null }?.second
        sb.append(textLook(font(base) ?: XlsFont("Arial", 10f, bold = false, italic = false, underline = false, strike = false, icv = 0x7FFF), Colors.BLACK))
        return sb.append("</c:chartSpace>").toString()
    }

    private fun ids(parent: Int) = List(3) { 1000 + parent * 10 + it }

    // ---------------------------------------------------------------- chart groups

    private fun group(g: XlsChartRecord, series: List<Series>, all: List<Series>, texts: List<XlsChartRecord>, axes: List<Int>): String {
        val kind = g.children.firstOrNull { it.type in kinds } ?: return ""
        val d = kind.body
        val depth = g.first(CHART_3D)?.body
        val sb = StringBuilder()
        val stacking = when (kind.type) {
            BAR -> LE.u16(d, 4) shr 1
            LINE, AREA -> LE.u16(d, 0)
            else -> 0
        }
        val stacked = stacking and 1 != 0
        val bubbles = kind.type == SCATTER && LE.u16(d, 4) and 1 != 0
        val doughnut = kind.type == PIE && LE.u16(d, 2) > 0
        val name = when (kind.type) {
            BAR -> "bar"
            LINE -> "line"
            AREA -> "area"
            PIE -> if (doughnut) "doughnut" else "pie"
            BOP_POP -> "ofPie"
            SCATTER -> if (bubbles) "bubble" else "scatter"
            SURFACE -> "surface"
            else -> "radar"
        }
        // Without height a surface is a contour, which DrawingML has a name of its own for.
        val flat = depth == null || kind.type == SURFACE && LE.i16(depth, 2) == 90
        val element = name + if (flat || name !in setOf("bar", "line", "area", "pie", "surface")) "Chart" else "3DChart"
        val pie = name == "pie" || name == "ofPie" || name == "doughnut"
        val varied = LE.u16(g.body, 16) and 1 != 0 && (pie || series.size == 1 && name in setOf("bar", "bubble"))

        sb.append("<c:$element>")
        when (name) {
            "bar" -> sb.append("<c:barDir val=\"${if (LE.u16(d, 4) and 1 != 0) "bar" else "col"}\"/>")
            "ofPie" -> sb.append("<c:ofPieType val=\"${if (LE.u8(d, 0) == 2) "bar" else "pie"}\"/>")
            "scatter" -> sb.append("<c:scatterStyle val=\"lineMarker\"/>")
            "radar" -> sb.append("<c:radarStyle val=\"${if (kind.type == RADAR_AREA) "filled" else "marker"}\"/>")
            "surface" -> sb.append(flag("wireframe", LE.u16(d, 0) and 1 == 0))
        }
        if (name == "bar" || name == "line" || name == "area") {
            val plain = if (name == "bar" && (flat || LE.u16(depth!!, 12) and 2 != 0)) "clustered" else "standard"
            sb.append("<c:grouping val=\"${if (stacking and 3 == 3) "percentStacked" else if (stacked) "stacked" else plain}\"/>")
        }
        if (name != "surface") sb.append(flag("varyColors", varied))
        val common = g.all(DATA_FORMAT)
        val style = Style(name, flat, stacked, varied, kind.type == RADAR_AREA)
        for (s in series) sb.append(series(s, style, common, all, texts))

        when (name) {
            "bar" -> {
                sb.append("<c:gapWidth val=\"${LE.u16(d, 2).coerceIn(0, 500)}\"/>")
                if (flat) {
                    sb.append("<c:overlap val=\"${LE.i16(d, 0).coerceIn(-100, 100)}\"/>")
                    groupLines(g, 2)?.let { sb.append("<c:serLines>${it}</c:serLines>") }
                } else {
                    sb.append("<c:gapDepth val=\"${LE.u16(depth!!, 10).coerceIn(0, 500)}\"/>")
                }
            }
            "line", "area" -> {
                groupLines(g, 0)?.let { sb.append("<c:dropLines>$it</c:dropLines>") }
                if (!flat) sb.append("<c:gapDepth val=\"${LE.u16(depth!!, 10).coerceIn(0, 500)}\"/>")
                if (name == "line" && flat) {
                    groupLines(g, 1)?.let { sb.append("<c:hiLowLines>$it</c:hiLowLines>") }
                    val bars = g.all(DROP_BAR)
                    if (bars.size == 2) {
                        sb.append("<c:upDownBars><c:gapWidth val=\"${LE.u16(bars[0].body, 0).coerceIn(0, 500)}\"/>")
                        sb.append("<c:upBars>${frame(bars[0], Colors.WHITE)}</c:upBars><c:downBars>${frame(bars[1], Colors.BLACK)}</c:downBars></c:upDownBars>")
                    }
                    sb.append("<c:marker val=\"1\"/>")
                }
            }
            "pie" -> if (flat) sb.append("<c:firstSliceAng val=\"${LE.u16(d, 0).coerceIn(0, 360)}\"/>")
            "doughnut" -> sb.append("<c:firstSliceAng val=\"${LE.u16(d, 0).coerceIn(0, 360)}\"/><c:holeSize val=\"${LE.u16(d, 2).coerceIn(10, 90)}\"/>")
            "ofPie" -> {
                sb.append("<c:gapWidth val=\"${LE.u16(d, 10).coerceIn(0, 500)}\"/>")
                when (if (LE.u8(d, 1) != 0) -1 else LE.u16(d, 2)) {
                    0 -> sb.append("<c:splitType val=\"pos\"/><c:splitPos val=\"${LE.i16(d, 4)}\"/>")
                    1 -> LE.f64(d, 12).takeIf { it.isFinite() }?.let { sb.append("<c:splitType val=\"val\"/><c:splitPos val=\"$it\"/>") }
                    2 -> sb.append("<c:splitType val=\"percent\"/><c:splitPos val=\"${LE.i16(d, 6)}\"/>")
                    3 -> g.first(BOP_POP_CUSTOM)?.let { sb.append("<c:splitType val=\"cust\"/><c:custSplit>${customSplit(it.body)}</c:custSplit>") }
                }
                sb.append("<c:secondPieSize val=\"${LE.i16(d, 8).coerceIn(5, 200)}\"/>")
                groupLines(g, 2)?.let { sb.append("<c:serLines>$it</c:serLines>") }
            }
            "bubble" -> {
                sb.append("<c:bubbleScale val=\"${LE.u16(d, 0).coerceIn(0, 300)}\"/>").append(flag("showNegBubbles", LE.u16(d, 4) and 2 != 0))
                sb.append("<c:sizeRepresents val=\"${if (LE.u16(d, 2) == 2) "w" else "area"}\"/>")
            }
        }
        if (!pie) for (id in axes.take(if (name == "surface" || name == "line" && !flat) 3 else 2)) sb.append("<c:axId val=\"$id\"/>")
        return sb.append("</c:$element>").toString()
    }

    /** The format of the lines of kind [id] that go with a chart group, such as drop lines. */
    private fun groupLines(g: XlsChartRecord, id: Int): String? = g.all(CRT_LINE).firstOrNull { LE.u16(it.body, 0) == id }
        ?.let { "<c:spPr>" + line(g.after(it, LINE_FORMAT)?.body, Colors.BLACK) + "</c:spPr>" }

    // ---------------------------------------------------------------- series

    private class Style(val name: String, val flat: Boolean, val stacked: Boolean, val varied: Boolean, val filled: Boolean) {
        val lines = name == "line" && flat || name == "scatter" || name == "radar" && !filled
        val pie = name == "pie" || name == "ofPie" || name == "doughnut"
    }

    private fun series(s: Series, style: Style, common: List<XlsChartRecord>, all: List<Series>, texts: List<XlsChartRecord>): String {
        val r = s.record
        val formats = r.all(DATA_FORMAT)
        val own = formats.filter { LE.u16(it.body, 0) == WHOLE } + common
        val look = Look(own)
        val xy = style.name == "scatter" || style.name == "bubble"
        val values = data(s, 1, LE.u16(r.body, 6))
        val sb = StringBuilder("<c:ser><c:idx val=\"${s.index}\"/><c:order val=\"${s.order}\"/>")
        sb.append(name(r))

        fun paint(l: Look, i: Int, point: Boolean): String {
            if (style.lines) return "<c:spPr>${line(l.line, auto(AUTO_LINES, i))}</c:spPr>"
            val fill = fill(l.area, auto(AUTO_FILLS, i))
            return "<c:spPr>$fill${line(l.line, Colors.BLACK)}</c:spPr>".takeIf { style.name != "surface" || point } ?: ""
        }
        sb.append(paint(look, s.order, false))
        val invert = look.area?.first?.let { LE.u16(it, 10) and 2 != 0 } == true
        if (style.name == "bar" || style.name == "bubble") sb.append(flag("invertIfNegative", invert))
        if (style.pie && look.explosion > 0) sb.append("<c:explosion val=\"${look.explosion}\"/>")
        if (style.lines) sb.append(marker(look, s.order))
        if (style.name == "surface") return sb.append(categories(s, false)).append(numbers("val", values)).append("</c:ser>").toString()

        val points = formats.filter { LE.u16(it.body, 0) != WHOLE }.associateBy { LE.u16(it.body, 0) }
        val colored = if (style.varied) (0 until values.size.coerceAtMost(MAX_VARIED)).toSet() else emptySet()
        if (style.name != "area" && !style.filled) for (i in (points.keys + colored).sorted()) {
            val p = Look(listOfNotNull(points[i]) + own)
            val n = if (style.varied) i else s.order
            sb.append("<c:dPt><c:idx val=\"$i\"/>")
            if (style.name == "bar" || style.name == "bubble") sb.append(flag("invertIfNegative", invert))
            if (style.lines) sb.append(marker(p, n))
            if (style.pie && p.explosion > 0) sb.append("<c:explosion val=\"${p.explosion}\"/>")
            sb.append(paint(p, n, true)).append("</c:dPt>")
        }
        // The slice that stands for the second plot comes after the last point.
        if (style.name == "ofPie" && style.varied && values.size !in points) sb.append("<c:dPt><c:idx val=\"${values.size}\"/>${paint(look, values.size, true)}</c:dPt>")
        sb.append(labels(s, look, points, style, texts))
        if (!style.pie && style.name != "radar") for (t in all) {
            val trend = t.record.first(SER_AUX_TREND) ?: continue
            if (t.record.first(SER_PARENT)?.let { LE.u16(it.body, 0) - 1 } == s.index) sb.append(trendline(t, trend.body))
        }
        if (style.flat && !style.pie && style.name != "radar") sb.append(errorBars(all.filter { t -> t.record.first(SER_PARENT)?.let { LE.u16(it.body, 0) - 1 } == s.index }, style.name))
        sb.append(categories(s, xy)).append(numbers(if (xy) "yVal" else "val", values))
        when (style.name) {
            "bubble" -> sb.append(numbers("bubbleSize", data(s, 3, LE.u16(r.body, 10)))).append("<c:bubble3D val=\"0\"/>")
            "line", "scatter" -> sb.append(flag("smooth", look.smooth))
            "bar" -> if (!style.flat) look.shape?.let { sb.append("<c:shape val=\"${barShape(it)}\"/>") }
        }
        return sb.append("</c:ser>").toString()
    }

    private fun barShape(d: ByteArray): String {
        val round = LE.u8(d, 0) != 0
        return when (LE.u8(d, 1)) {
            0 -> if (round) "cylinder" else "box"
            1 -> if (round) "cone" else "pyramid"
            else -> if (round) "coneToMax" else "pyramidToMax"
        }
    }

    /** The points in the second plot: a bit for each, the first in the highest place, and one more at the end. */
    private fun customSplit(d: ByteArray): String {
        val bits = (d.size - 2) * 8
        val points = LE.u16(d, 0) - 1
        val unused = bits - points - 1
        if (unused < 0) return ""
        return (0 until points).filter { i -> LE.u8(d, 2 + (unused + i) / 8) shr (7 - (unused + i) % 8) and 1 != 0 }.joinToString("") { "<c:secondPiePt val=\"$it\"/>" }
    }

    /** Each side of the error bars of a series is a series of its own in [parts]. */
    private fun errorBars(parts: List<Series>, chart: String): String {
        val sides = parts.mapNotNull { p -> p.record.first(SER_AUX_ERR_BAR)?.body?.takeIf { it.size >= 14 }?.let { LE.u8(it, 0) to (p to it) } }.toMap()
        val sb = StringBuilder()
        for ((direction, first) in listOf("x" to 1, "y" to 3)) {
            val plus = sides[first]
            val minus = sides[first + 1]
            val (part, d) = plus ?: minus ?: continue
            val kind = when (LE.u8(d, 1)) {
                1 -> "percentage"
                3 -> "stdDev"
                4 -> "cust"
                5 -> "stdErr"
                else -> "fixedVal"
            }
            sb.append("<c:errBars>")
            if (chart != "bar" && chart != "line") sb.append("<c:errDir val=\"$direction\"/>")
            sb.append("<c:errBarType val=\"${if (plus != null && minus != null) "both" else if (plus != null) "plus" else "minus"}\"/><c:errValType val=\"$kind\"/>")
            sb.append(flag("noEndCap", LE.u8(d, 2) == 0))
            if (kind == "cust") {
                for ((name, side) in listOf("plus" to plus, "minus" to minus)) side?.let { (s, _) -> sb.append(numbers(name, data(s, 1, LE.u16(s.record.body, 6)))) }
            } else if (kind != "stdErr") {
                LE.f64(d, 4).takeIf { it.isFinite() }?.let { sb.append("<c:val val=\"$it\"/>") }
            }
            sb.append("<c:spPr>${line(Look(part.record.all(DATA_FORMAT)).line, Colors.BLACK)}</c:spPr></c:errBars>")
        }
        return sb.toString()
    }

    private fun trendline(t: Series, d: ByteArray): String {
        val order = LE.u8(d, 1)
        val type = when (LE.u8(d, 0)) {
            1 -> "exp"
            2 -> "log"
            3 -> "power"
            4 -> "movingAvg"
            else -> if (order < 2) "linear" else "poly"
        }
        val sb = StringBuilder("<c:trendline>")
        seriesText(t.record)?.takeIf { it.isNotEmpty() }?.let { sb.append("<c:name>${esc(it)}</c:name>") }
        sb.append("<c:spPr>${line(Look(t.record.all(DATA_FORMAT)).line, Colors.BLACK)}</c:spPr><c:trendlineType val=\"$type\"/>")
        if (type == "poly") sb.append("<c:order val=\"${order.coerceIn(2, 6)}\"/>")
        if (type == "movingAvg") return sb.append("<c:period val=\"${order.coerceAtLeast(2)}\"/></c:trendline>").toString()
        for ((n, at) in listOf("forward" to 12, "backward" to 20)) LE.f64(d, at).takeIf { it.isFinite() && it > 0 }?.let { sb.append("<c:$n val=\"$it\"/>") }
        LE.f64(d, 2).takeIf { it.isFinite() && type in setOf("linear", "poly", "exp") }?.let { sb.append("<c:intercept val=\"$it\"/>") }
        return sb.append(flag("dispRSqr", LE.u8(d, 11) != 0)).append(flag("dispEq", LE.u8(d, 10) != 0)).append("</c:trendline>").toString()
    }

    // ---------------------------------------------------------------- data

    private class Data(
        val formula: String?,
        /** The innermost level last. */
        val levels: List<List<ChartCell>>,
        val format: String?,
    ) {
        val points: List<ChartCell> get() = levels.lastOrNull().orEmpty()
        val size: Int get() = points.size
    }

    /** What a part of a series refers to: [kind] 0 for its name, then values, categories and bubble sizes. */
    private fun source(owner: XlsChartRecord, kind: Int) = owner.children.firstOrNull { it.type == BRAI && LE.u8(it.body, 0) == kind }?.body

    private fun formula(d: ByteArray?): String? =
        if (d == null || LE.u8(d, 1) != 2 || LE.u16(d, 6) == 0) null else book.formula(d, 8, LE.u16(d, 6))

    /** [f] as a chart part holds it: names are said to be of this file, and several ranges are in parentheses. */
    private fun reference(f: String): String = when {
        '!' !in f && !f.startsWith("#") -> "[0]!$f"
        "," in f.replace(QUOTED, "") && !f.startsWith("(") -> "($f)"
        else -> f
    }

    private fun data(s: Series, kind: Int, count: Int): Data {
        val d = source(s.record, kind)
        val f = formula(d)
        val kept = cache[kind]?.get(s.index)
        val found = if (f == null) null else fromCells(f, count)
        val levels = when {
            kept != null && (found?.size ?: 0) < 2 -> listOf(List(maxOf(count, kept.keys.max() + 1).coerceAtMost(MAX_POINTS)) { kept[it] ?: ChartCell("", null, null) })
            else -> found.orEmpty()
        }
        val id = d?.let { LE.u16(it, 4) } ?: 0
        val format = id.takeIf { it != 0 }?.let { book.numberFormat(it) } ?: found?.lastOrNull()?.firstNotNullOfOrNull { it.format }
        return Data(f?.let { reference(it) }, levels, format)
    }

    private fun fromCells(f: String, count: Int): List<List<ChartCell>>? {
        val down = cells.levels(f, false)
        // Categories in several rows are levels too, when as many points as there are lie across.
        val found = if (down != null && count > 0 && down.last().size != count) cells.levels(f, true)?.takeIf { it.last().size == count } ?: down else down
        return found?.map { l -> if (count in 1 until l.size) l.take(count) else l }
    }

    private fun numbers(tag: String, data: Data): String {
        if (data.formula == null && data.size == 0) return ""
        val body = numberCache(data)
        return "<c:$tag>" + (if (data.formula == null) "<c:numLit>$body</c:numLit>"
        else "<c:numRef><c:f>${esc(data.formula)}</c:f><c:numCache>$body</c:numCache></c:numRef>") + "</c:$tag>"
    }

    private fun numberCache(data: Data) = "<c:formatCode>${esc(data.format ?: "General")}</c:formatCode><c:ptCount val=\"${data.size}\"/>" +
        points(data.points) { c -> c.number?.let { XlsFormulas.number(it) } }

    private fun points(cells: List<ChartCell>, text: (ChartCell) -> String?): String {
        val sb = StringBuilder()
        cells.forEachIndexed { i, c -> text(c)?.takeIf { it.isNotEmpty() }?.let { sb.append("<c:pt idx=\"$i\"><c:v>${esc(it)}</c:v></c:pt>") } }
        return sb.toString()
    }

    private fun shown(c: ChartCell): String = c.text.ifEmpty { c.number?.let { XlsFormulas.number(it) } ?: "" }

    private fun categories(s: Series, xy: Boolean): String {
        val data = data(s, 2, LE.u16(s.record.body, 4))
        val tag = if (xy) "xVal" else "cat"
        if (data.formula == null && data.size == 0) return ""
        if (data.levels.size > 1 && data.formula != null && !xy) {
            val levels = data.levels.reversed().joinToString("") { l -> "<c:lvl>" + points(l, ::shown) + "</c:lvl>" }
            return "<c:cat><c:multiLvlStrRef><c:f>${esc(data.formula)}</c:f><c:multiLvlStrCache><c:ptCount val=\"${data.size}\"/>$levels</c:multiLvlStrCache></c:multiLvlStrRef></c:cat>"
        }
        if (data.points.none { it.number == null && it.text.isNotEmpty() } && data.points.any { it.number != null }) return numbers(tag, data)
        val body = "<c:ptCount val=\"${data.size}\"/>" + points(data.points, ::shown)
        return "<c:$tag>" + (if (data.formula == null) "<c:strLit>$body</c:strLit>"
        else "<c:strRef><c:f>${esc(data.formula)}</c:f><c:strCache>$body</c:strCache></c:strRef>") + "</c:$tag>"
    }

    /** The text kept for the name of a series or for a label. */
    private fun seriesText(owner: XlsChartRecord): String? =
        owner.first(SERIES_TEXT)?.body?.let { book.string(it, LE.u8(it, 2), 4) }

    private fun name(owner: XlsChartRecord): String = textSource(owner, "<c:tx><c:v>", "</c:v></c:tx>") ?: ""

    /** A text as a reference to a cell, or between [open] and [close] when it is the text itself; null without one. */
    private fun textSource(owner: XlsChartRecord, open: String, close: String): String? {
        val f = formula(source(owner, 0))
        val text = seriesText(owner) ?: f?.let { cells.read(it, false)?.joinToString(" ") { c -> shown(c) } }
        if (f == null) return text?.takeIf { it.isNotEmpty() }?.let { open + esc(it) + close }
        val kept = text?.let { "<c:strCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>${esc(it)}</c:v></c:pt></c:strCache>" } ?: ""
        return "<c:tx><c:strRef><c:f>${esc(reference(f))}</c:f>$kept</c:strRef></c:tx>"
    }

    // ---------------------------------------------------------------- data labels

    /** What a text belongs to: the chart (1), the value axis (2), the categories (3), a series or point (4). */
    private fun linkedTo(text: XlsChartRecord): Int = text.first(OBJECT_LINK)?.let { LE.u16(it.body, 0) } ?: 0

    private fun label(text: XlsChartRecord): Label {
        val f = LE.u16(text.body, 24)
        val deleted = f and 0x40 != 0
        text.first(LABEL_CONTENTS)?.body?.let { d ->
            val e = LE.u16(d, 12)
            val separator = LE.u16(d, 14).takeIf { it in 1..100 }?.let { book.string(d, it, 17) }
            return Label(e and 4 != 0, e and 8 != 0, e and 2 != 0, e and 1 != 0, e and 16 != 0, deleted, text, separator)
        }
        val both = f and 0x0800 != 0
        return Label(f and 4 != 0, both || f and 0x1000 != 0, both || f and 0x4000 != 0, false, f and 0x2000 != 0, deleted, text)
    }

    private fun label(f: Int) = Label(f and 1 != 0, f and 6 != 0, f and 0x14 != 0, f and 0x40 != 0, f and 0x20 != 0)

    private fun labels(s: Series, look: Look, points: Map<Int, XlsChartRecord>, style: Style, texts: List<XlsChartRecord>): String {
        val linked = texts.filter { t -> linkedTo(t) == 4 && t.first(OBJECT_LINK)?.let { LE.u16(it.body, 2) } == s.index }
            .associateBy { LE.u16(it.first(OBJECT_LINK)!!.body, 4) }
        val whole = linked[WHOLE]?.let { label(it) } ?: look.label?.let { label(it) }
        val single = (linked.filterKeys { it != WHOLE }.mapValues { label(it.value) }.toMap()).toMutableMap()
        for ((i, p) in points) if (i !in single) Look(listOf(p)).label?.let { single[i] = label(it) }
        if (whole?.shows != true && single.values.none { it.shows }) return ""
        val sb = StringBuilder("<c:dLbls>")
        for ((i, l) in single.toSortedMap()) {
            sb.append("<c:dLbl><c:idx val=\"$i\"/>")
            if (l.shows) sb.append(labelBody(l, style, true)) else sb.append("<c:delete val=\"1\"/>")
            sb.append("</c:dLbl>")
        }
        return sb.append(labelBody(whole ?: label(0), style, false)).append("</c:dLbls>").toString()
    }

    private fun labelBody(l: Label, style: Style, point: Boolean): String {
        val sb = StringBuilder()
        val t = l.text
        // Text someone typed takes the place of the value.
        if (point && t != null && LE.u16(t.body, 24) and 0x10 == 0) seriesText(t)?.let { sb.append("<c:tx>${rich(t, it)}</c:tx>") }
        source(t ?: root, 0)?.takeIf { LE.u16(it, 2) and 1 != 0 }?.let { d ->
            sb.append("<c:numFmt formatCode=\"${esc(book.numberFormat(LE.u16(d, 4)) ?: "General")}\" sourceLinked=\"0\"/>")
        }
        t?.first(FRAME)?.let { sb.append(frame(it)) }
        t?.let { sb.append(textLook(font(it), textColor(it), rotation(LE.u16(it.body, 30)))) }
        // Excel refuses a file with a place the kind of chart does not have.
        val place = when (t?.let { LE.u16(it.body, 28) and 15 }) {
            1 -> "outEnd".takeIf { style.name == "bar" && !style.stacked || style.name == "pie" || style.name == "ofPie" }
            2 -> "inEnd".takeIf { style.name == "bar" || style.name == "pie" || style.name == "ofPie" }
            3 -> "ctr"
            4 -> "inBase".takeIf { style.name == "bar" }
            5 -> "t".takeIf { style.lines || style.name == "bubble" }
            6 -> "b".takeIf { style.lines || style.name == "bubble" }
            7 -> "l".takeIf { style.lines || style.name == "bubble" }
            8 -> "r".takeIf { style.lines || style.name == "bubble" }
            else -> null
        }
        if (place != null && style.flat && style.name in setOf("bar", "line", "scatter", "bubble", "pie", "ofPie")) sb.append("<c:dLblPos val=\"$place\"/>")
        sb.append(flag("showLegendKey", t != null && LE.u16(t.body, 24) and 2 != 0)).append(flag("showVal", l.value))
        sb.append(flag("showCatName", l.category)).append(flag("showSerName", l.series)).append(flag("showPercent", l.percent)).append(flag("showBubbleSize", l.bubble))
        l.separator?.let { sb.append("<c:separator>${esc(it)}</c:separator>") }
        return sb.toString()
    }

    // ---------------------------------------------------------------- axes

    private class Axis(val record: XlsChartRecord?) {
        val categories = record?.first(CAT_SER_RANGE)?.body
        val values = record?.first(VALUE_RANGE)?.body
        val tick = record?.first(TICK)?.body

        fun line(id: Int): ByteArray? = record?.all(AXIS_LINE)?.firstOrNull { LE.u16(it.body, 0) == id }?.let { record.after(it, LINE_FORMAT) }?.body

        /** The axis line itself can be left out. */
        val hasLine: Boolean get() = line(0)?.let { LE.u16(it, 4) != 5 || LE.u16(it, 8) and 4 != 0 } ?: true
        val reversed: Boolean get() = (categories?.let { LE.u16(it, 6) and 4 } ?: values?.let { LE.u16(it, 40) and 0x40 } ?: 0) != 0

        /** Others cross it at its end. */
        val crossedAtMax: Boolean get() = (categories?.let { LE.u16(it, 6) and 2 } ?: values?.let { LE.u16(it, 40) and 0x80 } ?: 0) != 0
    }

    private fun axes(p: XlsChartRecord, ids: List<Int>, secondary: Boolean): String {
        val groups = p.all(CHART_FORMAT)
        val kind = groups.firstNotNullOfOrNull { g -> g.children.firstOrNull { it.type in kinds } } ?: return ""
        if (kind.type == PIE || kind.type == BOP_POP) return ""
        val axes = (0..2).map { n -> Axis(p.all(AXIS).firstOrNull { LE.u16(it.body, 0) == n }) }
        val titles = p.all(TEXT).associateBy { linkedTo(it) }
        val depth = groups.firstNotNullOfOrNull { it.first(CHART_3D) }
        val lying = kind.type == BAR && LE.u16(kind.body, 4) and 1 != 0
        val (x, y, z) = axes
        fun side(crossed: Axis, low: String, high: String) = if (crossed.crossedAtMax != crossed.reversed) high else low
        val xSide = if (lying) side(y, "l", "r") else side(y, "b", "t")
        val ySide = if (x.record == null && secondary) if (lying) "t" else "r" else if (lying) side(x, "b", "t") else side(x, "l", "r")
        val sb = StringBuilder()
        sb.append(axis(x, if (kind.type == SCATTER) "valAx" else "catAx", ids[0], xSide, titles[3], ids[1], y, x))
        sb.append(axis(y, "valAx", ids[1], ySide, titles[2], ids[0], x, x))
        if (kind.type == SURFACE || kind.type == LINE && depth != null) sb.append(axis(z, "serAx", ids[2], "b", titles[7], ids[0], x, x))
        return sb.toString()
    }

    /** [other] is the axis this one crosses, by the number [cross]; [first] the one with the categories. */
    private fun axis(a: Axis, plain: String, id: Int, side: String, title: XlsChartRecord?, cross: Int, other: Axis, first: Axis): String {
        val date = a.record?.first(AXC_EXT)?.body?.takeIf { plain == "catAx" && LE.u16(it, 16) and 0x10 != 0 }
        val element = if (date != null) "dateAx" else plain
        val range = a.values
        val flags = range?.let { LE.u16(it, 40) } ?: 0x1F
        val log = range != null && flags and 0x20 != 0
        // The bounds of a logarithmic axis are powers of ten.
        fun value(at: Int, auto: Int): Double? =
            if (range == null || flags and auto != 0) null else LE.f64(range, at).let { if (log) 10.0.pow(it) else it }.takeIf { it.isFinite() }
        val titled = title(title, automatic = false)
        val tick = a.tick
        val labels = tick?.let { LE.u8(it, 2) } ?: 3
        val deleted = a.record == null || labels == 0 && !a.hasLine && titled == null

        val sb = StringBuilder("<c:$element><c:axId val=\"$id\"/><c:scaling>")
        if (log) sb.append("<c:logBase val=\"10\"/>")
        sb.append("<c:orientation val=\"${if (a.reversed) "maxMin" else "minMax"}\"/>")
        value(8, 2)?.let { sb.append("<c:max val=\"$it\"/>") }
        value(0, 1)?.let { sb.append("<c:min val=\"$it\"/>") }
        sb.append("</c:scaling>").append(flag("delete", deleted)).append("<c:axPos val=\"$side\"/>")
        a.line(1)?.let { sb.append("<c:majorGridlines><c:spPr>${line(it, Colors.BLACK)}</c:spPr></c:majorGridlines>") }
        a.line(2)?.let { sb.append("<c:minorGridlines><c:spPr>${line(it, Colors.BLACK)}</c:spPr></c:minorGridlines>") }
        sb.append(titled ?: "")
        val format = a.record?.first(I_FMT)?.let { book.numberFormat(LE.u16(it.body, 0)) }
        sb.append("<c:numFmt formatCode=\"${esc(format ?: "General")}\" sourceLinked=\"${if (format == null) 1 else 0}\"/>")
        fun mark(at: Int, default: Int) = listOf("none", "in", "out", "cross")[(tick?.let { LE.u8(it, at) } ?: default).coerceIn(0, 3)]
        sb.append("<c:majorTickMark val=\"${mark(0, 2)}\"/><c:minorTickMark val=\"${mark(1, 0)}\"/>")
        sb.append("<c:tickLblPos val=\"${listOf("none", "low", "high", "nextTo")[labels.coerceIn(0, 3)]}\"/>")
        sb.append("<c:spPr>").append(if (a.hasLine) line(a.line(0)?.takeIf { LE.u16(it, 4) != 5 }, Colors.BLACK) else "<a:ln><a:noFill/></a:ln>").append("</c:spPr>")
        sb.append(textLook(font(a.record), tick?.takeIf { LE.u16(it, 24) and 1 == 0 }?.let { rgb(it, 0 + 4) } ?: Colors.BLACK, tick?.let { tickRotation(it) }))
        sb.append("<c:crossAx val=\"$cross\"/>")
        val at = when {
            other.crossedAtMax -> null
            other.categories != null -> LE.i16(other.categories, 0).takeIf { it > 1 }?.toString()
            other.values != null && LE.u16(other.values, 40) and 0x10 == 0 ->
                LE.f64(other.values, 32).let { if (LE.u16(other.values, 40) and 0x20 != 0) 10.0.pow(it) else it }.takeIf { it.isFinite() }?.toString()
            else -> null
        }
        sb.append(if (at != null) "<c:crossesAt val=\"$at\"/>" else "<c:crosses val=\"${if (other.crossedAtMax) "max" else "autoZero"}\"/>")
        when (element) {
            "valAx" -> {
                val between = first.categories?.let { LE.u16(it, 6) and 1 != 0 } ?: false
                sb.append("<c:crossBetween val=\"${if (between) "between" else "midCat"}\"/>")
                value(16, 4)?.takeIf { it > 0 }?.let { sb.append("<c:majorUnit val=\"$it\"/>") }
                value(24, 8)?.takeIf { it > 0 }?.let { sb.append("<c:minorUnit val=\"$it\"/>") }
                a.record?.first(Y_MULT)?.body?.let { m ->
                    val unit = UNITS.getOrNull(LE.i16(m, 4))
                    val own = LE.f64(m, 6).takeIf { LE.i16(m, 4) == -1 && it.isFinite() && it > 0 }
                    val shown = if (LE.u16(m, 14) and 2 != 0) "<c:dispUnitsLbl/>" else ""
                    if (unit != null) sb.append("<c:dispUnits><c:builtInUnit val=\"$unit\"/>$shown</c:dispUnits>")
                    else if (own != null) sb.append("<c:dispUnits><c:custUnit val=\"$own\"/>$shown</c:dispUnits>")
                }
            }
            "dateAx" -> {
                val f = LE.u16(date!!, 16)
                sb.append(flag("auto", f and 0x80 != 0)).append("<c:lblOffset val=\"100\"/>")
                fun unit(at: Int) = listOf("days", "months", "years").getOrElse(LE.u16(date, at)) { "days" }
                if (f and 0x20 == 0) sb.append("<c:baseTimeUnit val=\"${unit(12)}\"/>")
                if (f and 4 == 0 && LE.u16(date, 4) > 0) sb.append("<c:majorUnit val=\"${LE.u16(date, 4)}\"/><c:majorTimeUnit val=\"${unit(6)}\"/>")
                if (f and 8 == 0 && LE.u16(date, 8) > 0) sb.append("<c:minorUnit val=\"${LE.u16(date, 8)}\"/><c:minorTimeUnit val=\"${unit(10)}\"/>")
            }
            else -> {
                if (element == "catAx") sb.append(flag("auto", a.record?.first(AXC_EXT)?.let { LE.u16(it.body, 16) and 0x80 != 0 } ?: true)).append("<c:lblAlgn val=\"ctr\"/><c:lblOffset val=\"100\"/>")
                a.categories?.let { c ->
                    LE.i16(c, 2).takeIf { it > 1 }?.let { sb.append("<c:tickLblSkip val=\"$it\"/>") }
                    LE.i16(c, 4).takeIf { it > 1 }?.let { sb.append("<c:tickMarkSkip val=\"$it\"/>") }
                }
                if (element == "catAx") sb.append("<c:noMultiLvlLbl val=\"0\"/>")
            }
        }
        return sb.append("</c:$element>").toString()
    }

    private fun view3D(d: ByteArray): String {
        val f = LE.u16(d, 12)
        val pie = f and 0x10 == 0
        val sb = StringBuilder("<c:view3D><c:rotX val=\"${LE.i16(d, 2).coerceIn(-90, 90)}\"/>")
        if (!pie && f and 4 == 0) sb.append("<c:hPercent val=\"${LE.u16(d, 6).coerceIn(5, 500)}\"/>")
        sb.append("<c:rotY val=\"${LE.i16(d, 0).coerceIn(0, 360)}\"/>")
        if (!pie) sb.append("<c:depthPercent val=\"${LE.i16(d, 8).coerceIn(20, 2000)}\"/>")
        sb.append(flag("rAngAx", !pie && f and 1 == 0))
        return sb.append("<c:perspective val=\"${LE.i16(d, 4).coerceIn(0, 240)}\"/></c:view3D>").toString()
    }

    private fun legend(l: XlsChartRecord, series: List<Series>): String {
        val d = l.body
        val side = when (LE.u8(d, 16)) {
            0 -> "b"
            1 -> "tr"
            2 -> "t"
            3 -> "r"
            4 -> "l"
            // Put by hand, or written by Excel 2007 on: the side it is nearest to. The chart is 4000 units each way.
            else -> {
                val x = LE.i32(d, 0) + LE.i32(d, 8) / 2
                val y = LE.i32(d, 4) + LE.i32(d, 12) / 2
                if (LE.u16(d, 18) and 0x10 != 0) if (x < 2000) "l" else "r" else if (y < 2000) "t" else "b"
            }
        }
        val sb = StringBuilder("<c:legend><c:legendPos val=\"$side\"/>")
        val gone = series.flatMapIndexed { i, s ->
            s.record.all(LEGEND_EXCEPTION).filter { LE.u16(it.body, 2) and 1 != 0 }.map { e -> LE.u16(e.body, 0).let { if (it == WHOLE) i else it } }
        }
        for (i in gone.distinct().sorted()) sb.append("<c:legendEntry><c:idx val=\"$i\"/><c:delete val=\"1\"/></c:legendEntry>")
        sb.append("<c:overlay val=\"0\"/>")
        l.first(FRAME)?.let { sb.append(frame(it)) }
        l.first(TEXT)?.let { t -> font(t)?.let { sb.append(textLook(it, textColor(t))) } }
        return sb.append("</c:legend>").toString()
    }

    // ---------------------------------------------------------------- text

    /** The title [t]; [automatic] when one without text of its own shows the name of the only series. */
    private fun title(t: XlsChartRecord?, automatic: Boolean): String? {
        t ?: return null
        val flags = LE.u16(t.body, 24)
        if (flags and 0x40 != 0) return null
        val linked = formula(source(t, 0)) != null
        val text = seriesText(t)?.takeIf { it.isNotBlank() }
        val tx = when {
            linked -> textSource(t, "", "") ?: return null
            text != null -> "<c:tx>${rich(t, text)}</c:tx>"
            automatic && flags and 0x10 != 0 -> ""
            else -> return null
        }
        val look = if (text != null && !linked) "" else textLook(font(t), textColor(t), rotation(LE.u16(t.body, 30)))
        return "<c:title>$tx<c:overlay val=\"0\"/>${t.first(FRAME)?.let { frame(it) } ?: ""}$look</c:title>"
    }

    private fun rich(t: XlsChartRecord, text: String): String {
        val font = font(t)
        val color = textColor(t)
        return "<c:rich>${rotation(LE.u16(t.body, 30))}<a:lstStyle/>" + text.replace("\r\n", "\n").split('\n', '\r').joinToString("") { line ->
            "<a:p><a:pPr>${fontLook("defRPr", font, color)}</a:pPr><a:r>${fontLook("rPr", font, color)}<a:t>${esc(line)}</a:t></a:r></a:p>"
        } + "</c:rich>"
    }

    private fun font(owner: XlsChartRecord?): XlsFont? {
        val i = LE.u16(owner?.first(FONT_X)?.body ?: return null, 0)
        return if (i > book.fontCount) fonts.getOrNull(i - book.fontCount - 1) else if (i == 0) null else book.font(i)
    }

    private fun textColor(t: XlsChartRecord): Int = if (LE.u16(t.body, 24) and 1 != 0) Colors.BLACK else rgb(t.body, 4)

    private fun textLook(font: XlsFont?, color: Int, rotation: String? = null): String =
        "<c:txPr>${rotation ?: "<a:bodyPr/>"}<a:lstStyle/><a:p><a:pPr>${fontLook("defRPr", font, color)}</a:pPr><a:endParaRPr lang=\"en-US\"/></a:p></c:txPr>"

    private fun fontLook(tag: String, f: XlsFont?, color: Int): String {
        val look = if (f == null) "" else " sz=\"${(f.sizePt * scale * 100).roundToInt().coerceIn(100, 400000)}\" b=\"${if (f.bold) 1 else 0}\" i=\"${if (f.italic) 1 else 0}\"" +
            (if (f.underline) " u=\"sng\"" else "") + if (f.strike) " strike=\"sngStrike\"" else ""
        val face = f?.name?.takeIf { it.isNotEmpty() }?.let { "<a:latin typeface=\"${esc(it)}\"/>" } ?: ""
        return "<a:$tag$look>${solid(color)}$face</a:$tag>"
    }

    /** Text turned by [trot]: to 90 degrees up, then to 90 down (91 to 180), or letters below each other (255). */
    private fun rotation(trot: Int): String = when (trot) {
        in 1..90 -> "<a:bodyPr rot=\"${-trot * 60000}\" vert=\"horz\"/>"
        in 91..180 -> "<a:bodyPr rot=\"${(trot - 90) * 60000}\" vert=\"horz\"/>"
        255 -> "<a:bodyPr rot=\"0\" vert=\"wordArtVert\"/>"
        else -> "<a:bodyPr rot=\"0\" vert=\"horz\"/>"
    }

    private fun tickRotation(d: ByteArray): String? {
        val f = LE.u16(d, 24)
        if (f and 0x20 != 0) return null
        return when (f shr 2 and 7) {
            1 -> rotation(255)
            2 -> rotation(90)
            3 -> rotation(180)
            else -> rotation(LE.u16(d, 28))
        }
    }

    // ---------------------------------------------------------------- lines and fills

    private fun rgb(d: ByteArray, at: Int) = Colors.rgb(LE.u8(d, at), LE.u8(d, at + 1), LE.u8(d, at + 2))

    private fun auto(colors: IntArray, i: Int): Int = book.color(colors[i.mod(colors.size)]) ?: Colors.BLACK

    private fun solid(color: Int) = "<a:solidFill><a:srgbClr val=\"${hex(color)}\"/></a:solidFill>"

    /** A Frame or DropBar record: the fill and the line around it; [auto] is the fill when that is left to Excel. */
    private fun frame(f: XlsChartRecord, auto: Int? = null): String {
        val look = Look(listOf(f))
        val fill = look.area?.let { fill(it, auto ?: rgb(it.first, 0)) } ?: "<a:noFill/>"
        return "<c:spPr>$fill${line(look.line, Colors.BLACK)}</c:spPr>"
    }

    private fun line(d: ByteArray?, auto: Int): String {
        if (d == null || LE.u16(d, 8) and 1 != 0) return "<a:ln w=\"12700\">${solid(auto)}</a:ln>"
        val style = LE.u16(d, 4)
        if (style == 5) return "<a:ln><a:noFill/></a:ln>"
        val width = when (LE.i16(d, 6)) {
            -1 -> 3175
            0 -> 12700
            1 -> 25400
            else -> 38100
        }
        val dash = listOf(null, "dash", "sysDot", "dashDot", "lgDashDotDot").getOrNull(style)
        return "<a:ln w=\"$width\">${solid(rgb(d, 0))}${dash?.let { "<a:prstDash val=\"$it\"/>" } ?: ""}</a:ln>"
    }

    /** An AreaFormat record with the GelFrame that may refine it. */
    private fun fill(area: Pair<ByteArray, ByteArray?>?, auto: Int): String {
        val (d, gel) = area ?: return solid(auto)
        if (LE.u16(d, 10) and 1 != 0 && LE.u16(d, 8) != 0) return solid(auto)
        val pattern = LE.u16(d, 8)
        if (pattern == 0) return "<a:noFill/>"
        val plain = if (pattern == 1) rgb(d, 0) else Colors.mix(rgb(d, 0), rgb(d, 4), 0.5f)
        val more = gel?.let { shapeProperties(it) } ?: return solid(plain)
        val from = more[0x181]?.let { shapeColor(it) }
        val to = more[0x183]?.let { shapeColor(it) }
        return when (more[0x180] ?: 0) {
            0 -> solid(from ?: plain)
            in 4..8 -> if (from == null || to == null) solid(from ?: plain) else {
                "<a:gradFill rotWithShape=\"1\"><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"${hex(from)}\"/></a:gs>" +
                    "<a:gs pos=\"100000\"><a:srgbClr val=\"${hex(to)}\"/></a:gs></a:gsLst><a:lin ang=\"5400000\" scaled=\"0\"/></a:gradFill>"
            }
            else -> solid(plain)
        }
    }

    /** The simple properties of an OfficeArtFOPT, by number. */
    private fun shapeProperties(d: ByteArray): Map<Int, Int> =
        (0 until (LE.u16(d, 0) shr 4)).filter { 8 + it * 6 + 6 <= d.size }.associate { i -> LE.u16(d, 8 + i * 6) and 0x3FFF to LE.i32(d, 10 + i * 6) }

    private fun shapeColor(v: Int): Int? = when {
        v ushr 24 and 0x08 != 0 -> book.color(v and 0xFF)
        v ushr 24 and 0x10 != 0 -> null
        else -> Colors.rgb(v and 0xFF, v shr 8 and 0xFF, v shr 16 and 0xFF)
    }

    private fun marker(l: Look, i: Int): String {
        val d = l.marker
        val auto = d == null || LE.u16(d, 10) and 1 != 0
        val kind = if (auto) AUTO_MARKERS[i.mod(AUTO_MARKERS.size)] else LE.u16(d!!, 8)
        val symbol = MARKERS.getOrNull(kind) ?: "none"
        if (symbol == "none") return "<c:marker><c:symbol val=\"none\"/></c:marker>"
        val size = d?.let { (LE.i32(it, 16) / 20f).roundToInt() }?.takeIf { it > 0 } ?: 5
        val color = auto(AUTO_LINES, i)
        val flags = d?.let { LE.u16(it, 10) } ?: 0
        val fill = if (auto) solid(color) else if (flags and 0x10 != 0) "<a:noFill/>" else solid(rgb(d!!, 4))
        val line = if (auto) solid(color) else if (flags and 0x20 != 0) "<a:noFill/>" else solid(rgb(d!!, 0))
        return "<c:marker><c:symbol val=\"$symbol\"/><c:size val=\"${size.coerceIn(2, 72)}\"/><c:spPr>$fill<a:ln>$line</a:ln></c:spPr></c:marker>"
    }

    private fun flag(name: String, on: Boolean) = "<c:$name val=\"${if (on) 1 else 0}\"/>"

    companion object {
        private const val C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
        private const val A = "http://schemas.openxmlformats.org/drawingml/2006/main"
        private const val R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

        /** Said of the point a format or label is for when that is the whole series. */
        private const val WHOLE = 0xFFFF
        private const val MAX_POINTS = 32_000
        private const val MAX_VARIED = 1000

        private val QUOTED = Regex("'[^']*'")

        /** Colors of the workbook's palette that series take one after the other. */
        private val AUTO_FILLS = ((24..63) + (8..23)).toIntArray()
        private val AUTO_LINES = ((32..62) + (8..31) + 63).toIntArray()

        private val MARKERS = listOf("none", "square", "diamond", "triangle", "x", "star", "dot", "dash", "circle", "plus")
        private val AUTO_MARKERS = intArrayOf(2, 1, 3, 4, 5, 8, 9, 6, 7)
        private val UNITS = listOf(
            null, "hundreds", "thousands", "tenThousands", "hundredThousands", "millions", "tenMillions", "hundredMillions", "billions", "trillions",
        )

        private const val CHART = 0x1002
        private const val SERIES = 0x1003
        private const val DATA_FORMAT = 0x1006
        private const val LINE_FORMAT = 0x1007
        private const val MARKER_FORMAT = 0x1009
        private const val AREA_FORMAT = 0x100A
        private const val PIE_FORMAT = 0x100B
        private const val ATTACHED_LABEL = 0x100C
        private const val SERIES_TEXT = 0x100D
        private const val CHART_FORMAT = 0x1014
        private const val LEGEND = 0x1015
        private const val BAR = 0x1017
        private const val LINE = 0x1018
        private const val PIE = 0x1019
        private const val AREA = 0x101A
        private const val SCATTER = 0x101B
        private const val CRT_LINE = 0x101C
        private const val AXIS = 0x101D
        private const val TICK = 0x101E
        private const val VALUE_RANGE = 0x101F
        private const val CAT_SER_RANGE = 0x1020
        private const val AXIS_LINE = 0x1021
        private const val DEFAULT_TEXT = 0x1024
        private const val TEXT = 0x1025
        private const val FONT_X = 0x1026
        private const val OBJECT_LINK = 0x1027
        private const val FRAME = 0x1032
        private const val BEGIN = 0x1033
        private const val END = 0x1034
        private const val PLOT_AREA = 0x1035
        private const val CHART_3D = 0x103A
        private const val DROP_BAR = 0x103D
        private const val RADAR = 0x103E
        private const val SURFACE = 0x103F
        private const val RADAR_AREA = 0x1040
        private const val AXIS_PARENT = 0x1041
        private const val LEGEND_EXCEPTION = 0x1043
        private const val SHT_PROPS = 0x1044
        private const val SER_TO_CRT = 0x1045
        private const val SER_PARENT = 0x104A
        private const val SER_AUX_TREND = 0x104B
        private const val SER_AUX_ERR_BAR = 0x105B
        private const val I_FMT = 0x104E
        private const val BRAI = 0x1051
        private const val SER_FMT = 0x105D
        private const val BAR_SHAPE = 0x105F
        private const val BOP_POP = 0x1061
        private const val BOP_POP_CUSTOM = 0x1067
        private const val AXC_EXT = 0x1062
        private const val DATA_TABLE = 0x1063
        private const val SI_INDEX = 0x1065
        private const val GEL_FRAME = 0x1066
        private const val Y_MULT = 0x0857
        private const val LABEL_CONTENTS = 0x086B

        /** The place of the last shape described in a fragment of a sheet's drawing (OfficeArtClientAnchorSheet); null without one. */
        fun anchor(d: ByteArray): ByteArray? {
            var p = 0
            var found: ByteArray? = null
            while (p + 8 <= d.size) {
                val length = LE.i32(d, p + 4)
                if (LE.u16(d, p + 2) == 0xF010 && length >= 18 && p + 26 <= d.size) found = d.copyOfRange(p + 8, p + 26)
                // What is in a container follows its header.
                p += 8 + if (LE.u8(d, p) and 0x0F == 0x0F) 0 else length.coerceIn(0, d.size)
            }
            return found
        }
    }
}
