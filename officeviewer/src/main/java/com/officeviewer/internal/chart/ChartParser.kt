package com.officeviewer.internal.chart

import com.officeviewer.internal.ColorResolver
import com.officeviewer.internal.Colors
import com.officeviewer.internal.NumberFormatter
import com.officeviewer.internal.xml.XElement
import com.officeviewer.model.AxisPosition
import com.officeviewer.model.Chart
import com.officeviewer.model.ChartAxis
import com.officeviewer.model.ChartErrorBars
import com.officeviewer.model.ChartGrouping
import com.officeviewer.model.ChartPlot
import com.officeviewer.model.ChartSeries
import com.officeviewer.model.ChartTitle
import com.officeviewer.model.ChartTrendline
import com.officeviewer.model.ChartType
import com.officeviewer.model.ChartView3D
import com.officeviewer.model.DataLabels
import com.officeviewer.model.LabelPosition
import com.officeviewer.model.LegendPosition
import com.officeviewer.model.SecondPlot
import com.officeviewer.model.TrendlineType
import kotlin.math.abs
import kotlin.math.sqrt

/**
 * Reads a DrawingML chart part (c:chartSpace) into a [Chart], using the values cached in the
 * part. Colors resolve against the document theme through [colors]. Text the chart gives no
 * size for uses [defaultTextPt], titles [defaultTitlePt]: Excel and Word use 9 and 14, while
 * PowerPoint charts follow the presentation's 18pt text.
 */
internal class ChartParser(
    colors: ColorResolver,
    private val defaultTextPt: Float = 9f,
    defaultTitlePt: Float = 14f,
) : ChartFormats(colors, defaultTitlePt) {

    private var date1904 = false
    private var dateAxes = emptySet<Long>()

    fun parse(chartSpace: XElement): Chart {
        date1904 = chartSpace.child("date1904")?.boolVal() == true
        baseSizePt = textSize(chartSpace)
        val chart = chartSpace.child("chart") ?: return Chart(null, emptyList(), emptyList(), null)
        val plotArea = chart.child("plotArea")
        val axes = plotArea?.children?.mapNotNull { axis(it) }.orEmpty()
        dateAxes = plotArea?.children("dateAx").orEmpty().mapNotNull { it.child("axId")?.attr("val")?.toLongOrNull() }.toSet()
        val plots = plotArea?.children?.mapNotNull { plot(it, chart.child("view3D")) }.orEmpty()

        val autoDeleted = chart.child("autoTitleDeleted")?.boolVal() == true
        val titleEl = chart.child("title")
        val title = when {
            titleEl != null -> text(titleEl)?.let { titleOf(titleEl, it) }
                ?: if (autoDeleted) null else autoTitle(plots)
            // Office titles a chart of one named series with that name unless told not to.
            !autoDeleted && plotArea?.descendants("ser")?.singleOrNull()?.child("tx") != null -> autoTitle(plots)
            else -> null
        }
        val legend = chart.child("legend")?.let { l ->
            when (l.child("legendPos")?.attr("val")) {
                "l" -> LegendPosition.LEFT
                "t" -> LegendPosition.TOP
                "b" -> LegendPosition.BOTTOM
                else -> LegendPosition.RIGHT
            }
        }
        val spPr = chartSpace.child("spPr")
        return Chart(
            title = title,
            plots = plots,
            axes = axes,
            legend = legend,
            legendLeftOut = chart.child("legend")?.children("legendEntry").orEmpty()
                .filter { it.child("delete")?.boolVal() == true }
                .mapNotNull { it.child("idx")?.intAttr("val") }.toSet(),
            background = fillOf(spPr, Chart.WHITE),
            border = lineOf(spPr, Chart.BORDER),
            plotBackground = fillOf(plotArea?.child("spPr"), null),
            textSizePt = plotArea?.children?.firstOrNull { it.name.endsWith("Ax") && it.child("delete")?.boolVal() != true }
                ?.let { textSize(it) } ?: baseSizePt ?: defaultTextPt,
            legendSizePt = chart.child("legend")?.let { textSize(it) } ?: baseSizePt ?: defaultTextPt,
            textColor = textColor(plotArea?.children?.firstOrNull { it.name.endsWith("Ax") }) ?: textColor(chartSpace) ?: Chart.TEXT_GRAY,
        )
    }

    // ---------------------------------------------------------------- plots

    private fun plot(e: XElement, view3D: XElement?): ChartPlot? {
        val type = when (e.name) {
            "barChart", "bar3DChart" -> ChartType.BAR
            "lineChart", "line3DChart", "stockChart" -> ChartType.LINE
            "areaChart", "area3DChart" -> ChartType.AREA
            "pieChart", "pie3DChart", "ofPieChart" -> ChartType.PIE
            "doughnutChart" -> ChartType.DOUGHNUT
            "scatterChart" -> ChartType.SCATTER
            "radarChart" -> ChartType.RADAR
            "bubbleChart" -> ChartType.BUBBLE
            "surfaceChart", "surface3DChart" -> ChartType.SURFACE
            else -> return null
        }
        val axIds = e.children("axId").mapNotNull { it.attr("val")?.toLongOrNull() }
        val grouping = when (e.child("grouping")?.attr("val")) {
            "stacked" -> ChartGrouping.STACKED
            "percentStacked" -> ChartGrouping.PERCENT_STACKED
            else -> ChartGrouping.CLUSTERED
        }
        val pieLike = type == ChartType.PIE || type == ChartType.DOUGHNUT
        val varyColors = e.child("varyColors")?.boolVal() ?: pieLike
        val plotLabels = labels(e.child("dLbls"))
        val markersOn = e.child("marker")?.boolVal() ?: true
        val scatterStyle = e.child("scatterStyle")?.attr("val") ?: "lineMarker"
        val radarStyle = e.child("radarStyle")?.attr("val") ?: "standard"
        val filled = type == ChartType.RADAR && radarStyle == "filled"
        val flat = "3D" !in e.name

        val serEls = e.children("ser").sortedBy { it.child("order")?.intAttr("val") ?: 0 }
        var categories: List<String> = emptyList()
        val series = serEls.mapIndexed { i, s ->
            val idx = s.child("idx")?.intAttr("val") ?: i
            val (values, fmt) = if (type.isXY) numbers(s.child("yVal")) else numbers(s.child("val"))
            val cats = strings(s.child(if (type.isXY) "xVal" else "cat"))
            if (categories.isEmpty() && cats.isNotEmpty()) categories = cats
            val (xNumbers, xFmt) = if (type.isXY) numbers(s.child("xVal")) else emptyList<Double?>() to null
            val xValues = xNumbers.takeIf { it.isNotEmpty() }
            val spPr = s.child("spPr")
            val lineLike = type == ChartType.LINE || type == ChartType.SCATTER || type == ChartType.RADAR && !filled
            val auto = defaultColor(idx)
            // Points without a line between them have the color of their markers.
            val color = if (lineLike) lineOf(spPr, auto) ?: fillOf(s.child("marker")?.child("spPr"), auto) ?: auto else fillOf(spPr, auto) ?: Colors.withAlpha(auto, 0f)
            val ln = spPr?.child("ln")
            val showLine = when {
                ln?.child("noFill") != null -> false
                type == ChartType.SCATTER -> scatterStyle !in setOf("marker", "none") || ln?.child("solidFill") != null
                else -> !filled
            }
            val symbol = s.path("marker", "symbol")?.attr("val")
            val showMarkers = when (type) {
                ChartType.LINE -> markersOn && symbol != "none"
                ChartType.SCATTER -> symbol != "none" && (scatterStyle != "line" && scatterStyle != "smooth" || symbol != null)
                ChartType.RADAR -> !filled && symbol != "none" && (radarStyle == "marker" || symbol != null)
                else -> false
            }
            val bubble = type == ChartType.BUBBLE
            val n = maxOf(values.size, cats.size)
            val vary = varyColors && (pieLike || serEls.size == 1)
            val pointColors = if (vary || s.children("dPt").isNotEmpty()) {
                val base = MutableList(n) { if (vary) defaultColor(it) else color }
                for (d in s.children("dPt")) {
                    val p = d.child("idx")?.intAttr("val") ?: continue
                    if (p in base.indices) fillOf(d.child("spPr"), base[p])?.let { base[p] = it }
                }
                base
            } else {
                null
            }
            ChartSeries(
                name = seriesName(s) ?: "Series${idx + 1}",
                values = values,
                xValues = xValues,
                color = color,
                pointColors = pointColors,
                lineWidthPt = ln?.floatAttr("w")?.let { it / EMU_PER_PT } ?: 2.25f,
                showLine = showLine,
                showMarkers = showMarkers,
                smooth = s.child("smooth")?.boolVal() ?: (scatterStyle.startsWith("smooth") && type == ChartType.SCATTER),
                labels = labels(s.child("dLbls")) ?: plotLabels,
                formatCode = fmt,
                xFormatCode = xFmt,
                bubbleSizes = if (bubble) numbers(s.child("bubbleSize")).first.takeIf { it.isNotEmpty() } else null,
                // Without a line the bubbles of one series would run into each other.
                outline = if (bubble) lineOf(spPr, Chart.WHITE) else if (type == ChartType.BAR) lineOf(spPr, null) else null,
                negativeColor = if (bubble && s.child("invertIfNegative")?.boolVal() == true) {
                    s.descendants("invertSolidFillFmt").firstOrNull()?.child("spPr")?.let { fillOf(it, Chart.WHITE) } ?: Chart.WHITE
                } else {
                    null
                },
                trendlines = if (flat && type.onAxes && grouping == ChartGrouping.CLUSTERED) {
                    val dates = if (axIds.any { it in dateAxes }) numbers(s.child("cat")).first else null
                    s.children("trendline").mapNotNull { trendline(it, values, xValues, dates) }
                } else {
                    emptyList()
                },
                errorBars = if (flat && type.onAxes) s.children("errBars").mapNotNull { errorBars(it, type, values, xValues) } else emptyList(),
            )
        }
        val bar = type == ChartType.BAR
        val surface = type == ChartType.SURFACE
        val bandFormats = if (surface) e.child("bandFmts")?.children("bandFmt").orEmpty() else emptyList()
        val wireframe = surface && e.child("wireframe")?.boolVal() == true
        return ChartPlot(
            type = type,
            series = series,
            categories = categories,
            horizontal = bar && e.child("barDir")?.attr("val") == "bar",
            grouping = grouping,
            gapWidthPct = e.child("gapWidth")?.floatAttr("val") ?: 150f,
            overlapPct = e.child("overlap")?.floatAttr("val") ?: if (grouping == ChartGrouping.CLUSTERED) 0f else 100f,
            second = if (e.name == "ofPieChart") secondPlot(e, series.firstOrNull()?.values.orEmpty(), varyColors) else null,
            holeSizePct = e.child("holeSize")?.floatAttr("val") ?: 50f,
            firstSliceAngle = e.child("firstSliceAng")?.floatAttr("val") ?: 0f,
            filled = filled,
            bubbleScalePct = (e.child("bubbleScale")?.floatAttr("val") ?: 100f).coerceIn(0f, 300f),
            sizeIsWidth = e.child("sizeRepresents")?.attr("val") == "w",
            showNegativeBubbles = e.child("showNegBubbles")?.boolVal() == true,
            categoryAxisId = axIds.getOrNull(0),
            valueAxisId = axIds.getOrNull(1),
            wireframe = wireframe,
            bandColors = if (surface) bandColors(bandFormats, wireframe) else emptyList(),
            bandLines = bandFormats.mapNotNull { f ->
                val line = lineOf(f.child("spPr"), null) ?: return@mapNotNull null
                f.child("idx")?.intAttr("val")?.let { it to line }
            }.toMap(),
            seriesAxisId = if (surface) axIds.getOrNull(2) else null,
            view = if (surface) view(view3D, fromAbove = e.name == "surfaceChart") else null,
            sourceName = if (type == ChartType.UNSUPPORTED) e.name else null,
        )
    }

    /** Colors of the value ranges of a surface: the automatic ones, except where the file sets its own. */
    private fun bandColors(formats: List<XElement>, wireframe: Boolean): List<Int?> {
        val own = formats.associate { (it.child("idx")?.intAttr("val") ?: -1) to it.child("spPr") }
        // The automatic colors start over after 24.
        val n = ((own.keys.maxOrNull() ?: 0).coerceIn(0, MAX_BANDS - 1) / 24 + 1) * 24
        return List(n) { i -> if (wireframe) lineOf(own[i], defaultColor(i)) else fillOf(own[i], defaultColor(i)) }
    }

    /** c:view3D; a surface seen [fromAbove] is one without height, unless the file turns it. */
    private fun view(e: XElement?, fromAbove: Boolean): ChartView3D {
        fun value(name: String) = e?.child(name)?.attr("val")?.removeSuffix("%")?.toFloatOrNull()
        return ChartView3D(
            rotX = (value("rotX") ?: if (fromAbove) 90f else 15f).coerceIn(-90f, 90f),
            rotY = value("rotY") ?: if (fromAbove) 0f else 20f,
            // The file holds twice the angle Office shows.
            fieldOfView = (value("perspective") ?: if (fromAbove) 0f else 30f).coerceIn(0f, 240f) / 2,
            heightPct = value("hPercent")?.coerceIn(5f, 500f),
            depthPct = (value("depthPercent") ?: 100f).coerceIn(20f, 2000f),
        )
    }

    /** The second plot of c:ofPieChart, for a series of [values]; null when nothing goes there. */
    private fun secondPlot(e: XElement, values: List<Double?>, varyColors: Boolean): SecondPlot? {
        val n = values.size
        val total = values.sumOf { v -> v?.takeIf { it > 0 } ?: 0.0 }
        val at = e.child("splitPos")?.attr("val")?.toDoubleOrNull()?.takeIf { it.isFinite() }
        fun last(count: Int) = (n - count.coerceIn(0, (n - 1).coerceAtLeast(0)) until n).toSet()
        val type = e.child("splitType")?.attr("val")
        val points = when {
            type == "cust" -> e.child("custSplit")?.children("secondPiePt").orEmpty().mapNotNull { it.intAttr("val") }.filter { it in 0 until n }.toSet()
            type == "pos" && at != null -> last(at.toInt())
            type == "val" && at != null -> values.indices.filter { i -> values[i]?.let { it < at } == true }.toSet()
            type == "percent" && at != null -> values.indices.filter { i -> values[i]?.let { it * 100 / total < at } == true }.toSet()
            // Excel does not say how many it takes by itself: about the last third.
            else -> last((n + 2) / 3)
        }
        if (points.none { (values[it] ?: 0.0) > 0 }) return null
        val series = e.child("ser")
        val own = series?.children("dPt")?.firstOrNull { it.child("idx")?.intAttr("val") == n }
        val plain = if (varyColors) defaultColor(n) else fillOf(series?.child("spPr"), defaultColor(0)) ?: defaultColor(0)
        val lines = e.child("serLines")?.child("spPr")
        return SecondPlot(
            bar = e.child("ofPieType")?.attr("val") == "bar",
            points = points,
            sizePct = (e.child("secondPieSize")?.floatAttr("val") ?: 75f).coerceIn(5f, 200f),
            gapWidthPct = (e.child("gapWidth")?.floatAttr("val") ?: 100f).coerceIn(0f, 500f),
            restColor = fillOf(own?.child("spPr"), plain) ?: plain,
            lineColor = if (e.child("serLines") == null) null else lineOf(lines, Chart.TEXT_GRAY),
            lineWidthPt = lines?.child("ln")?.floatAttr("w")?.let { it / EMU_PER_PT } ?: 0.75f,
        )
    }

    /** c:trendline of a series; null when there is no such line through its points. */
    private fun trendline(e: XElement, values: List<Double?>, xValues: List<Double?>?, dates: List<Double?>?): ChartTrendline? {
        val type = when (e.child("trendlineType")?.attr("val")) {
            "exp" -> TrendlineType.EXPONENTIAL
            "log" -> TrendlineType.LOGARITHMIC
            "poly" -> TrendlineType.POLYNOMIAL
            "power" -> TrendlineType.POWER
            "movingAvg" -> TrendlineType.MOVING_AVERAGE
            else -> TrendlineType.LINEAR
        }
        fun number(name: String) = e.child(name)?.attr("val")?.toDoubleOrNull()?.takeIf { it.isFinite() }
        fun points(xs: List<Double?>?) = values.indices.mapNotNull { i ->
            val x = if (xs == null) i + 1.0 else xs.getOrNull(i) ?: return@mapNotNull null
            values[i]?.let { x to it }
        }
        // X values that are all text count from 1, as they are drawn.
        val points = points(xValues?.takeIf { xs -> xs.any { it != null } })
        if (points.isEmpty()) return null
        val spPr = e.child("spPr")
        val ln = spPr?.child("ln")
        // One without a color still has its equation and its place in the legend.
        val color = lineOf(spPr, Colors.BLACK) ?: 0
        val name = e.child("name")?.text?.takeIf { it.isNotBlank() }
        val width = ln?.floatAttr("w")?.let { it / EMU_PER_PT } ?: 1f
        val dashes = DASHES[ln?.child("prstDash")?.attr("val")].orEmpty()
        if (type == TrendlineType.MOVING_AVERAGE) {
            val period = (number("period") ?: 2.0).toInt().coerceAtLeast(2)
            var sum = 0.0
            var count = 0
            val averages = values.indices.map { i ->
                values[i]?.let {
                    sum += it
                    count++
                }
                values.getOrNull(i - period)?.let {
                    sum -= it
                    count--
                }
                if (i + 1 < period || count == 0) null else sum / count
            }
            return ChartTrendline(type, name, color, width, dashes, period = period, averages = averages)
        }
        val order = number("order")?.toInt() ?: 2
        val intercept = number("intercept")
        val trend = Trend.fit(type, points, order, intercept) ?: return null
        val label = e.child("trendlineLbl")
        // Days are drawn evenly, but the equation is in days.
        val shown = dates?.takeIf { d -> d.any { it != null } }?.let { Trend.fit(type, points(it), order, intercept) } ?: trend
        val format = label?.child("numFmt")?.attr("formatCode")?.takeIf { !it.equals("General", ignoreCase = true) }
        fun written(v: Double) = if (format == null) Trend.number(v) else NumberFormatter.format(v, format).text
        val lines = listOfNotNull(
            if (e.child("dispEq")?.boolVal() == true) shown.equation(::written) else null,
            if (e.child("dispRSqr")?.boolVal() == true) shown.rSquared?.let { "R² = ${written(it)}" } else null,
        )
        val layout = label?.path("layout", "manualLayout")
        // Forecasts are in the units of the axis: with dates closer than months in days, of which each place has several.
        val days = dates.orEmpty().filterNotNull()
        val place = if (days.size < 2) 1.0 else ((days.max() - days.min()) / (days.size - 1)).takeIf { it > 0 && it < 28 } ?: 1.0
        fun forecast(name: String) = ((number(name) ?: 0.0) / place).coerceIn(0.0, MAX_FORECAST)
        return ChartTrendline(
            type, name, color, width, dashes,
            from = points.minOf { it.first } - forecast("backward"),
            to = points.maxOf { it.first } + forecast("forward"),
            coefficients = trend.coefficients,
            rSquared = trend.rSquared,
            // Text the author typed goes before what was worked out.
            label = if (lines.isEmpty()) null else label?.let { text(it) } ?: lines.joinToString("\n"),
            labelDx = layout?.child("x")?.floatAttr("val") ?: 0f,
            labelDy = layout?.child("y")?.floatAttr("val") ?: 0f,
            curve = trend::valueAt,
        )
    }

    /** c:errBars of a series; null when none of its points has any. */
    private fun errorBars(e: XElement, type: ChartType, values: List<Double?>, xValues: List<Double?>?): ChartErrorBars? {
        val vertical = !type.isXY || e.child("errDir")?.attr("val") != "x"
        val data = if (vertical) values else values.indices.map { i -> if (xValues == null || xValues.all { it == null }) i + 1.0 else xValues.getOrNull(i) }
        val known = data.filterNotNull()
        val amount = e.child("val")?.attr("val")?.toDoubleOrNull()?.takeIf { it.isFinite() }
        val mean = known.average()
        // Of a sample, as in the equations Microsoft gives.
        val deviation = if (known.size < 2) null else sqrt(known.sumOf { (it - mean) * (it - mean) } / (known.size - 1))
        val kind = e.child("errValType")?.attr("val") ?: "fixedVal"
        fun lengths(side: String): List<Double?> {
            if ((e.child("errBarType")?.attr("val") ?: "both") !in setOf("both", side)) return data.map { null }
            val own = if (kind == "cust") numbers(e.child(side)).first else emptyList()
            return data.mapIndexed { i, v ->
                if (v == null) return@mapIndexed null
                when (kind) {
                    "cust" -> if (own.size == 1) own[0] else own.getOrNull(i)
                    "percentage" -> amount?.let { abs(v) * it / 100 }
                    "stdDev" -> deviation?.let { it * (amount ?: 1.0) }
                    "stdErr" -> deviation?.let { it / sqrt(known.size.toDouble()) }
                    else -> amount
                }?.takeIf { it.isFinite() && it != 0.0 }
            }
        }
        val plus = lengths("plus")
        val minus = lengths("minus")
        if ((plus + minus).all { it == null }) return null
        val spPr = e.child("spPr")
        val ln = spPr?.child("ln")
        return ChartErrorBars(
            vertical, plus, minus,
            center = mean.takeIf { kind == "stdDev" },
            endCaps = e.child("noEndCap")?.boolVal() != true,
            color = lineOf(spPr, Colors.BLACK) ?: return null,
            lineWidthPt = ln?.floatAttr("w")?.let { it / EMU_PER_PT } ?: 0.75f,
            dashes = DASHES[ln?.child("prstDash")?.attr("val")].orEmpty(),
        )
    }

    /** Flat charts drawn along axes, which can have trendlines and error bars. */
    private val ChartType.onAxes get() = this == ChartType.BAR || this == ChartType.LINE || this == ChartType.AREA || isXY

    private fun labels(d: XElement?): DataLabels? {
        d ?: return null
        if (d.child("delete")?.boolVal() == true) return DataLabels(false)
        fun flag(n: String) = d.child(n)?.boolVal() == true
        return DataLabels(
            showValue = flag("showVal"),
            showPercent = flag("showPercent"),
            showCategory = flag("showCatName"),
            formatCode = d.child("numFmt")?.takeIf { it.attr("sourceLinked") != "1" }?.attr("formatCode"),
            showSeries = flag("showSerName"),
            showBubbleSize = flag("showBubbleSize"),
            position = when (d.child("dLblPos")?.attr("val")) {
                "ctr" -> LabelPosition.CENTER
                "l" -> LabelPosition.LEFT
                "r" -> LabelPosition.RIGHT
                "t" -> LabelPosition.ABOVE
                "b" -> LabelPosition.BELOW
                "inEnd" -> LabelPosition.INSIDE_END
                "inBase" -> LabelPosition.INSIDE_BASE
                else -> null
            },
            hidden = d.children("dLbl").filter { it.child("delete")?.boolVal() == true }.mapNotNull { it.child("idx")?.intAttr("val") }.toSet(),
        )
    }

    private fun seriesName(s: XElement): String? {
        val tx = s.child("tx") ?: return null
        tx.child("v")?.text?.let { return it }
        return tx.descendants("v").firstOrNull()?.text
    }

    // ---------------------------------------------------------------- data

    /** Values of c:val, c:yVal or c:xVal, and the source number format. */
    private fun numbers(e: XElement?): Pair<List<Double?>, String?> {
        e ?: return emptyList<Double?>() to null
        val cache = e.child("numRef")?.child("numCache") ?: e.child("numLit") ?: return emptyList<Double?>() to null
        val fmt = cache.child("formatCode")?.text?.trim()?.takeIf { it.isNotEmpty() }
        return points(cache) { it.trim().toDoubleOrNull() } to fmt
    }

    /** Category labels: text, numbers (formatted), or the innermost level of multi-level labels. */
    private fun strings(e: XElement?): List<String> {
        e ?: return emptyList()
        e.child("strRef")?.child("strCache")?.let { return points(it) { v -> v }.map { it ?: "" } }
        e.child("strLit")?.let { return points(it) { v -> v }.map { it ?: "" } }
        e.child("multiLvlStrRef")?.child("multiLvlStrCache")?.children("lvl")?.firstOrNull()?.let { lvl ->
            return points(lvl) { v -> v }.map { it ?: "" }
        }
        val num = e.child("numRef")?.child("numCache") ?: e.child("numLit") ?: return emptyList()
        val fmt = num.child("formatCode")?.text?.trim()
        return points(num) { v ->
            v.trim().toDoubleOrNull()?.let { NumberFormatter.format(it, fmt, date1904).text } ?: v
        }.map { it ?: "" }
    }

    private fun <T> points(cache: XElement, parse: (String) -> T?): List<T?> {
        val count = cache.child("ptCount")?.intAttr("val")
        val pts = cache.children("pt")
        val n = (count ?: ((pts.maxOfOrNull { it.intAttr("idx") ?: 0 } ?: -1) + 1)).coerceIn(0, MAX_POINTS)
        val out = MutableList<T?>(n) { null }
        for (p in pts) {
            val i = p.intAttr("idx") ?: continue
            if (i in 0 until n) out[i] = p.child("v")?.text?.let(parse)
        }
        return out
    }

    // ---------------------------------------------------------------- axes and text

    private fun axis(e: XElement): ChartAxis? {
        val isValue = when (e.name) {
            "valAx" -> true
            "catAx", "dateAx", "serAx" -> false
            else -> return null
        }
        val id = e.child("axId")?.attr("val")?.toLongOrNull() ?: return null
        val scaling = e.child("scaling")
        val numFmt = e.child("numFmt")
        return ChartAxis(
            id = id,
            isValue = isValue,
            position = when (e.child("axPos")?.attr("val")) {
                "l" -> AxisPosition.LEFT
                "r" -> AxisPosition.RIGHT
                "t" -> AxisPosition.TOP
                else -> AxisPosition.BOTTOM
            },
            deleted = e.child("delete")?.boolVal() == true || e.child("tickLblPos")?.attr("val") == "none",
            min = scaling?.child("min")?.attr("val")?.toDoubleOrNull(),
            max = scaling?.child("max")?.attr("val")?.toDoubleOrNull(),
            majorUnit = e.child("majorUnit")?.attr("val")?.toDoubleOrNull(),
            logBase = e.child("scaling")?.child("logBase")?.attr("val")?.toDoubleOrNull()?.takeIf { it.isFinite() && it >= 2 },
            majorGridlines = e.child("majorGridlines") != null,
            numberFormat = numFmt?.attr("formatCode"),
            sourceLinked = numFmt?.attr("sourceLinked")?.let { it == "1" || it == "true" } ?: true,
            title = e.child("title")?.let { text(it) },
            reversed = scaling?.child("orientation")?.attr("val") == "maxMin",
            betweenCategories = e.child("crossBetween")?.attr("val") != "midCat",
            crossAxisId = e.child("crossAx")?.attr("val")?.toLongOrNull(),
            showLine = e.child("spPr")?.child("ln")?.child("noFill") == null,
            absent = e.child("delete")?.boolVal() == true,
        )
    }

    /** Text of a c:title or c:tx: rich paragraphs joined by line breaks, or a cached reference. */
    private fun text(e: XElement): String? {
        val tx = e.child("tx") ?: return null
        tx.child("rich")?.let { rich ->
            return rich.children("p").joinToString("\n") { p -> p.descendants("t").joinToString("") { it.text } }
                .takeIf { it.isNotBlank() }
        }
        return tx.descendants("v").firstOrNull()?.text
    }

    /** A title element with no text shows the series name for one series, else "Chart Title". */
    private fun autoTitle(plots: List<ChartPlot>): ChartTitle {
        val all = plots.flatMap { it.series }
        return ChartTitle(if (all.size == 1) all[0].name else "Chart Title", sizePt = titleSize())
    }

    companion object {
        private const val EMU_PER_PT = 12700f
        private const val MAX_POINTS = 100_000
        private const val MAX_BANDS = 240
        private const val MAX_FORECAST = 1e6

        /** Lengths of dashes and gaps, in widths of the line. */
        private val DASHES = mapOf(
            "dot" to listOf(1f, 3f), "sysDot" to listOf(1f, 1f), "dash" to listOf(4f, 3f), "sysDash" to listOf(3f, 1f), "lgDash" to listOf(8f, 3f),
            "dashDot" to listOf(4f, 3f, 1f, 3f), "sysDashDot" to listOf(3f, 1f, 1f, 1f), "lgDashDot" to listOf(8f, 3f, 1f, 3f),
            "lgDashDotDot" to listOf(8f, 3f, 1f, 3f, 1f, 3f), "sysDashDotDot" to listOf(3f, 1f, 1f, 1f, 1f, 1f),
        )
    }
}
