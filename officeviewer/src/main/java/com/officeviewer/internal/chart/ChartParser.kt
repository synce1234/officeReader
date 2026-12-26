package com.officeviewer.internal.chart

import com.officeviewer.internal.ColorResolver
import com.officeviewer.internal.Colors
import com.officeviewer.internal.NumberFormatter
import com.officeviewer.internal.xml.XElement
import com.officeviewer.model.AxisPosition
import com.officeviewer.model.Chart
import com.officeviewer.model.ChartAxis
import com.officeviewer.model.ChartGrouping
import com.officeviewer.model.ChartPlot
import com.officeviewer.model.ChartSeries
import com.officeviewer.model.ChartTitle
import com.officeviewer.model.ChartType
import com.officeviewer.model.ChartView3D
import com.officeviewer.model.DataLabels
import com.officeviewer.model.LabelPosition
import com.officeviewer.model.LegendPosition

/**
 * Reads a DrawingML chart part (c:chartSpace) into a [Chart], using the values cached in the
 * part. Colors resolve against the document theme through [colors]. Text the chart gives no
 * size for uses [defaultTextPt], titles [defaultTitlePt]: Excel and Word use 9 and 14, while
 * PowerPoint charts follow the presentation's 18pt text.
 */
internal class ChartParser(
    private val colors: ColorResolver,
    private val defaultTextPt: Float = 9f,
    private val defaultTitlePt: Float = 14f,
) {
    /** Size of text the chart area's c:txPr sets for the whole chart. */
    private var baseSizePt: Float? = null

    fun parse(chartSpace: XElement): Chart {
        baseSizePt = textSize(chartSpace)
        val chart = chartSpace.child("chart") ?: return Chart(null, emptyList(), emptyList(), null)
        val plotArea = chart.child("plotArea")
        val axes = plotArea?.children?.mapNotNull { axis(it) }.orEmpty()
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
            background = fillOf(spPr, Chart.WHITE),
            border = lineOf(spPr, Chart.BORDER),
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
            val color = if (lineLike) lineOf(spPr, auto) ?: auto else fillOf(spPr, auto) ?: Colors.withAlpha(auto, 0f)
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
                outline = if (bubble) lineOf(spPr, Chart.WHITE) else null,
                negativeColor = if (bubble && s.child("invertIfNegative")?.boolVal() == true) {
                    s.descendants("invertSolidFillFmt").firstOrNull()?.child("spPr")?.let { fillOf(it, Chart.WHITE) } ?: Chart.WHITE
                } else {
                    null
                },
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
                else -> null
            },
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
            v.trim().toDoubleOrNull()?.let { NumberFormatter.format(it, fmt).text } ?: v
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
            deleted = e.child("delete")?.boolVal() == true,
            min = scaling?.child("min")?.attr("val")?.toDoubleOrNull(),
            max = scaling?.child("max")?.attr("val")?.toDoubleOrNull(),
            majorUnit = e.child("majorUnit")?.attr("val")?.toDoubleOrNull(),
            majorGridlines = e.child("majorGridlines") != null,
            numberFormat = numFmt?.attr("formatCode"),
            sourceLinked = numFmt?.attr("sourceLinked")?.let { it == "1" || it == "true" } ?: true,
            title = e.child("title")?.let { text(it) },
            reversed = scaling?.child("orientation")?.attr("val") == "maxMin",
            betweenCategories = e.child("crossBetween")?.attr("val") != "midCat",
            crossAxisId = e.child("crossAx")?.attr("val")?.toLongOrNull(),
            showLine = e.child("spPr")?.child("ln")?.child("noFill") == null,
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

    /** Size set by an element's c:txPr, in points. */
    private fun textSize(e: XElement): Float? =
        e.child("txPr")?.descendants("defRPr")?.firstOrNull()?.floatAttr("sz")?.let { it / 100f }

    private fun textColor(e: XElement?): Int? =
        e?.child("txPr")?.descendants("defRPr")?.firstOrNull()?.child("solidFill")?.let { colors.resolve(it) }

    private fun titleSize(): Float = baseSizePt?.let { it * 1.2f } ?: defaultTitlePt

    private fun titleOf(e: XElement, text: String): ChartTitle {
        val rPr = e.descendants("defRPr").firstOrNull() ?: e.descendants("rPr").firstOrNull()
        val color = rPr?.child("solidFill")?.let { colors.resolve(it) } ?: Chart.TEXT_GRAY
        return ChartTitle(
            text = text,
            sizePt = rPr?.floatAttr("sz")?.let { it / 100f } ?: titleSize(),
            bold = rPr?.attr("b")?.let { it == "1" || it == "true" } ?: false,
            color = color,
        )
    }

    /** A title element with no text shows the series name for one series, else "Chart Title". */
    private fun autoTitle(plots: List<ChartPlot>): ChartTitle {
        val all = plots.flatMap { it.series }
        return ChartTitle(if (all.size == 1) all[0].name else "Chart Title", sizePt = titleSize())
    }

    // ---------------------------------------------------------------- colors

    /** Fill color of an spPr: its solidFill, null for noFill, else [default]. */
    private fun fillOf(spPr: XElement?, default: Int?): Int? {
        spPr ?: return default
        if (spPr.child("noFill") != null) return null
        spPr.child("solidFill")?.let { return colors.resolve(it) ?: default }
        spPr.child("gradFill")?.descendants("gs")?.firstOrNull()?.let { return colors.resolve(it) ?: default }
        return default
    }

    /** Line color of an spPr's a:ln; null for noFill. */
    private fun lineOf(spPr: XElement?, default: Int?): Int? {
        val ln = spPr?.child("ln") ?: return default
        if (ln.child("noFill") != null) return null
        return ln.child("solidFill")?.let { colors.resolve(it) } ?: default
    }

    /** Excel's automatic series colors: accents 1-6, then the same accents darker, lighter, and so on. */
    private fun defaultColor(i: Int): Int {
        val base = colors.scheme("accent${i % 6 + 1}") ?: Colors.BLACK
        return when ((i / 6) % 4) {
            0 -> base
            1 -> Colors.lumModOff(base, 0.6f, 0f)
            2 -> Colors.lumModOff(base, 0.8f, 0.2f)
            else -> Colors.lumModOff(base, 0.8f, 0f)
        }
    }

    companion object {
        private const val EMU_PER_PT = 12700f
        private const val MAX_POINTS = 100_000
        private const val MAX_BANDS = 240
    }
}
