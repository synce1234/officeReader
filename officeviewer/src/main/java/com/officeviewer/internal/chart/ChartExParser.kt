package com.officeviewer.internal.chart

import com.officeviewer.internal.ColorResolver
import com.officeviewer.internal.Colors
import com.officeviewer.internal.NumberFormatter
import com.officeviewer.internal.xml.XElement
import com.officeviewer.model.AxisPosition
import com.officeviewer.model.Chart
import com.officeviewer.model.ChartAxis
import com.officeviewer.model.ChartBox
import com.officeviewer.model.ChartPlot
import com.officeviewer.model.ChartSeries
import com.officeviewer.model.ChartType
import com.officeviewer.model.DataLabels
import com.officeviewer.model.LabelPosition
import com.officeviewer.model.LegendPosition
import com.officeviewer.model.ParentLabels

/** A cell a chart takes a value or a category from. */
internal class ChartCell(val text: String, val number: Double?, val format: String?)

/** Finds the cells a formula of a chart refers to; null when it cannot be followed. */
internal fun interface ChartCells {
    fun read(formula: String, byRow: Boolean): List<ChartCell>?

    /** The same for labels in several levels, from the outermost in. */
    fun levels(formula: String, byRow: Boolean): List<List<ChartCell>>? = read(formula, byRow)?.let { listOf(it) }
}

/**
 * Reads a chart part of the kinds Office 2016 added (cx:chartSpace): waterfall, funnel, histogram,
 * Pareto, treemap, sunburst and box-and-whisker. Maps become [ChartType.UNSUPPORTED].
 *
 * Unlike the older charts, those in workbooks hold no copy of their values, which come from [cells].
 * What the part leaves to the chart's style is read from the style and color parts Office saves with it.
 */
internal class ChartExParser(
    colors: ColorResolver,
    private val style: XElement? = null,
    private val colorStyle: XElement? = null,
    private val cells: ChartCells? = null,
    private val defaultTextPt: Float = 9f,
    defaultTitlePt: Float = 14f,
) : ChartFormats(colors, style?.path("title", "defRPr")?.floatAttr("sz")?.let { it / 100f } ?: defaultTitlePt) {

    override val plainTextColor: Int = colors.resolve(style?.path("categoryAxis", "fontRef")) ?: Chart.TEXT_GRAY

    private var overrides: Map<Int, XElement?> = emptyMap()

    fun parse(chartSpace: XElement): Chart {
        baseSizePt = textSize(chartSpace)
        overrides = chartSpace.child("fmtOvrs")?.children("fmtOvr").orEmpty().associate { (it.intAttr("idx") ?: -1) to it.child("spPr") }
        val chart = chartSpace.child("chart")
        val plotArea = chart?.child("plotArea")
        val data = chartSpace.child("chartData")?.children("data").orEmpty().associateBy { it.attr("id") }
        val axisEls = plotArea?.children("axis").orEmpty()

        val all = plotArea?.child("plotAreaRegion")?.children("series").orEmpty()
        val shown = all.filterNot { it.flag("hidden") == true }
        val plots = plots(all, shown, data, axisEls)

        val titleEl = chart?.child("title")
        val title = titleEl?.let { e -> text(e)?.let { titleOf(e, it) } ?: titleOf(e, "Chart Title") }
        val legend = chart?.child("legend")?.let { l ->
            when (l.attr("pos")) {
                "l" -> LegendPosition.LEFT
                "t" -> LegendPosition.TOP
                "b" -> LegendPosition.BOTTOM
                else -> LegendPosition.RIGHT
            }
        }
        val area = style?.path("chartArea", "spPr")
        val spPr = chartSpace.child("spPr")
        val visible = axisEls.firstOrNull { it.flag("hidden") != true }
        return Chart(
            title = title,
            plots = plots,
            axes = axes(axisEls, plots),
            legend = legend,
            background = fillOf(spPr, fillOf(area, Chart.WHITE)),
            border = lineOf(spPr, lineOf(area, Chart.BORDER)),
            textSizePt = shown.firstOrNull { it.attr("layoutId") in TREES }?.child("dataLabels")?.let { textSize(it) } ?: visible?.let { textSize(it) } ?: baseSizePt ?: styleSize("categoryAxis") ?: defaultTextPt,
            legendSizePt = chart?.child("legend")?.let { textSize(it) } ?: baseSizePt ?: styleSize("legend") ?: defaultTextPt,
            textColor = textColor(visible) ?: textColor(chartSpace) ?: plainTextColor,
        )
    }

    private fun styleSize(part: String): Float? = style?.path(part, "defRPr")?.floatAttr("sz")?.let { it / 100f }

    // ---------------------------------------------------------------- series

    private fun plots(all: List<XElement>, shown: List<XElement>, data: Map<String?, XElement>, axisEls: List<XElement>): List<ChartPlot> {
        val kind = shown.firstOrNull()?.attr("layoutId") ?: return emptyList()
        if (kind !in DRAWN) return listOf(unsupported(kind))
        val columns = shown.filter { it.attr("layoutId") == kind }
        val gap = axisEls.firstOrNull { it.child("catScaling") != null }?.child("catScaling")?.attr("gapWidth")?.toFloatOrNull()

        if (kind == "boxWhisker") return listOf(boxes(all, columns, data, gap) ?: unsupported(kind))

        // Excel puts several series next to each other only when they share categories; ranges are worked out from one.
        val out = ArrayList<ChartPlot>()
        for (s in if (kind == "waterfall") columns.take(1) else columns) {
            val source = data[s.child("dataId")?.attr("val")] ?: data.values.firstOrNull() ?: continue
            val values = numbers(source)
            // Without its values a chart would only be an empty frame.
            if (values.numbers.none { it != null }) return listOf(unsupported(kind))
            val index = all.indexOf(s)
            val pareto = all.withIndex().firstOrNull { (_, p) -> p.attr("layoutId") == "paretoLine" && p.attr("ownerIdx")?.toIntOrNull() == index }
                ?.takeIf { it.value.flag("hidden") != true }
            when (kind) {
                "waterfall" -> out.add(waterfall(s, values, strings(source), gap))
                "treemap", "sunburst" -> return listOf(tree(s, kind, source, values) ?: unsupported(kind))
                "funnel" -> out.add(funnel(s, index, values, strings(source), gap))
                else -> out.addAll(columns(s, index, values, strings(source), gap, pareto, binFormat(axisEls)))
            }
        }
        return out
    }

    private fun unsupported(kind: String) = ChartPlot(ChartType.UNSUPPORTED, emptyList(), emptyList(), sourceName = kind)

    private fun waterfall(s: XElement, values: Values, categories: List<String>, gap: Float?): ChartPlot {
        val n = values.numbers.size
        val totals = s.path("layoutPr", "subtotals")?.children("idx").orEmpty().mapNotNull { it.attr("val")?.toIntOrNull() }.toSet()
        val kinds = List(n) { i -> if (i in totals) 2 else if ((values.numbers[i] ?: 0.0) < 0) 1 else 0 }
        val base = List(3) { fillOf(s.child("spPr"), auto(it)) ?: CLEAR }
        val points = pointColors(s, kinds.map { base[it] })
        return ChartPlot(
            type = ChartType.WATERFALL,
            series = listOf(series(s, 0, values, points, points.firstOrNull() ?: base[0])),
            categories = categories,
            gapWidthPct = (gap ?: 0.5f) * 100,
            categoryAxisId = CATEGORIES,
            valueAxisId = VALUES,
            totals = totals,
            connectorLines = s.path("layoutPr", "visibility")?.flag("connectorLines") ?: true,
            // Formatting all increases in the legend sets the color of each of them.
            changeColors = List(3) { k -> points.filterIndexed { i, _ -> kinds[i] == k }.distinct().singleOrNull() ?: base[k] },
        )
    }

    private fun tree(s: XElement, kind: String, source: XElement, values: Values): ChartPlot? {
        val fill = s.child("spPr")
        val rows = s.children("dataPt").mapNotNull { d -> fillOf(d.child("spPr"), null)?.let { (d.intAttr("idx") ?: -1) to it } }.toMap()
        val nodes = ChartTree.build(levels(source), values.numbers, rows) { fillOf(fill, auto(it)) ?: CLEAR }
        if (nodes.isEmpty()) return null
        val onColor = colors.resolve(style?.path("dataLabel", "fontRef")) ?: Chart.WHITE
        return ChartPlot(
            type = if (kind == "treemap") ChartType.TREEMAP else ChartType.SUNBURST,
            series = listOf(series(s, 0, values, null, nodes[0].color, colors.scheme("lt1") ?: Chart.WHITE, onColor)),
            categories = emptyList(),
            nodes = nodes,
            parentLabels = when (s.path("layoutPr", "parentLabelLayout")?.attr("val")) {
                "none" -> ParentLabels.NONE
                "banner" -> ParentLabels.BANNER
                else -> ParentLabels.OVERLAPPING
            },
        )
    }

    /** All series in one plot, whose boxes stand next to each other in each category. */
    private fun boxes(all: List<XElement>, shown: List<XElement>, data: Map<String?, XElement>, gap: Float?): ChartPlot? {
        class Read(val s: XElement, val values: Values, val names: List<String>)

        val read = shown.mapNotNull { s ->
            val source = data[s.child("dataId")?.attr("val")] ?: return@mapNotNull null
            var last = ""
            // A label left empty is the one above.
            val names = strings(source).map { n -> n.ifBlank { last }.also { last = it } }
            Read(s, numbers(source), names)
        }
        if (read.all { r -> r.values.numbers.all { it == null } }) return null
        val categories = read.flatMap { r -> r.values.numbers.indices.map { r.names.getOrNull(it) ?: "" } }.distinct()
        val series = read.map { r ->
            val index = all.indexOf(r.s)
            val shows = r.s.path("layoutPr", "visibility")
            val inclusive = r.s.path("layoutPr", "statistics")?.attr("quartileMethod") == "inclusive"
            val groups = r.values.numbers.withIndex().groupBy({ (i, _) -> r.names.getOrNull(i) ?: "" }, { it.value })
            val boxes = categories.map { c ->
                BoxStatistics.of(groups[c].orEmpty().filterNotNull(), inclusive)?.let { b ->
                    ChartBox(
                        b.low, b.q1, b.median, b.q3, b.high, b.mean, b.outliers, b.inner,
                        showMean = shows?.flag("meanMarker") ?: true,
                        showOutliers = shows?.flag("outliers") ?: true,
                        showInner = shows?.flag("nonoutliers") ?: false,
                    )
                }
            }
            val color = fillOf(r.s.child("spPr"), auto(r.s.intAttr("formatIdx") ?: index)) ?: CLEAR
            ChartSeries(
                name = text(r.s) ?: "Series${index + 1}",
                values = boxes.map { it?.median },
                color = color,
                labels = labels(r.s.child("dataLabels")),
                formatCode = r.values.format,
                // The style's lines have the color of the box, on which the median could not be seen.
                outline = lineOf(r.s.child("spPr"), Colors.lumModOff(if (color == CLEAR) plainTextColor else color, 0.5f, 0f)),
                boxes = boxes,
            )
        }
        return ChartPlot(
            type = ChartType.BOX_WHISKER,
            series = series,
            categories = if (categories.singleOrNull() == "") listOf("1") else categories,
            gapWidthPct = (gap ?: 1f) * 100,
            categoryAxisId = CATEGORIES,
            valueAxisId = VALUES,
            meanLine = read.any { it.s.path("layoutPr", "visibility")?.flag("meanLine") == true },
        )
    }

    private fun funnel(s: XElement, index: Int, values: Values, categories: List<String>, gap: Float?): ChartPlot {
        val color = fillOf(s.child("spPr"), auto(s.intAttr("formatIdx") ?: index)) ?: CLEAR
        return ChartPlot(
            type = ChartType.FUNNEL,
            series = listOf(series(s, index, values, pointColors(s, List(values.numbers.size) { color }), color)),
            categories = categories,
            horizontal = true,
            gapWidthPct = (gap ?: 0.06f) * 100,
            categoryAxisId = CATEGORIES,
        )
    }

    /** A histogram, or columns of the sums by category; with [pareto] the tallest first, and a line of the running share. */
    private fun columns(
        s: XElement, index: Int, values: Values, categories: List<String>, gap: Float?, pareto: IndexedValue<XElement>?, binFormat: String?,
    ): List<ChartPlot> {
        val layout = s.child("layoutPr")
        val binning = layout?.child("binning")
        var bars: List<Pair<String, Double?>> = when {
            binning != null -> {
                val fmt = binFormat ?: values.format
                val bins = HistogramBins.of(values.numbers.filterNotNull(), rule(binning)) { NumberFormatter.format(it, fmt).text }
                bins.labels.zip(bins.counts.map { it.toDouble() })
            }
            layout?.child("aggregation") != null -> {
                val sums = LinkedHashMap<String, Double>()
                values.numbers.forEachIndexed { i, v ->
                    val c = categories.getOrNull(i) ?: "${i + 1}"
                    sums[c] = (sums[c] ?: 0.0) + (v ?: 0.0)
                }
                sums.toList()
            }
            else -> values.numbers.mapIndexed { i, v -> (categories.getOrNull(i) ?: "${i + 1}") to v }
        }
        if (pareto != null) bars = bars.sortedByDescending { it.second ?: Double.NEGATIVE_INFINITY }
        val counted = Values(bars.map { it.second }, if (binning != null) null else values.format)
        val color = fillOf(s.child("spPr"), auto(s.intAttr("formatIdx") ?: index)) ?: CLEAR
        val names = bars.map { it.first }
        val gapPct = (gap ?: 0f) * 100
        val points = if (s.child("dataPt") != null) pointColors(s, List(bars.size) { color }) else null
        val main = ChartPlot(
            type = ChartType.BAR,
            // Ranges touch each other, which only a line keeps apart.
            series = listOf(series(s, index, counted, points, color, line = Chart.WHITE.takeIf { gapPct == 0f })),
            categories = names,
            gapWidthPct = gapPct,
            categoryAxisId = CATEGORIES,
            valueAxisId = VALUES,
        )
        if (pareto == null) return listOf(main)

        val total = bars.sumOf { it.second ?: 0.0 }
        var sum = 0.0
        val shares = bars.map { (_, v) ->
            sum += v ?: 0.0
            if (total == 0.0) 0.0 else sum / total
        }
        val p = pareto.value
        val line = auto(p.intAttr("formatIdx") ?: pareto.index)
        return listOf(
            main,
            ChartPlot(
                type = ChartType.LINE,
                series = listOf(
                    ChartSeries(
                        name = text(p) ?: main.series[0].name,
                        values = shares,
                        color = lineOf(p.child("spPr"), line) ?: line,
                        lineWidthPt = p.path("spPr", "ln")?.floatAttr("w")?.let { it / EMU_PER_PT } ?: 2.25f,
                        showLine = p.path("spPr", "ln", "noFill") == null,
                        formatCode = "0%",
                    ),
                ),
                categories = names,
                categoryAxisId = CATEGORIES,
                valueAxisId = SHARES,
                showInLegend = false,
            ),
        )
    }

    private fun rule(e: XElement): HistogramBins.Rule {
        fun number(name: String) = e.child(name)?.let { it.attr("val") ?: it.text }?.trim()?.toDoubleOrNull()
        fun limit(name: String) = e.attr(name)?.let { v -> HistogramBins.Limit(v.toDoubleOrNull()) }
        return HistogramBins.Rule(
            width = number("binSize"),
            count = number("binCount")?.toInt(),
            underflow = limit("underflow"),
            overflow = limit("overflow"),
            closedLeft = e.attr("intervalClosed") == "l",
        )
    }

    private fun series(s: XElement, index: Int, values: Values, points: List<Int>?, color: Int, line: Int? = null, labelColor: Int? = null) = ChartSeries(
        name = text(s) ?: "Series${index + 1}",
        values = values.numbers,
        color = color,
        pointColors = points,
        labels = labels(s.child("dataLabels"), labelColor),
        formatCode = values.format,
        outline = lineOf(s.child("spPr"), line),
    )

    private fun pointColors(s: XElement, base: List<Int>): List<Int> {
        val out = base.toMutableList()
        for (d in s.children("dataPt")) {
            val i = d.intAttr("idx") ?: continue
            if (i in out.indices) out[i] = fillOf(d.child("spPr"), out[i]) ?: CLEAR
        }
        return out
    }

    private fun labels(d: XElement?, color: Int? = null): DataLabels? {
        d ?: return null
        val v = d.child("visibility")
        return DataLabels(
            showValue = v?.flag("value") ?: (v == null),
            showCategory = v?.flag("categoryName") == true,
            showSeries = v?.flag("seriesName") == true,
            formatCode = ownFormat(d),
            position = when (d.attr("pos")) {
                "ctr" -> LabelPosition.CENTER
                "inEnd" -> LabelPosition.INSIDE_END
                "inBase" -> LabelPosition.INSIDE_BASE
                else -> null
            },
            hidden = d.children("dataLabelHidden").mapNotNull { it.intAttr("idx") }.toSet(),
            color = textColor(d) ?: color,
        )
    }

    // ---------------------------------------------------------------- data

    private class Values(val numbers: List<Double?>, val format: String?)

    private fun numbers(data: XElement): Values {
        val dims = data.children("numDim")
        val dim = dims.firstOrNull { it.attr("type") == "val" } ?: dims.firstOrNull() ?: return Values(emptyList(), null)
        val level = dim.children("lvl").firstOrNull()?.takeIf { it.child("pt") != null }
        if (level != null) {
            return Values(points(level) { v -> v.trim().toDoubleOrNull()?.takeIf { it.isFinite() } }, level.attr("formatCode")?.takeIf { it.isNotBlank() })
        }
        val from = cells(dim) ?: return Values(emptyList(), null)
        return Values(from.map { it.number }, from.firstOrNull { it.number != null }?.format)
    }

    /** Category labels, of the innermost level when there are several. */
    private fun strings(data: XElement): List<String> {
        val dim = data.children("strDim").firstOrNull { it.attr("type") == "cat" } ?: return emptyList()
        val level = dim.children("lvl").firstOrNull()?.takeIf { it.child("pt") != null }
        return if (level != null) points(level) { it }.map { it ?: "" } else cells(dim)?.map { it.text }.orEmpty()
    }

    /** The labels of each level, from the outermost in. */
    private fun levels(data: XElement): List<List<String>> {
        val dim = data.children("strDim").firstOrNull { it.attr("type") == "cat" } ?: return emptyList()
        val copies = dim.children("lvl").filter { it.child("pt") != null }
        // The file has the innermost level first.
        if (copies.isNotEmpty()) return copies.asReversed().map { l -> points(l) { it }.map { it ?: "" } }
        val f = dim.child("f") ?: return emptyList()
        return cells?.levels(f.text.trim(), byRow = f.attr("dir") == "row")?.map { l -> l.map { it.text } }.orEmpty()
    }

    private fun cells(dim: XElement): List<ChartCell>? {
        val f = dim.child("f") ?: return null
        return cells?.read(f.text.trim(), byRow = f.attr("dir") == "row")
    }

    private fun <T> points(level: XElement, parse: (String) -> T?): List<T?> {
        val pts = level.children("pt")
        val n = (level.intAttr("ptCount") ?: ((pts.maxOfOrNull { it.intAttr("idx") ?: 0 } ?: -1) + 1)).coerceIn(0, MAX_POINTS)
        val out = MutableList<T?>(n) { null }
        for (p in pts) {
            val i = p.intAttr("idx") ?: continue
            if (i in 0 until n) out[i] = parse(p.text)
        }
        return out
    }

    // ---------------------------------------------------------------- axes and text

    private fun axes(els: List<XElement>, plots: List<ChartPlot>): List<ChartAxis> {
        val values = els.filter { it.child("valScaling") != null }
        val share = values.firstOrNull { it.child("units")?.attr("unit") == "percentage" }?.takeIf { plots.any { p -> p.valueAxisId == SHARES } }
        fun axis(e: XElement?, id: Long, isValue: Boolean, position: AxisPosition): ChartAxis {
            val scaling = e?.child("valScaling")
            fun number(name: String) = scaling?.attr(name)?.toDoubleOrNull()
            val fmt = e?.let { ownFormat(it) }
            return ChartAxis(
                id = id,
                isValue = isValue,
                position = position,
                deleted = e == null || e.flag("hidden") == true || e.child("tickLabels") == null,
                min = number("min"),
                max = number("max"),
                majorUnit = number("majorUnit"),
                majorGridlines = e?.child("majorGridlines") != null,
                numberFormat = fmt ?: if (id == SHARES) "0%" else null,
                sourceLinked = fmt == null && id != SHARES,
                title = e?.child("title")?.let { text(it) },
            )
        }
        return listOfNotNull(
            axis(els.firstOrNull { it.child("catScaling") != null }, CATEGORIES, false, AxisPosition.BOTTOM),
            axis(values.firstOrNull { it !== share }, VALUES, true, AxisPosition.LEFT),
            if (plots.any { it.valueAxisId == SHARES }) axis(share, SHARES, true, AxisPosition.RIGHT) else null,
        )
    }

    private fun binFormat(axisEls: List<XElement>): String? = axisEls.firstOrNull { it.child("catScaling") != null }?.let { ownFormat(it) }

    /** The number format an element sets itself, rather than taking that of the cells. */
    private fun ownFormat(e: XElement): String? = e.child("numFmt")?.takeIf { it.flag("sourceLinked") != true }?.attr("formatCode")

    /** Text of a cx:tx: rich paragraphs, or the text of a cell. */
    private fun text(e: XElement): String? {
        val tx = e.child("tx") ?: return null
        tx.child("rich")?.let { rich ->
            return rich.children("p").joinToString("\n") { p -> p.descendants("t").joinToString("") { it.text } }.takeIf { it.isNotBlank() }
        }
        val source = tx.child("txData") ?: return null
        return (source.child("v")?.text ?: source.child("f")?.text?.let { cells?.read(it.trim(), false)?.firstOrNull()?.text })?.takeIf { it.isNotBlank() }
    }

    private fun XElement.flag(name: String): Boolean? = attr(name)?.let { it == "1" || it == "true" }

    // ---------------------------------------------------------------- colors

    /** Automatic color [i] of the chart: one the file overrides, else that of its color style. */
    private fun auto(i: Int): Int {
        val base = styleColor(i) ?: defaultColor(i)
        return overrides[i]?.let { fillOf(it, base) } ?: base
    }

    /** The colors of a color style in turn, then again with each of its variations. */
    private fun styleColor(i: Int): Int? {
        val list = colorStyle?.children?.filter { it.name.endsWith("Clr") }?.takeIf { it.isNotEmpty() } ?: return null
        val base = colors.resolve(list[i % list.size]) ?: return null
        val variations = colorStyle.children("variation")
        val change = variations.getOrNull(i / list.size % variations.size.coerceAtLeast(1))?.children.orEmpty()
        fun part(name: String) = change.firstOrNull { it.name == name }?.floatAttr("val")?.let { it / 100_000f }
        return if (change.isEmpty()) base else Colors.lumModOff(base, part("lumMod") ?: 1f, part("lumOff") ?: 0f)
    }

    companion object {
        private val DRAWN = setOf("waterfall", "funnel", "clusteredColumn", "treemap", "sunburst", "boxWhisker")
        private val TREES = setOf("treemap", "sunburst")
        private const val CATEGORIES = 1L
        private const val VALUES = 2L
        private const val SHARES = 3L
        private const val CLEAR = 0
        private const val EMU_PER_PT = 12700f
        private const val MAX_POINTS = 100_000

        fun isChartEx(root: XElement): Boolean = root.ns.endsWith("/chartex")
    }
}
