package com.officeviewer.ui.chart

import androidx.compose.ui.geometry.Offset
import androidx.compose.ui.geometry.Rect
import androidx.compose.ui.geometry.Size
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.graphics.Path
import androidx.compose.ui.graphics.PathEffect
import androidx.compose.ui.graphics.PathFillType
import androidx.compose.ui.graphics.StrokeCap
import androidx.compose.ui.graphics.StrokeJoin
import androidx.compose.ui.graphics.drawscope.DrawScope
import androidx.compose.ui.graphics.drawscope.Stroke
import androidx.compose.ui.graphics.drawscope.clipRect
import androidx.compose.ui.graphics.drawscope.rotate
import androidx.compose.ui.graphics.drawscope.scale
import androidx.compose.ui.graphics.drawscope.translate
import androidx.compose.ui.graphics.nativeCanvas
import androidx.compose.ui.graphics.toArgb
import androidx.compose.ui.text.TextLayoutResult
import androidx.compose.ui.text.TextMeasurer
import androidx.compose.ui.text.TextStyle
import androidx.compose.ui.text.drawText
import androidx.compose.ui.text.font.FontWeight
import androidx.compose.ui.text.style.TextAlign
import androidx.compose.ui.text.style.TextGeometricTransform
import androidx.compose.ui.text.style.TextOverflow
import androidx.compose.ui.unit.Constraints
import androidx.compose.ui.unit.sp
import com.officeviewer.OfficeFonts
import com.officeviewer.internal.NumberFormatter
import com.officeviewer.internal.chart.AxisScale
import com.officeviewer.internal.chart.SurfaceBands
import com.officeviewer.internal.chart.SurfaceProjection
import com.officeviewer.model.AxisPosition
import com.officeviewer.model.Chart
import com.officeviewer.model.ChartAxis
import com.officeviewer.model.ChartErrorBars
import com.officeviewer.model.ChartGrouping
import com.officeviewer.model.ChartNode
import com.officeviewer.model.ChartPlot
import com.officeviewer.model.ChartSeries
import com.officeviewer.model.ChartTrendline
import com.officeviewer.model.SecondPlot
import com.officeviewer.model.TrendlineType
import com.officeviewer.model.ChartType
import com.officeviewer.model.ChartView3D
import com.officeviewer.model.DataLabels
import com.officeviewer.model.ParentLabels
import com.officeviewer.model.LabelPosition
import com.officeviewer.model.LegendPosition
import com.officeviewer.ui.OfficeStrings
import kotlin.math.abs
import kotlin.math.ceil
import kotlin.math.cos
import kotlin.math.max
import kotlin.math.min
import kotlin.math.pow
import kotlin.math.roundToInt
import kotlin.math.sin
import kotlin.math.sqrt

/**
 * Draws a [Chart] the way Excel 2013 and later draw their default chart style. Coordinates are
 * in points; [measurer] measures text with 1pt = [unit] pixels (its density is [unit]).
 * Keep one instance per view: it caches text layouts.
 */
internal class ChartPainter(private val measurer: TextMeasurer, private val unit: Float, private val strings: OfficeStrings) {

    private data class TextKey(val text: String, val size: Float, val color: Int, val bold: Boolean, val maxW: Int, val lines: Int)

    private val defaultFont = OfficeFonts.resolve("Calibri")
    private val scratchPath = Path()
    private val surfaces = SurfaceRenderer()

    private val cache = object : LinkedHashMap<TextKey, TextLayoutResult>(64, 0.75f, true) {
        override fun removeEldestEntry(eldest: MutableMap.MutableEntry<TextKey, TextLayoutResult>?) = size > 1200
    }

    fun draw(scope: DrawScope, chart: Chart, x: Float, y: Float, w: Float, h: Float, px: Float) = with(scope) {
        if (w <= 0f || h <= 0f) return@with
        clipRect(x, y, x + w, y + h) {
            chart.background?.let { drawRect(Color(it), Offset(x, y), Size(w, h)) }
            chart.border?.let { drawRect(Color(it), Offset(x, y), Size(w, h), style = Stroke(max(0.75f, px))) }
            var area = Rect(x + PAD, y + PAD, x + w - PAD, y + h - PAD)

            chart.title?.let { t ->
                val l = text(t.text, t.sizePt, t.color, t.bold, area.width, 3)
                drawLayout(l, area.center.x - width(l) / 2, area.top)
                area = Rect(area.left, area.top + height(l) + 4f, area.right, area.bottom)
            }
            val surface = chart.plots.firstOrNull { it.type == ChartType.SURFACE && it.series.isNotEmpty() }?.let { Surface(chart, it, area) }
            chart.legend?.let { area = drawLegend(chart, surface, it, area) }
            if (area.width < 10f || area.height < 10f) return@clipRect

            val drawable = chart.plots.filter { it.type != ChartType.UNSUPPORTED && it.series.isNotEmpty() }
            val radars = drawable.filter { it.type == ChartType.RADAR }
            val pie = drawable.firstOrNull { it.type == ChartType.PIE || it.type == ChartType.DOUGHNUT }
            when {
                drawable.isEmpty() -> drawUnsupported(area, chart)
                surface != null -> drawSurface(surface, area, px)
                pie?.second != null -> drawPieOfPie(chart, pie, pie.second, area)
                pie != null -> drawPie(chart, pie, area)
                radars.isNotEmpty() -> drawRadar(chart, radars, area, px)
                drawable[0].type == ChartType.FUNNEL -> drawFunnel(chart, drawable[0], area)
                drawable[0].type == ChartType.TREEMAP -> drawTreemap(chart, drawable[0], area)
                drawable[0].type == ChartType.SUNBURST -> drawSunburst(chart, drawable[0], area)
                else -> Cartesian(this, chart, drawable, area, px).draw()
            }
        }
    }

    // ---------------------------------------------------------------- text

    private fun style(sizePt: Float, color: Int, bold: Boolean): TextStyle {
        val f = defaultFont
        return TextStyle(
            color = Color(color),
            fontSize = sizePt.sp,
            fontFamily = f.family,
            fontWeight = if (bold) FontWeight.Bold else FontWeight.Normal,
            textAlign = TextAlign.Center,
            textGeometricTransform = if (f.scaleX != 1f) TextGeometricTransform(scaleX = f.scaleX) else null,
        )
    }

    /** Measures [s]; with [maxWidth] it wraps to at most [maxLines] lines, then ends with an ellipsis. */
    private fun text(s: String, sizePt: Float, color: Int, bold: Boolean = false, maxWidth: Float? = null, maxLines: Int = 1): TextLayoutResult {
        val mw = maxWidth?.let { (max(it, 1f) * unit).roundToInt() } ?: -1
        return cache.getOrPut(TextKey(s, sizePt, color, bold, mw, maxLines)) {
            measurer.measure(
                s,
                style(sizePt, color, bold),
                overflow = TextOverflow.Ellipsis,
                softWrap = mw > 0 && maxLines > 1,
                maxLines = maxLines,
                constraints = if (mw > 0) Constraints(maxWidth = mw) else Constraints(),
            )
        }
    }

    private fun width(l: TextLayoutResult) = l.size.width / unit
    private fun height(l: TextLayoutResult) = l.size.height / unit

    private fun DrawScope.drawLayout(l: TextLayoutResult, x: Float, y: Float) {
        translate(x, y) { scale(1f / unit, 1f / unit, Offset.Zero) { drawText(l) } }
    }

    /** Draws [l] turned 90° counter-clockwise, centered on (cx, cy). */
    private fun DrawScope.drawVertical(l: TextLayoutResult, cx: Float, cy: Float) {
        translate(cx, cy) {
            rotate(-90f, Offset.Zero) { drawLayout(l, -width(l) / 2, -height(l) / 2) }
        }
    }

    private fun format(v: Double, fmt: String?): String = NumberFormatter.format(v, fmt ?: "General").text

    // ---------------------------------------------------------------- legend

    private class LegendEntry(val label: String, val color: Int, val line: Boolean, val marker: Boolean, val trend: ChartTrendline? = null)

    private fun legendEntries(chart: Chart, surface: Surface?, highestFirst: Boolean): List<LegendEntry> {
        if (surface != null) {
            val limits = surface.bands.limits
            val entries = (0 until surface.bands.count).map { i ->
                val label = "${format(limits[i], surface.format)}-${format(limits[i + 1], surface.format)}"
                LegendEntry(label, surface.color(i) ?: Color.Transparent.toArgb(), surface.plot.wireframe, false)
            }
            return if (highestFirst) entries.reversed() else entries
        }
        val pie = chart.plots.firstOrNull { it.type == ChartType.PIE || it.type == ChartType.DOUGHNUT }
        if (pie != null) {
            val s = pie.series.firstOrNull() ?: return emptyList()
            val n = max(pie.categories.size, s.values.size)
            return (0 until n).map { i ->
                LegendEntry(pie.categories.getOrNull(i) ?: "${i + 1}", s.pointColors?.getOrNull(i) ?: s.color, false, false)
            }.filterIndexed { i, _ -> i !in chart.legendLeftOut }
        }
        chart.plots.firstOrNull { it.type == ChartType.WATERFALL }?.let { p ->
            val names = listOf(strings.chartIncrease, strings.chartDecrease, strings.chartTotal)
            return names.zip(p.changeColors) { name, color -> LegendEntry(name, color, false, false) }
        }
        chart.plots.firstOrNull { it.nodes.isNotEmpty() }?.let { p ->
            return p.nodes.distinctBy { it.label }.map { LegendEntry(it.label, it.color, false, false) }
        }
        val shown = chart.plots.filter { it.type != ChartType.UNSUPPORTED && it.showInLegend }
        val series = shown.flatMap { p ->
            p.series.map { s ->
                val lineLike = p.type == ChartType.LINE || p.type == ChartType.SCATTER || p.type == ChartType.RADAR && !p.filled
                LegendEntry(s.name, s.color, lineLike && s.showLine, lineLike && s.showMarkers || p.type == ChartType.BUBBLE)
            }
        }
        val trends = shown.flatMap { it.series }.flatMap { s ->
            s.trendlines.map { LegendEntry(it.name ?: strings.trendlineName(it.type, it.period, s.name), it.color, line = true, marker = false, trend = it) }
        }
        return (series + trends).filterIndexed { i, _ -> i !in chart.legendLeftOut }
    }

    private fun DrawScope.drawLegend(chart: Chart, surface: Surface?, pos: LegendPosition, area: Rect): Rect {
        val vertical = pos == LegendPosition.LEFT || pos == LegendPosition.RIGHT
        val entries = legendEntries(chart, surface, highestFirst = vertical)
        if (entries.isEmpty()) return area
        val maxTextW = if (vertical) area.width * 0.3f else area.width * 0.8f
        val layouts = entries.map { text(it.label, chart.legendSizePt, chart.textColor, false, maxTextW, 1) }
        val k = chart.legendSizePt / 9f
        fun swatchW(e: LegendEntry) = (if (e.line || e.marker) 14f else 6f) * k
        val entryW = entries.indices.map { swatchW(entries[it]) + 3f + width(layouts[it]) }
        val lineH = layouts.maxOf { height(it) } + 2f
        return if (vertical) {
            val legendW = entryW.max()
            val totalH = min(lineH * entries.size, area.height)
            val lx = if (pos == LegendPosition.RIGHT) area.right - legendW else area.left
            var ly = area.center.y - totalH / 2
            for (i in entries.indices) {
                if (ly + lineH > area.bottom + 0.5f) break
                drawLegendEntry(entries[i], layouts[i], lx, ly, lineH, k)
                ly += lineH
            }
            if (pos == LegendPosition.RIGHT) {
                Rect(area.left, area.top, lx - 8f, area.bottom)
            } else {
                Rect(lx + legendW + 8f, area.top, area.right, area.bottom)
            }
        } else {
            // Rows of entries, each row centered.
            val rows = ArrayList<MutableList<Int>>()
            var rowW = 0f
            for (i in entries.indices) {
                val ew = entryW[i] + 10f
                if (rows.isEmpty() || rowW + ew > area.width) {
                    rows.add(ArrayList())
                    rowW = 0f
                }
                rows.last().add(i)
                rowW += ew
            }
            val shown = rows.take(max(1, (area.height * 0.3f / lineH).toInt()))
            val totalH = shown.size * lineH
            var ly = if (pos == LegendPosition.TOP) area.top else area.bottom - totalH
            for (row in shown) {
                val w = row.sumOf { (entryW[it] + 10f).toDouble() }.toFloat() - 10f
                var lx = area.center.x - w / 2
                for (i in row) {
                    drawLegendEntry(entries[i], layouts[i], lx, ly, lineH, k)
                    lx += entryW[i] + 10f
                }
                ly += lineH
            }
            if (pos == LegendPosition.TOP) {
                Rect(area.left, area.top + totalH + 6f, area.right, area.bottom)
            } else {
                Rect(area.left, area.top, area.right, area.bottom - totalH - 6f)
            }
        }
    }

    private fun DrawScope.drawLegendEntry(e: LegendEntry, l: TextLayoutResult, x: Float, y: Float, lineH: Float, k: Float) {
        val cy = y + lineH / 2
        val c = Color(e.color)
        val sw = (if (e.line || e.marker) 14f else 6f) * k
        if (e.trend != null) drawLine(c, Offset(x, cy), Offset(x + sw, cy), min(e.trend.lineWidthPt, 3f) * k, pathEffect = dashes(e.trend.dashes, min(e.trend.lineWidthPt, 3f) * k))
        else if (e.line) drawLine(c, Offset(x, cy), Offset(x + sw, cy), 2f * k, cap = StrokeCap.Round)
        if (e.marker) drawCircle(c, 2.5f * k, Offset(x + sw / 2, cy))
        if (!e.line && !e.marker) drawRect(c, Offset(x, cy - sw / 2), Size(sw, sw))
        drawLayout(l, x + sw + 3f, cy - height(l) / 2)
    }

    // ---------------------------------------------------------------- pie and doughnut

    private fun DrawScope.drawPie(chart: Chart, plot: ChartPlot, area: Rect) {
        val background = chart.background
        val doughnut = plot.type == ChartType.DOUGHNUT
        val series = if (doughnut) plot.series else plot.series.take(1)
        val r = min(area.width, area.height) / 2 * 0.95f
        val center = area.center
        val hole = if (doughnut) r * (plot.holeSizePct.coerceIn(10f, 90f) / 100f) else 0f
        val ring = (r - hole) / series.size
        val sep = Color(background ?: Chart.WHITE)
        series.forEachIndexed { si, s ->
            val rIn = hole + si * ring
            val rOut = rIn + ring
            val values = s.values.map { it?.takeIf { v -> v > 0 } ?: 0.0 }
            val total = values.sum()
            if (total <= 0) return@forEachIndexed
            // Slices start at 12 o'clock and go clockwise.
            var start = -90f + plot.firstSliceAngle
            for (i in values.indices) {
                val sweep = (values[i] / total * 360).toFloat()
                if (sweep <= 0f) continue
                val path = sector(center, rIn, rOut, start, sweep)
                drawPath(path, Color(s.pointColors?.getOrNull(i) ?: s.color))
                drawPath(path, sep, style = Stroke(0.75f, join = StrokeJoin.Round))
                s.labels?.takeIf { it.showValue || it.showPercent || it.showCategory }?.let { lb ->
                    val l = sliceLabel(chart, s, lb, plot.categories.getOrNull(i), s.values[i] ?: 0.0, total)
                    val mid = Math.toRadians((start + sweep / 2).toDouble())
                    val rr = if (doughnut) (rIn + rOut) / 2 else rOut * 0.65f
                    val lx = center.x + (rr * cos(mid)).toFloat()
                    val ly = center.y + (rr * sin(mid)).toFloat()
                    drawLayout(l, lx - width(l) / 2, ly - height(l) / 2)
                }
                start += sweep
            }
        }
    }

    private fun sliceLabel(chart: Chart, s: ChartSeries, lb: DataLabels, name: String?, value: Double, total: Double): TextLayoutResult {
        val parts = listOfNotNull(
            name.takeIf { lb.showCategory },
            if (lb.showValue) format(value, lb.formatCode ?: s.formatCode) else null,
            if (lb.showPercent) format(value / total, "0%") else null,
        )
        return text(parts.joinToString(", "), chart.textSizePt, lb.color ?: LABEL_DARK)
    }

    /** The pie at the left, with the slice for the rest facing the second plot at the right. */
    private fun DrawScope.drawPieOfPie(chart: Chart, plot: ChartPlot, second: SecondPlot, area: Rect) {
        class Slice(val index: Int, val value: Double, val name: String?, val color: Int)

        val s = plot.series.first()
        val all = s.values.mapIndexed { i, v -> Slice(i, v?.takeIf { it > 0 } ?: 0.0, plot.categories.getOrNull(i), s.pointColors?.getOrNull(i) ?: s.color) }
        val total = all.sumOf { it.value }
        if (total <= 0) return
        val (apart, own) = all.filter { it.value > 0 }.partition { it.index in second.points }
        val rest = Slice(all.size, apart.sumOf { it.value }, strings.chartOther, second.restColor)

        // Everything in widths of the pie's radius first.
        val size = second.sizePct / 100f
        val secondW = if (second.bar) size else size * 2
        val gap = second.gapWidthPct / 200f * (2 + secondW) / 2
        val r = min(area.width / (2 + gap + secondW), area.height / 2 / max(1f, size)) * 0.95f
        val left = area.center.x - r * (2 + gap + secondW) / 2
        val center = Offset(left + r, area.center.y)
        val from = left + r * (2 + gap)
        val sep = Color(chart.background ?: Chart.WHITE)
        val lb = s.labels?.takeIf { it.showValue || it.showPercent || it.showCategory }
        fun label(slice: Slice, at: Offset) {
            if (lb == null || slice.index in lb.hidden) return
            val l = sliceLabel(chart, s, lb, slice.name, slice.value, total)
            drawLayout(l, at.x - width(l) / 2, at.y - height(l) / 2)
        }
        fun pie(slices: List<Slice>, c: Offset, radius: Float, first: Float) {
            val sum = slices.sumOf { it.value }
            var start = first
            for (slice in slices) {
                val sweep = (slice.value / sum * 360).toFloat()
                val path = sector(c, 0f, radius, start, sweep)
                drawPath(path, Color(slice.color))
                drawPath(path, sep, style = Stroke(0.75f, join = StrokeJoin.Round))
                val mid = Math.toRadians((start + sweep / 2).toDouble())
                val away = if (slices.size == 1) 0f else radius * 0.65f
                label(slice, Offset(c.x + (away * cos(mid)).toFloat(), c.y + (away * sin(mid)).toFloat()))
                start += sweep
            }
        }
        val half = (rest.value / total * 180).toFloat()
        second.lineColor?.let { color ->
            // From the corners of the slice, or from the top and bottom of the pie when it is more than half.
            val a = Math.toRadians(min(half, 90f).toDouble())
            val x = center.x + (r * cos(a)).toFloat()
            val y = (r * sin(a)).toFloat()
            val to = if (second.bar) from else from + r * size
            for (side in listOf(-1, 1)) drawLine(Color(color), Offset(x, center.y + side * y), Offset(to, center.y + side * r * size), second.lineWidthPt)
        }
        pie(own + rest, center, r, half)
        if (!second.bar) return pie(apart, Offset(from + r * size, center.y), r * size, -90f)
        var top = center.y - r * size
        for (slice in apart) {
            val h = (slice.value / rest.value * r * size * 2).toFloat()
            val box = Rect(from, top, from + r * secondW, top + h)
            drawRect(Color(slice.color), box.topLeft, box.size)
            drawRect(sep, box.topLeft, box.size, style = Stroke(0.75f))
            label(slice, box.center)
            top += h
        }
    }

    private fun sector(c: Offset, rIn: Float, rOut: Float, start: Float, sweep: Float): Path = scratchPath.apply {
        reset()
        fillType = PathFillType.NonZero
        val outer = Rect(c.x - rOut, c.y - rOut, c.x + rOut, c.y + rOut)
        val inner = Rect(c.x - rIn, c.y - rIn, c.x + rIn, c.y + rIn)
        if (sweep >= 359.99f) {
            addOval(outer)
            if (rIn > 0f) addOval(inner)
            fillType = PathFillType.EvenOdd
            return@apply
        }
        arcTo(outer, start, sweep, forceMoveTo = true)
        if (rIn > 0f) arcTo(inner, start + sweep, -sweep, forceMoveTo = false) else lineTo(c.x, c.y)
        close()
    }

    // ---------------------------------------------------------------- funnel

    /** Bars in the middle of the chart, the first at the top, with their categories at the left. */
    private fun DrawScope.drawFunnel(chart: Chart, plot: ChartPlot, area: Rect) {
        val ser = plot.series[0]
        val n = ser.values.size
        val largest = ser.values.maxOf { abs(it ?: 0.0) }
        if (n == 0 || largest == 0.0) return
        val names = if (chart.axes.firstOrNull { it.id == plot.categoryAxisId }?.deleted == true) {
            emptyList()
        } else {
            List(n) { text(plot.categories.getOrNull(it) ?: "${it + 1}", chart.textSizePt, chart.textColor, false, area.width * 0.35f) }
        }
        val left = area.left + if (names.isEmpty()) 0f else names.maxOf { width(it) } + 6f
        val band = area.height / n
        val bar = band / (1 + (plot.gapWidthPct / 100f).coerceIn(0f, 5f))
        val center = (left + area.right) / 2
        // Labels that would run into each other are left out, as on other category axes.
        val step = if (names.isEmpty()) 1 else max(1, ceil(names.maxOf { height(it) } / band).toInt())
        for (i in 0 until n) {
            val y = area.top + band * (i + 0.5f)
            names.getOrNull(i)?.takeIf { i % step == 0 }?.let { drawLayout(it, left - 6f - width(it), y - height(it) / 2) }
            val w = (abs(ser.values[i] ?: continue) / largest).toFloat() * (area.right - left)
            val at = Offset(center - w / 2, y - bar / 2)
            drawRect(Color(ser.pointColors?.getOrNull(i) ?: ser.color), at, Size(w, bar))
            ser.outline?.let { drawRect(Color(it), at, Size(w, bar), style = Stroke(0.75f)) }
            if (i % step == 0) label(chart, plot, ser, i)?.let { drawLayout(it, center - width(it) / 2, y - height(it) / 2) }
        }
    }

    // ---------------------------------------------------------------- treemap and sunburst

    private fun nodeLabel(node: ChartNode, ser: ChartSeries, lb: DataLabels): String = listOfNotNull(
        ser.name.takeIf { lb.showSeries },
        node.label.takeIf { lb.showCategory && it.isNotEmpty() },
        format(node.value, lb.formatCode ?: ser.formatCode).takeIf { lb.showValue },
    ).joinToString(", ")

    /** [s] in at most [w] by [h], broken between words only; null where it does not fit. */
    private fun fitting(s: String, sizePt: Float, color: Int, w: Float, h: Float): TextLayoutResult? {
        if (s.isEmpty() || w <= 0f) return null
        val lines = (h / height(text("0", sizePt, color))).toInt()
        if (lines < 1 || s.split(' ').any { width(text(it, sizePt, color)) > w }) return null
        return text(s, sizePt, color, false, w, lines).takeIf { !it.hasVisualOverflow && !it.isLineEllipsized(it.lineCount - 1) }
    }

    /** Each branch is a rectangle holding those of its children, the largest at the top left. */
    private fun DrawScope.drawTreemap(chart: Chart, plot: ChartPlot, area: Rect) {
        val ser = plot.series[0]
        val lb = ser.labels
        val color = lb?.color ?: Chart.WHITE
        val nameSize = chart.textSizePt * PARENT_SCALE

        fun split(nodes: List<ChartNode>, r: Rect): List<Pair<ChartNode, Rect>> {
            val sorted = nodes.sortedByDescending { it.value }
            return sorted.zip(TreemapLayout.split(sorted.map { it.value }, r))
        }
        fun leaves(node: ChartNode, r: Rect): List<Pair<ChartNode, Rect>> =
            if (node.children.isEmpty()) listOf(node to r) else split(node.children, r).flatMap { (n, part) -> leaves(n, part) }

        for ((branch, r) in split(plot.nodes, area)) {
            val named = branch.children.isNotEmpty() && lb?.showCategory == true && plot.parentLabels != ParentLabels.NONE
            val name = if (named) fitting(branch.label, nameSize, color, r.width - 6f, min(r.height - 4f, r.height * 0.6f)) else null
            var inside = r
            if (name != null && plot.parentLabels == ParentLabels.BANNER) {
                val h = height(name) + 4f
                drawRect(Color(branch.color), r.topLeft, Size(r.width, h))
                ser.outline?.let { drawRect(Color(it), r.topLeft, Size(r.width, h), style = Stroke(NODE_LINE)) }
                inside = Rect(r.left, r.top + h, r.right, r.bottom)
            }
            val over = name?.takeIf { plot.parentLabels == ParentLabels.OVERLAPPING }
            for ((n, part) in leaves(branch, inside)) {
                if (part.width <= 0f || part.height <= 0f) continue
                drawRect(Color(n.color), part.topLeft, part.size)
                ser.outline?.let { drawRect(Color(it), part.topLeft, part.size, style = Stroke(NODE_LINE)) }
                if (lb == null || n.index in lb.hidden) continue
                // Values under the name of their branch have their own label below it.
                val covered = over != null && part.left < r.left + 3f + width(over) && part.top < r.top + 2f + height(over)
                val top = if (covered) r.top + 2f + height(over!!) else part.top + 2f
                fitting(nodeLabel(n, ser, lb), chart.textSizePt, color, part.width - 6f, part.bottom - 2f - top)
                    ?.let { drawLayout(it, part.left + 3f, top) }
            }
            name?.let { drawLayout(it, r.left + 3f, r.top + 2f) }
        }
    }

    /** The outermost branches are the innermost ring; each ring divides the one inside it. */
    private fun DrawScope.drawSunburst(chart: Chart, plot: ChartPlot, area: Rect) {
        val ser = plot.series[0]
        val lb = ser.labels
        val color = lb?.color ?: Chart.WHITE
        fun depth(n: ChartNode): Int = 1 + (n.children.maxOfOrNull { depth(it) } ?: 0)
        val r = min(area.width, area.height) / 2 * 0.95f
        val ring = r / (plot.nodes.maxOf { depth(it) } + SUNBURST_HOLE)

        fun draw(nodes: List<ChartNode>, level: Int, from: Float, sweep: Float) {
            val total = nodes.sumOf { it.value }
            var start = from
            val rIn = ring * (level + SUNBURST_HOLE)
            for (n in nodes.sortedByDescending { it.value }) {
                val part = (n.value / total * sweep).toFloat()
                if (part > 0f && n.label.isNotEmpty()) {
                    val path = sector(area.center, rIn, rIn + ring, start, part)
                    drawPath(path, Color(n.color))
                    ser.outline?.let { drawPath(path, Color(it), style = Stroke(NODE_LINE, join = StrokeJoin.Round)) }
                    val room = if (part >= 180f) ring * 2 else 2 * rIn * sin(Math.toRadians(part / 2.0)).toFloat()
                    val hidden = lb == null || n.children.isEmpty() && n.index in lb.hidden
                    if (!hidden) {
                        fitting(nodeLabel(n, ser, lb!!), chart.textSizePt, color, ring - 4f, room)?.let { l ->
                            // Along the radius, and never upside down.
                            val a = start + part / 2
                            val left = cos(Math.toRadians(a.toDouble())) < -1e-3
                            val mid = rIn + ring / 2
                            translate(area.center.x, area.center.y) {
                                rotate(if (left) a + 180f else a, Offset.Zero) {
                                    drawLayout(l, (if (left) -mid else mid) - width(l) / 2, -height(l) / 2)
                                }
                            }
                        }
                    }
                }
                if (n.children.isNotEmpty()) draw(n.children, level + 1, start, part)
                start += part
            }
        }
        draw(plot.nodes, 0, -90f, 360f)
    }

    private fun DrawScope.drawUnsupported(area: Rect, chart: Chart) {
        val name = chart.plots.firstOrNull()?.sourceName?.removeSuffix("Chart") ?: ""
        val l = text(strings.chartUnsupported(name), chart.textSizePt + 1f, chart.textColor, false, area.width, 3)
        drawLayout(l, area.center.x - width(l) / 2, area.center.y - height(l) / 2)
    }

    // ---------------------------------------------------------------- bar, line, area, scatter, bubble

    /** Axes, gridlines and series of the chart types drawn against axes. */
    private inner class Cartesian(
        val scope: DrawScope,
        val chart: Chart,
        val plots: List<ChartPlot>,
        val outer: Rect,
        val px: Float,
    ) {
        val horizontal = plots.any { it.type == ChartType.BAR && it.horizontal }
        val scatterOnly = plots.all { it.type.isXY }
        val nCat = plots.filter { !it.type.isXY }
            .maxOfOrNull { p -> max(p.categories.size, p.series.maxOfOrNull { it.values.size } ?: 0) }?.coerceAtLeast(1) ?: 1
        val categories = plots.firstOrNull { it.categories.isNotEmpty() && !it.type.isXY }?.categories
            ?: List(nCat) { "${it + 1}" }

        private fun forecast(length: (ChartTrendline) -> Double): Int =
            if (scatterOnly) 0 else ceil((plots.filter { !it.type.isXY }.maxOf { p -> p.series.maxOf { s -> s.trendlines.filter { it.type != TrendlineType.MOVING_AVERAGE }.maxOfOrNull(length) ?: 0.0 } }) - 0.5).coerceIn(0.0, MAX_FORECAST).toInt()

        /** Empty places before the first category and after the last, for the forecasts of trendlines. */
        val lead = forecast { 1 - it.from }
        val tail = forecast { it.to - nCat }
        val slots = lead + nCat + tail

        fun axis(id: Long?): ChartAxis? = chart.axes.firstOrNull { it.id == id }

        val primary = plots.firstOrNull { horizontal && !it.type.isXY } ?: plots.first()
        val primaryValAx = axis(primary.valueAxisId)
        val catAx = axis((plots.firstOrNull { !it.type.isXY } ?: primary).categoryAxisId)

        /** Scatter and bubble plots with an axis for their X values, and that axis; the others count categories, or go by the values of horizontal bars. */
        val xyPlots = plots.filter { p -> p.type.isXY && (scatterOnly || chart.xAxisOf(p).let { it != null && !(horizontal && it.id == primary.valueAxisId) }) }
        val xAx = xyPlots.firstOrNull()?.let { axis(it.categoryAxisId) }

        /** Points across horizontal bars: they do not go the way the bars do, but have their Y values up the side. */
        private fun crosses(p: ChartPlot) = horizontal && p.type.isXY

        /** Those with an axis for that, and the axis; the others count categories. */
        val crossPlots = plots.filter { crosses(it) && chart.yAxisOf(it) != null }
        val crossAx = crossPlots.firstOrNull()?.let { chart.yAxisOf(it) }

        /** A plot on a second value axis (one placed at the right or top). */
        fun isSecondary(p: ChartPlot) = !crosses(p) && p.valueAxisId != null && p.valueAxisId != primary.valueAxisId &&
            axis(p.valueAxisId)?.position.let { it == AxisPosition.RIGHT || it == AxisPosition.TOP }

        fun percent(p: ChartPlot) = p.grouping == ChartGrouping.PERCENT_STACKED && !p.type.isXY
        fun stacked(p: ChartPlot) = p.grouping != ChartGrouping.CLUSTERED && !p.type.isXY

        /** For each series, the values it is drawn from and to, after stacking and percent scaling. */
        fun stackedValues(p: ChartPlot): List<Pair<List<Double?>, List<Double?>>> {
            val n = max(nCat, p.series.maxOfOrNull { it.values.size } ?: 0)
            if (p.type == ChartType.WATERFALL) return p.series.map { waterfall(it.values, p.totals, n) }
            if (!stacked(p)) return p.series.map { s -> List(n) { 0.0 } to List(n) { s.values.getOrNull(it) } }
            val pos = DoubleArray(n)
            val neg = DoubleArray(n)
            val totals = DoubleArray(n) { i -> p.series.sumOf { abs(it.values.getOrNull(i) ?: 0.0) } }
            return p.series.map { s ->
                val from = ArrayList<Double?>(n)
                val to = ArrayList<Double?>(n)
                for (i in 0 until n) {
                    var v = s.values.getOrNull(i)
                    if (v == null) {
                        from.add(null)
                        to.add(null)
                        continue
                    }
                    if (percent(p)) v = if (totals[i] == 0.0) 0.0 else v / totals[i]
                    // Bars stack negatives downwards on their own; lines and areas keep one running sum.
                    val down = v < 0 && p.type == ChartType.BAR
                    val base = if (down) neg[i] else pos[i]
                    from.add(base)
                    to.add(base + v)
                    if (down) neg[i] = base + v else pos[i] = base + v
                }
                from to to
            }
        }

        /** Each value starts where the last one ended, except that totals start from zero. */
        fun waterfall(values: List<Double?>, totals: Set<Int>, n: Int): Pair<List<Double?>, List<Double?>> {
            val from = ArrayList<Double?>(n)
            val to = ArrayList<Double?>(n)
            var level = 0.0
            for (i in 0 until n) {
                val v = values.getOrNull(i)
                if (i in totals) level = 0.0
                from.add(v?.let { level })
                level += v ?: 0.0
                to.add(v?.let { level })
            }
            return from to to
        }

        val stacks = plots.associateWith { stackedValues(it) }

        // ---- bubbles

        /** Diameter of bubble [i] as a part of the largest one; null when it is not drawn. */
        fun bubble(p: ChartPlot, s: ChartSeries, i: Int): Float? {
            val v = if (s.bubbleSizes == null) 1.0 else s.bubbleSizes.getOrNull(i) ?: return null
            if (v == 0.0 || v < 0 && !p.showNegativeBubbles) return null
            val part = (abs(v) / largestBubble).toFloat()
            return if (p.sizeIsWidth) part else sqrt(part)
        }

        val largestBubble: Double = plots.filter { it.type == ChartType.BUBBLE }.maxOfOrNull { p ->
            p.series.maxOfOrNull { s ->
                s.bubbleSizes?.maxOfOrNull { v -> if (v == null || v < 0 && !p.showNegativeBubbles) 0.0 else abs(v) } ?: 1.0
            } ?: 0.0
        } ?: 0.0

        fun largestDiameter(p: ChartPlot, plot: Rect) = min(plot.width, plot.height) * 0.25f * p.bubbleScalePct / 100f

        /** [range] of the X values, or the Y values, made wider so that the bubbles fit in [plot]. */
        fun roomForBubbles(range: Pair<Double, Double>, plot: Rect, x: Boolean, use: (ChartPlot) -> Boolean): Pair<Double, Double> {
            var (lo, hi) = range
            val length = if (x) plot.width else plot.height
            for (p in plots) if (p.type == ChartType.BUBBLE && use(p)) for (s in p.series) for (i in s.values.indices) {
                val v = (if (x) xOf(s, i) else s.values[i]) ?: continue
                val r = (bubble(p, s, i) ?: continue) * largestDiameter(p, plot) / 2 / length * (range.second - range.first)
                lo = min(lo, v - r)
                hi = max(hi, v + r)
            }
            return lo to hi
        }

        /** Where the error bar [e] of point [i] starts, and its ends towards larger and smaller values; null when it has none. */
        fun reach(p: ChartPlot, series: Int, e: ChartErrorBars, i: Int): Triple<Double, Double, Double>? {
            val ser = p.series[series]
            val plus = e.plus.getOrNull(i)
            val minus = e.minus.getOrNull(i)
            if (plus == null && minus == null) return null
            if (!e.vertical) {
                val at = e.center ?: xOf(ser, i) ?: return null
                return Triple(at, at + (plus ?: 0.0), at - (minus ?: 0.0))
            }
            val (from, to) = stacks.getValue(p)[series]
            val end = to.getOrNull(i) ?: return null
            val at = if (stacked(p)) end else e.center ?: end
            // In a chart of percentages the bars shrink with the values.
            val value = ser.values.getOrNull(i) ?: return null
            val part = if (!percent(p)) 1.0 else if (value == 0.0) 0.0 else abs((end - (from[i] ?: 0.0)) / value)
            return Triple(at, at + (plus ?: 0.0) * part, at - (minus ?: 0.0) * part)
        }

        /** Points of trendline [t] with values from start to end, close enough to look curved. */
        fun curve(t: ChartTrendline, logX: Boolean): List<Pair<Double, Double>> {
            // On a logarithmic axis even a line is curved.
            val straight = catAx?.logBase == null && xAx?.logBase == null && crossAx?.logBase == null && primaryValAx?.logBase == null && secValAx?.logBase == null
            if (t.type == TrendlineType.LINEAR && straight) return listOf(t.from, t.to).map { it to t.valueAt(it) }
            if (t.type == TrendlineType.MOVING_AVERAGE) return emptyList()
            val byPowers = logX && t.from > 0
            return List(CURVE_STEPS + 1) { i ->
                val f = i.toDouble() / CURVE_STEPS
                val x = if (byPowers) t.from * (t.to / t.from).pow(f) else t.from + (t.to - t.from) * f
                x to t.valueAt(x)
            }.filter { it.second.isFinite() }
        }

        fun xOf(s: ChartSeries, i: Int): Double? = if (s.xValues?.any { it != null } == true) s.xValues.getOrNull(i) else i + 1.0

        fun extent(sec: Boolean): Pair<Double, Double> {
            var lo = Double.POSITIVE_INFINITY
            var hi = Double.NEGATIVE_INFINITY
            for (p in plots) {
                if (crosses(p)) {
                    if (!sec && p !in xyPlots) xExtent(listOf(p))?.let { (from, to) -> lo = min(lo, from); hi = max(hi, to) }
                    continue
                }
                if (isSecondary(p) != sec) continue
                if (p.type == ChartType.BOX_WHISKER) {
                    for (b in p.series.flatMap { it.boxes }.filterNotNull()) {
                        for (v in if (b.showOutliers) b.outliers + b.low + b.high else listOf(b.low, b.high)) { lo = min(lo, v); hi = max(hi, v) }
                        if (b.showMean) { lo = min(lo, b.mean); hi = max(hi, b.mean) }
                    }
                    continue
                }
                for ((from, to) in stacks.getValue(p)) {
                    val fromCounts = stacked(p) || p.type == ChartType.BAR || p.type == ChartType.WATERFALL || p.type == ChartType.AREA
                    for (v in to) if (v != null) { lo = min(lo, v); hi = max(hi, v) }
                    if (fromCounts) for (v in from) if (v != null) { lo = min(lo, v); hi = max(hi, v) }
                }
                p.series.forEachIndexed { si, s ->
                    for (e in s.errorBars) if (e.vertical) for (i in s.values.indices) {
                        for (v in reach(p, si, e, i)?.toList().orEmpty()) { lo = min(lo, v); hi = max(hi, v) }
                    }
                }
                for (t in p.series.flatMap { it.trendlines }) for ((_, v) in curve(t, false)) if (v.isFinite()) { lo = min(lo, v); hi = max(hi, v) }
            }
            if (lo > hi) return 0.0 to 1.0
            return lo to hi
        }

        val hasSecondary = plots.any { isSecondary(it) }
        val secValAx = plots.firstOrNull { isSecondary(it) }?.let { axis(it.valueAxisId) }

        fun valueFormat(sec: Boolean): String {
            val ax = if (sec) secValAx else primaryValAx
            val ps = plots.filter { isSecondary(it) == sec && !crosses(it) }
            if (ps.any { percent(it) }) return ax?.numberFormat?.takeIf { !ax.sourceLinked } ?: "0%"
            if (ax?.numberFormat != null && !ax.sourceLinked) return ax.numberFormat
            return ps.firstNotNullOfOrNull { p -> p.series.firstNotNullOfOrNull { it.formatCode } }
                ?: ax?.numberFormat ?: "General"
        }

        fun scaleFor(sec: Boolean, plot: Rect): AxisScale {
            val lengthPt = if (horizontal) plot.width else plot.height
            val ax = if (sec) secValAx else primaryValAx
            val (lo, hi) = roomForBubbles(extent(sec), plot, x = horizontal) { isSecondary(it) == sec && !(horizontal && it in xyPlots) }
            val pct = plots.any { isSecondary(it) == sec && percent(it) }
            val labelSpace = (if (horizontal) 50f else 22f) * chart.textSizePt / 9f
            ax?.logBase?.let { base ->
                val least = plots.filter { isSecondary(it) == sec && !(horizontal && it in xyPlots) }
                    .flatMap { p -> p.series.flatMap { s -> if (crosses(p)) s.values.indices.map { xOf(s, it) } else s.values } }.filter { it != null && it > 0 }.minOfOrNull { it!! }
                return AxisScale.logarithmic(least ?: 1.0, hi, base, ax.min, ax.max, (lengthPt / labelSpace).toInt())
            }
            return AxisScale.compute(
                lo, hi,
                fixedMin = ax?.min ?: if (pct && lo >= 0) 0.0 else null,
                fixedMax = ax?.max ?: if (pct && hi <= 1.0) 1.0 else null,
                fixedUnit = ax?.majorUnit,
                maxTicks = max(2, (lengthPt / labelSpace).toInt()),
            )
        }

        /** The least and greatest X value of some scatter and bubble plots; null when they have none. */
        private fun xExtent(of: List<ChartPlot>): Pair<Double, Double>? {
            var lo = Double.POSITIVE_INFINITY
            var hi = Double.NEGATIVE_INFINITY
            for (p in of) for (s in p.series) {
                for (i in s.values.indices) xOf(s, i)?.let { v -> lo = min(lo, v); hi = max(hi, v) }
                for (e in s.errorBars) if (!e.vertical) for (i in s.values.indices) {
                    for (v in reach(p, p.series.indexOf(s), e, i)?.toList().orEmpty()) { lo = min(lo, v); hi = max(hi, v) }
                }
                for (t in s.trendlines) if (t.type != TrendlineType.MOVING_AVERAGE) { lo = min(lo, t.from); hi = max(hi, t.to) }
            }
            return if (lo > hi) null else lo to hi
        }

        /** Scale of the Y values of points across horizontal bars. */
        fun crossScale(plot: Rect): AxisScale {
            var lo = Double.POSITIVE_INFINITY
            var hi = Double.NEGATIVE_INFINITY
            for (p in crossPlots) p.series.forEachIndexed { si, s ->
                for (v in s.values) if (v != null) { lo = min(lo, v); hi = max(hi, v) }
                for (e in s.errorBars) if (e.vertical) for (i in s.values.indices) {
                    for (v in reach(p, si, e, i)?.toList().orEmpty()) { lo = min(lo, v); hi = max(hi, v) }
                }
                for (t in s.trendlines) for ((_, v) in curve(t, false)) { lo = min(lo, v); hi = max(hi, v) }
            }
            if (lo > hi) {
                lo = 0.0
                hi = 1.0
            }
            val most = max(2, (plot.height / (22f * chart.textSizePt / 9f)).toInt())
            crossAx?.logBase?.let { base ->
                val least = crossPlots.flatMap { p -> p.series.flatMap { it.values } }.filter { it != null && it > 0 }.minOfOrNull { it!! }
                return AxisScale.logarithmic(least ?: 1.0, hi, base, crossAx.min, crossAx.max, most)
            }
            val (from, to) = roomForBubbles(lo to hi, plot, x = false) { it in crossPlots }
            return AxisScale.compute(from, to, crossAx?.min, crossAx?.max, crossAx?.majorUnit, most)
        }

        fun crossFormat(): String = crossAx?.numberFormat?.takeIf { !crossAx.sourceLinked }
            ?: crossPlots.firstNotNullOfOrNull { p -> p.series.firstNotNullOfOrNull { it.formatCode } } ?: crossAx?.numberFormat ?: "General"

        /** X scale of scatter and bubble charts. */
        fun scatterXScale(plot: Rect): AxisScale {
            val (lo, hi) = xExtent(xyPlots) ?: (0.0 to 1.0)
            xAx?.logBase?.let { base ->
                val least = xyPlots.flatMap { p -> p.series.flatMap { s -> s.values.indices.mapNotNull { xOf(s, it) } } }.filter { it > 0 }.minOrNull()
                return AxisScale.logarithmic(least ?: 1.0, hi, base, xAx.min, xAx.max, (plot.width / 50f).toInt())
            }
            val (from, to) = roomForBubbles(lo to hi, plot, x = true) { it in xyPlots }
            return AxisScale.compute(from, to, xAx?.min, xAx?.max, xAx?.majorUnit, max(2, (plot.width / 50f).toInt()))
        }

        fun xFormat(): String = xAx?.numberFormat?.takeIf { !xAx.sourceLinked }
            ?: xyPlots.firstNotNullOfOrNull { p -> p.series.firstNotNullOfOrNull { it.xFormatCode } } ?: xAx?.numberFormat ?: "General"

        fun draw() = with(scope) {
            val sampleH = height(text("0", chart.textSizePt, chart.textColor))
            val valAxShown = primaryValAx?.deleted != true
            val catAxShown = catAx?.deleted != true
            val secShown = hasSecondary && secValAx?.deleted != true
            // The points have an X axis besides the categories; it goes to the free side.
            val ownX = !scatterOnly && xyPlots.isNotEmpty()
            val ownXShown = ownX && xAx?.deleted != true
            val ownXBelow = !(if (horizontal) valAxShown else catAxShown) && xAx?.position != AxisPosition.TOP
            // Their Y axis is at the right, unless the categories leave it the other side.
            val crossShown = crossAx != null && !crossAx.deleted
            val crossLeft = !catAxShown && crossAx?.position == AxisPosition.LEFT
            val valFmt = valueFormat(false)
            val secFmt = valueFormat(true)
            fun valueLabelW(s: AxisScale, fmt: String) =
                s.ticks.maxOfOrNull { width(text(format(it, fmt), chart.textSizePt, chart.textColor)) } ?: 0f

            val valTitle = primaryValAx?.title?.let { text(it, chart.textSizePt + 1f, chart.textColor, true, if (horizontal) outer.width else outer.height, 2) }
            val catTitle = catAx?.title?.let { text(it, chart.textSizePt + 1f, chart.textColor, true, if (horizontal) outer.height else outer.width, 2) }

            val ownXTitle = xAx?.title?.takeIf { ownX }?.let { text(it, chart.textSizePt + 1f, chart.textColor, true, outer.width, 2) }

            // Guess the plot box, work out the scales and the room their labels take, then once more.
            var plot = outer
            var scale = scaleFor(false, outer)
            var secScale = if (hasSecondary) scaleFor(true, outer) else null
            var xScale = if (xyPlots.isNotEmpty()) scatterXScale(outer) else null
            var crossScale = if (crossPlots.isNotEmpty()) crossScale(outer) else null
            val crossTitle = crossAx?.title?.let { text(it, chart.textSizePt + 1f, chart.textColor, true, outer.height, 2) }
            repeat(2) {
                var left = outer.left
                var right = outer.right
                var top = outer.top + sampleH / 2
                var bottom = outer.bottom
                val ownXHeight = (if (ownXShown) sampleH + 3f else 0f) + (ownXTitle?.let { height(it) + 3f } ?: 0f)
                if (ownXBelow) bottom -= ownXHeight else top += ownXHeight
                if (horizontal) {
                    // Values along the bottom, categories at the left.
                    if (valAxShown) bottom -= sampleH + 3f
                    valTitle?.let { bottom -= height(it) + 3f }
                    if (secShown) top += sampleH + 3f
                    if (catAxShown) {
                        val widest = categories.maxOf { width(text(it, chart.textSizePt, chart.textColor)) }
                        left += min(widest, outer.width * 0.35f) + 4f
                    }
                    catTitle?.let { left += height(it) + 3f }
                    val beside = (if (crossShown) valueLabelW(crossScale!!, crossFormat()) + 4f else 0f) + (crossTitle?.let { height(it) + 3f } ?: 0f)
                    if (crossLeft) left += beside
                    right -= max(valueLabelW(scale, valFmt) / 2, if (crossLeft) 0f else beside)
                } else {
                    if (valAxShown) left += valueLabelW(scale, valFmt) + 4f
                    valTitle?.let { left += height(it) + 3f }
                    if (secShown) right -= valueLabelW(secScale!!, secFmt) + 4f
                    if (scatterOnly) right -= valueLabelW(xScale!!, xFormat()) / 2
                    if (catAxShown) bottom -= sampleH * (if (scatterOnly) 1 else categoryLines(right - left)) + 3f
                    catTitle?.let { bottom -= height(it) + 3f }
                }
                plot = Rect(left, top, right, bottom)
                scale = scaleFor(false, plot)
                if (hasSecondary) secScale = scaleFor(true, plot)
                if (xyPlots.isNotEmpty()) xScale = scatterXScale(plot)
                if (crossPlots.isNotEmpty()) crossScale = crossScale(plot)
            }
            if (plot.width < 5f || plot.height < 5f) return@with
            val lineW = max(0.75f, px)

            chart.plotBackground?.let { drawRect(Color(it), plot.topLeft, plot.size) }
            val grid = Color(GRID)
            if (primaryValAx?.majorGridlines != false) {
                for (t in scale.ticks) {
                    val p = valuePos(scale, t, plot, primaryValAx)
                    if (horizontal) drawLine(grid, Offset(p, plot.top), Offset(p, plot.bottom), lineW)
                    else drawLine(grid, Offset(plot.left, p), Offset(plot.right, p), lineW)
                }
            }
            if ((scatterOnly || ownX) && xAx?.majorGridlines == true) {
                for (t in xScale!!.ticks) {
                    val x = xPos(xScale!!, t, plot)
                    drawLine(grid, Offset(x, plot.top), Offset(x, plot.bottom), lineW)
                }
            }

            if (crossAx?.majorGridlines == true) {
                for (t in crossScale!!.ticks) crossPos(crossScale, t, plot).let { drawLine(grid, Offset(plot.left, it), Offset(plot.right, it), lineW) }
            }
            /** Where the points of a scatter or bubble plot go. */
            fun places(p: ChartPlot): Places {
                val s = if (isSecondary(p)) secScale!! else scale
                val ax = if (isSecondary(p)) secValAx else primaryValAx
                val xs = xScale.takeIf { p in xyPlots }
                val ys = crossScale.takeIf { p in crossPlots }
                val counted = if (onEdges) 1.0 - lead..nCat.toDouble() + tail else 0.5 - lead..nCat + tail + 0.5
                val byBars = crosses(p) && xs == null
                return Places(
                    x = { if (byBars) valuePos(s, it, plot, ax) else xPos(xs, it, plot) },
                    y = { if (crosses(p)) crossPos(ys, it, plot) else valuePos(s, it, plot, ax) },
                    roomX = if (byBars) s.min..s.max else if (xs != null) xs.min..xs.max else counted,
                    roomY = if (!crosses(p)) s.min..s.max else if (ys != null) ys.min..ys.max else counted,
                )
            }

            clipRect(plot.left - 1f, plot.top - 1f, plot.right + 1f, plot.bottom + 1f) {
                // Areas at the back, then bars, then lines and points on top.
                for (type in listOf(ChartType.AREA, ChartType.BAR, ChartType.WATERFALL, ChartType.BOX_WHISKER, ChartType.LINE, ChartType.SCATTER, ChartType.BUBBLE)) {
                    for (p in plots.filter { it.type == type }) {
                        val s = if (isSecondary(p)) secScale!! else scale
                        val ax = if (isSecondary(p)) secValAx else primaryValAx
                        when (type) {
                            ChartType.AREA -> drawArea(p, s, ax, plot)
                            ChartType.BAR, ChartType.WATERFALL -> drawBars(p, s, ax, plot)
                            ChartType.LINE -> drawLines(p, s, ax, plot)
                            ChartType.BOX_WHISKER -> drawBoxes(p, s, ax, plot)
                            ChartType.BUBBLE -> drawBubbles(p, places(p), plot)
                            else -> drawScatter(p, places(p))
                        }
                    }
                }
                for (p in plots) drawTrendlines(p, if (isSecondary(p)) secScale!! else scale, if (isSecondary(p)) secValAx else primaryValAx, if (p.type.isXY) places(p) else null, plot)
            }

            // The category axis line, where the values cross zero.
            if (!scatterOnly && catAxShown) {
                val zero = valuePos(scale, 0.0.coerceIn(scale.min, scale.max), plot, primaryValAx)
                val axisColor = Color(AXIS)
                if (horizontal) drawLine(axisColor, Offset(zero, plot.top), Offset(zero, plot.bottom), lineW)
                else drawLine(axisColor, Offset(plot.left, zero), Offset(plot.right, zero), lineW)
            }

            if (valAxShown) {
                for (t in scale.ticks) {
                    val l = text(format(t, valFmt), chart.textSizePt, chart.textColor)
                    val p = valuePos(scale, t, plot, primaryValAx)
                    if (horizontal) drawLayout(l, p - width(l) / 2, plot.bottom + 3f)
                    else drawLayout(l, plot.left - 4f - width(l), p - height(l) / 2)
                }
            }
            if (secShown) {
                val ss = secScale!!
                for (t in ss.ticks) {
                    val l = text(format(t, secFmt), chart.textSizePt, chart.textColor)
                    val p = valuePos(ss, t, plot, secValAx)
                    if (horizontal) drawLayout(l, p - width(l) / 2, plot.top - 3f - height(l))
                    else drawLayout(l, plot.right + 4f, p - height(l) / 2)
                }
            }
            if (catAxShown) {
                if (scatterOnly) {
                    val xs = xScale!!
                    for (t in xs.ticks) {
                        val l = text(format(t, xFormat()), chart.textSizePt, chart.textColor)
                        val x = xPos(xs, t, plot)
                        drawLayout(l, x - width(l) / 2, plot.bottom + 3f)
                    }
                } else {
                    drawCategoryLabels(plot)
                }
            }
            if (ownXShown) {
                for (t in xScale!!.ticks) {
                    val l = text(format(t, xFormat()), chart.textSizePt, chart.textColor)
                    drawLayout(l, xPos(xScale, t, plot) - width(l) / 2, if (ownXBelow) plot.bottom + 3f else plot.top - 3f - height(l))
                }
            }
            if (crossShown) {
                for (t in crossScale!!.ticks) {
                    val l = text(format(t, crossFormat()), chart.textSizePt, chart.textColor)
                    drawLayout(l, if (crossLeft) plot.left - 4f - width(l) else plot.right + 4f, crossPos(crossScale, t, plot) - height(l) / 2)
                }
            }
            crossTitle?.let { drawVertical(it, if (crossLeft) outer.left + height(it) / 2 else outer.right - height(it) / 2, plot.center.y) }
            ownXTitle?.let {
                val labels = if (ownXShown) sampleH + 3f else 0f
                drawLayout(it, plot.center.x - width(it) / 2, if (ownXBelow) plot.bottom + 3f + labels else plot.top - 3f - labels - height(it))
            }
            valTitle?.let {
                if (horizontal) drawLayout(it, plot.center.x - width(it) / 2, outer.bottom - height(it))
                else drawVertical(it, outer.left + height(it) / 2, plot.center.y)
            }
            catTitle?.let {
                if (horizontal) drawVertical(it, outer.left + height(it) / 2, plot.center.y)
                else drawLayout(it, plot.center.x - width(it) / 2, outer.bottom - height(it))
            }
        }

        /** Lines the category labels under columns take: 1, or 2 when they must wrap. */
        fun categoryLines(plotW: Float): Int {
            val band = plotW / slots
            val widest = categories.maxOfOrNull { width(text(it, chart.textSizePt, chart.textColor)) } ?: 0f
            return if (widest > band * 0.95f && band >= 24f) 2 else 1
        }

        fun DrawScope.drawCategoryLabels(plot: Rect) {
            val len = if (horizontal) plot.height else plot.width
            val band = len / slots
            val lines = if (horizontal) 1 else categoryLines(plot.width)
            val widest = categories.maxOfOrNull { width(text(it, chart.textSizePt, chart.textColor)) } ?: 0f
            val lineH = height(text("0", chart.textSizePt, chart.textColor))
            // Skip labels when they cannot all fit, like Excel's automatic interval.
            val need = when {
                horizontal -> lineH
                lines > 1 -> band
                else -> widest + 4f
            }
            val step = max(1, ceil(need / band).toInt())
            for (i in 0 until nCat step step) {
                val label = categories.getOrNull(i) ?: continue
                val c = categoryCenter(i, plot, false)
                if (horizontal) {
                    val l = text(label, chart.textSizePt, chart.textColor, false, plot.left - outer.left - 4f, 1)
                    drawLayout(l, plot.left - 4f - width(l), c - height(l) / 2)
                } else {
                    val l = text(label, chart.textSizePt, chart.textColor, false, if (lines > 1) band * 0.95f else null, lines)
                    drawLayout(l, c - width(l) / 2, plot.bottom + 3f)
                }
            }
        }

        /** Position along the value direction: y for columns, x for horizontal bars. */
        fun valuePos(s: AxisScale, v: Double, plot: Rect, ax: ChartAxis?): Float {
            var f = s.fraction(v).toFloat()
            if (ax?.reversed == true) f = 1f - f
            return if (horizontal) plot.left + f * plot.width else plot.bottom - f * plot.height
        }

        /** Position of an X value of a scatter or bubble chart; without a scale it counts categories from 1. */
        fun xPos(xs: AxisScale?, v: Double, plot: Rect): Float {
            if (xs == null) return categoryPos((v - 1).toFloat(), plot, onEdges)
            val f = xs.fraction(v).toFloat()
            return plot.left + (if (xAx?.reversed == true) 1f - f else f) * plot.width
        }

        /** Position of a Y value of a point across horizontal bars; without a scale it counts categories from 1. */
        fun crossPos(ys: AxisScale?, v: Double, plot: Rect): Float {
            if (ys == null) return categoryPos((v - 1).toFloat(), plot, onEdges)
            val f = ys.fraction(v).toFloat()
            return plot.bottom - (if (crossAx?.reversed == true) 1f - f else f) * plot.height
        }

        /** Where the X and Y values of points are, and which of them there is room for. */
        inner class Places(
            val x: (Double) -> Float,
            val y: (Double) -> Float,
            val roomX: ClosedFloatingPointRange<Double>,
            val roomY: ClosedFloatingPointRange<Double>,
        ) {
            fun point(ser: ChartSeries, i: Int): Offset? {
                val v = ser.values.getOrNull(i) ?: return null
                return Offset(x(xOf(ser, i) ?: return null), y(v))
            }
        }

        /** Points that count categories are where those of lines are. */
        private val onEdges get() = primaryValAx?.betweenCategories == false && plots.none { it.type == ChartType.BAR }

        /** Center of category [i], or with [edges] its position when points sit on the plot's edges. */
        fun categoryCenter(i: Int, plot: Rect, edges: Boolean): Float = categoryPos(i.toFloat(), plot, edges)

        fun categoryPos(i: Float, plot: Rect, edges: Boolean): Float {
            val len = if (horizontal) plot.height else plot.width
            val f = if (edges && slots > 1) (i + lead) / (slots - 1) else (i + lead + 0.5f) / slots
            val ff = if (catAx?.reversed == true) 1f - f else f
            // Horizontal bar charts list the first category at the bottom.
            return if (horizontal) plot.bottom - ff * len else plot.left + ff * len
        }

        fun point(along: Float, value: Float): Offset = if (horizontal) Offset(value, along) else Offset(along, value)

        fun DrawScope.drawBars(p: ChartPlot, s: AxisScale, ax: ChartAxis?, plot: Rect) {
            val st = stacks.getValue(p)
            val len = if (horizontal) plot.height else plot.width
            val band = len / slots
            val k = if (stacked(p)) 1 else p.series.size.coerceAtLeast(1)
            val ov = if (stacked(p)) 1f else (p.overlapPct / 100f).coerceIn(-1f, 1f)
            val gap = (p.gapWidthPct / 100f).coerceIn(0f, 5f)
            val barW = band / (k - (k - 1) * ov + gap)
            val groupW = barW * (k - (k - 1) * ov)
            // Columns go left to right in series order; horizontal bars bottom to top.
            val flip = horizontal != (catAx?.reversed == true)
            /** From the middle of the category to the near edge of the bar of series [si]. */
            fun start(si: Int): Float {
                val slot = if (stacked(p)) 0 else si
                return if (flip) groupW / 2 - slot * barW * (1 - ov) - barW else -groupW / 2 + slot * barW * (1 - ov)
            }
            for (i in 0 until nCat) {
                val center = categoryCenter(i, plot, false)
                p.series.forEachIndexed { si, ser ->
                    val (fromL, toL) = st[si]
                    val from = fromL.getOrNull(i) ?: return@forEachIndexed
                    val to = toL.getOrNull(i) ?: return@forEachIndexed
                    val a0 = start(si)
                    val v0 = valuePos(s, from.coerceIn(s.min, s.max), plot, ax)
                    val v1 = valuePos(s, to.coerceIn(s.min, s.max), plot, ax)
                    val r = if (horizontal) {
                        Rect(min(v0, v1), center + a0, max(v0, v1), center + a0 + barW)
                    } else {
                        Rect(center + a0, min(v0, v1), center + a0 + barW, max(v0, v1))
                    }
                    if (p.connectorLines) {
                        // Level with the end of the last column, unless this one is a total of another value.
                        val before = (0 until i).lastOrNull { toL[it] != null }
                        if (before != null) {
                            val a = categoryCenter(before, plot, false) + groupW / 2
                            val y0 = valuePos(s, toL[before]!!.coerceIn(s.min, s.max), plot, ax)
                            drawLine(Color(CONNECTOR), Offset(a, y0), Offset(r.left, if (i in p.totals) v1 else v0), 0.75f)
                        }
                    }
                    drawRect(Color(ser.pointColors?.getOrNull(i) ?: ser.color), r.topLeft, r.size)
                    ser.outline?.let { drawRect(Color(it), r.topLeft, r.size, style = Stroke(0.75f)) }
                    label(chart, p, ser, i)?.let { l ->
                        val end = if (to >= from) r.top + 2f else r.bottom - 2f - height(l)
                        val base = if (to >= from) r.bottom - 2f - height(l) else r.top + 2f
                        val fixed = when (ser.labels?.position.takeIf { !horizontal }) {
                            LabelPosition.CENTER -> r.center.y - height(l) / 2
                            LabelPosition.INSIDE_END -> end
                            LabelPosition.INSIDE_BASE -> base
                            else -> null
                        }
                        if (fixed != null) {
                            drawLayout(l, r.center.x - width(l) / 2, fixed)
                            return@let
                        }
                        val inside = stacked(p)
                        if (horizontal) {
                            val x = when {
                                inside -> r.center.x - width(l) / 2
                                to >= from -> r.right + 3f
                                else -> r.left - 3f - width(l)
                            }
                            drawLayout(l, x, r.center.y - height(l) / 2)
                        } else {
                            val y = when {
                                inside -> r.center.y - height(l) / 2
                                to >= from -> r.top - 2f - height(l)
                                else -> r.bottom + 2f
                            }
                            drawLayout(l, r.center.x - width(l) / 2, y)
                        }
                    }
                }
            }
            // Over all of the bars, or the next one would hide them.
            for (si in p.series.indices) drawErrorBars(p, si, s, ax, plot) { categoryCenter(it, plot, false) + start(si) + barW / 2 }
        }

        fun DrawScope.drawBoxes(p: ChartPlot, s: AxisScale, ax: ChartAxis?, plot: Rect) {
            val slot = plot.width / slots / (p.series.size + (p.gapWidthPct / 100f).coerceIn(0f, 5f))
            val boxW = if (p.series.size > 1) slot * 0.9f else slot
            val flip = if (catAx?.reversed == true) -1 else 1
            p.series.forEachIndexed { si, ser ->
                fun center(i: Int) = categoryCenter(i, plot, false) + (si - (p.series.size - 1) / 2f) * slot * flip
                fun y(v: Double) = valuePos(s, v.coerceIn(s.min, s.max), plot, ax)
                val fill = Color(ser.color)
                val line = Color(ser.outline ?: Color.Transparent.toArgb())
                ser.boxes.forEachIndexed { i, b ->
                    b ?: return@forEachIndexed
                    val x = center(i)
                    for ((end, from) in listOf(b.low to b.q1, b.high to b.q3)) {
                        if (end == from) continue
                        drawLine(line, Offset(x, y(from)), Offset(x, y(end)), BOX_LINE)
                        drawLine(line, Offset(x - boxW / 4, y(end)), Offset(x + boxW / 4, y(end)), BOX_LINE)
                    }
                    val top = min(y(b.q1), y(b.q3))
                    val size = Size(boxW, abs(y(b.q1) - y(b.q3)))
                    drawRect(fill, Offset(x - boxW / 2, top), size)
                    drawRect(line, Offset(x - boxW / 2, top), size, style = Stroke(BOX_LINE))
                    drawLine(line, Offset(x - boxW / 2, y(b.median)), Offset(x + boxW / 2, y(b.median)), BOX_LINE)
                    val dot = min(2f, boxW / 4)
                    if (b.showInner) for (v in b.inner) drawCircle(line, dot, Offset(x, y(v)), style = Stroke(BOX_LINE))
                    if (b.showOutliers) for (v in b.outliers) drawCircle(fill, dot, Offset(x, y(v)))
                    if (b.showMean) {
                        val m = y(b.mean)
                        drawLine(line, Offset(x - dot, m - dot), Offset(x + dot, m + dot), BOX_LINE)
                        drawLine(line, Offset(x - dot, m + dot), Offset(x + dot, m - dot), BOX_LINE)
                    }
                }
                if (p.meanLine) {
                    val means = ser.boxes.mapIndexedNotNull { i, b -> b?.let { Offset(center(i), y(it.mean)) } }
                    means.zipWithNext { a, b -> drawLine(line, a, b, BOX_LINE) }
                }
                ser.labels?.takeIf { it.showValue }?.let { lb ->
                    ser.boxes.forEachIndexed { i, b ->
                        b ?: return@forEachIndexed
                        // The median first, then what still has room beside it.
                        val values = listOf(b.median, b.q1, b.q3, b.low, b.high) +
                            (if (b.showOutliers) b.outliers else emptyList()) + (if (b.showMean) listOf(b.mean) else emptyList())
                        val taken = ArrayList<Float>()
                        for (v in values.distinct()) {
                            val l = text(format(v, lb.formatCode ?: ser.formatCode), chart.textSizePt, lb.color ?: LABEL_DARK)
                            if (taken.any { abs(it - y(v)) < height(l) * 0.8f }) continue
                            taken.add(y(v))
                            drawLayout(l, center(i) + boxW / 2 + 2f, y(v) - height(l) / 2)
                        }
                    }
                }
            }
        }

        fun DrawScope.drawLines(p: ChartPlot, s: AxisScale, ax: ChartAxis?, plot: Rect) {
            val edges = primaryValAx?.betweenCategories == false
            val st = stacks.getValue(p)
            p.series.forEachIndexed { si, ser ->
                val pts = st[si].second.mapIndexed { i, v ->
                    v?.let { point(categoryCenter(i, plot, edges), valuePos(s, it, plot, ax)) }
                }
                drawSeriesLine(ser, pts)
                drawErrorBars(p, si, s, ax, plot) { categoryCenter(it, plot, edges) }
                drawMarkersAndLabels(chart, p, ser, pts)
            }
        }

        /** The error bars of series [si]; [along] is where point i is on the other axis. */
        /** Error bars of points. */
        fun DrawScope.drawErrorBars(p: ChartPlot, si: Int, places: Places) {
            val ser = p.series[si]
            for (e in ser.errorBars) {
                if (e.vertical) drawErrorBars(p, si, e, places.y, places.roomY) { i, v, across -> xOf(ser, i)?.let { Offset(places.x(it) + across, v) } }
                else drawErrorBars(p, si, e, places.x, places.roomX) { i, v, across -> ser.values[i]?.let { Offset(v, places.y(it) + across) } }
            }
        }

        /** Those of other series, whose values are [along] their categories. */
        fun DrawScope.drawErrorBars(p: ChartPlot, si: Int, s: AxisScale, ax: ChartAxis?, plot: Rect, along: (Int) -> Float) {
            for (e in p.series[si].errorBars) if (e.vertical) drawErrorBars(p, si, e, { valuePos(s, it, plot, ax) }, s.min..s.max) { i, v, across -> point(along(i) + across, v) }
        }

        /** The error bars [e]: [pos] is where a value is in their direction, and [place] the point there of the bar of a value, or beside it. */
        private fun DrawScope.drawErrorBars(
            p: ChartPlot, si: Int, e: ChartErrorBars, pos: (Double) -> Float, room: ClosedFloatingPointRange<Double>, place: (Int, Float, Float) -> Offset?,
        ) {
            for (i in p.series[si].values.indices) {
                val (at, high, low) = reach(p, si, e, i) ?: continue
                if (place(i, 0f, 0f) == null) continue
                fun at(v: Float, across: Float) = place(i, v, across)!!
                val color = Color(e.color)
                val dash = dashes(e.dashes, e.lineWidthPt)
                for (end in listOf(high, low)) {
                    if (end == at) continue
                    drawLine(color, at(pos(at), 0f), at(pos(end), 0f), e.lineWidthPt, pathEffect = dash)
                    // One cut off by the edge of the chart has no end to show.
                    if (e.endCaps && end in room) drawLine(color, at(pos(end), -ERROR_CAP), at(pos(end), ERROR_CAP), e.lineWidthPt)
                }
            }
        }

        fun DrawScope.drawArea(p: ChartPlot, s: AxisScale, ax: ChartAxis?, plot: Rect) {
            // Area charts run edge to edge unless the axis says to sit between categories.
            val edges = primaryValAx?.betweenCategories != true
            val st = stacks.getValue(p)
            val zero = valuePos(s, 0.0.coerceIn(s.min, s.max), plot, ax)
            p.series.forEachIndexed { si, ser ->
                val (from, to) = st[si]
                val n = to.size
                if (n == 0) return@forEachIndexed
                val path = scratchPath.apply { reset() }
                for (i in 0 until n) {
                    val o = point(categoryCenter(i, plot, edges), valuePos(s, to[i] ?: from[i] ?: 0.0, plot, ax))
                    if (i == 0) path.moveTo(o.x, o.y) else path.lineTo(o.x, o.y)
                }
                for (i in n - 1 downTo 0) {
                    val base = if (stacked(p)) valuePos(s, from[i] ?: 0.0, plot, ax) else zero
                    val o = point(categoryCenter(i, plot, edges), base)
                    path.lineTo(o.x, o.y)
                }
                path.close()
                drawPath(path, Color(ser.color))
            }
            for (si in p.series.indices) drawErrorBars(p, si, s, ax, plot) { categoryCenter(it, plot, edges) }
        }

        fun DrawScope.drawScatter(p: ChartPlot, places: Places) {
            p.series.forEachIndexed { si, ser ->
                val pts = ser.values.indices.map { places.point(ser, it) }
                drawSeriesLine(ser, pts)
                drawErrorBars(p, si, places)
                drawMarkersAndLabels(chart, p, ser, pts)
            }
        }

        fun DrawScope.drawTrendlines(p: ChartPlot, s: AxisScale, ax: ChartAxis?, places: Places?, plot: Rect) {
            val edges = if (p.type == ChartType.AREA) primaryValAx?.betweenCategories != true else p.type == ChartType.LINE && primaryValAx?.betweenCategories == false
            for (ser in p.series) for (t in ser.trendlines) {
                val average = t.type == TrendlineType.MOVING_AVERAGE
                val line = if (average) {
                    t.averages.mapIndexedNotNull { i, v -> if (v == null) null else xOf(ser.takeIf { p.type.isXY } ?: PLAIN, i)?.let { it to v } }
                } else {
                    curve(t, p in xyPlots && xAx?.logBase != null)
                }
                val pts = line.map { (x, v) ->
                    if (places != null) Offset(places.x(x), places.y(v)) else point(categoryPos((x - 1).toFloat(), plot, edges), valuePos(s, v, plot, ax))
                }
                if (pts.size < 2) continue
                val path = scratchPath.apply { reset() }
                pts.forEachIndexed { i, o -> if (i == 0) path.moveTo(o.x, o.y) else path.lineTo(o.x, o.y) }
                drawPath(path, Color(t.color), style = Stroke(t.lineWidthPt, join = StrokeJoin.Round, pathEffect = dashes(t.dashes, t.lineWidthPt)))
                t.label?.let {
                    // Over the end of the line, unless it was moved from there.
                    val l = text(it, chart.textSizePt, chart.textColor, maxWidth = plot.width, maxLines = 6)
                    val end = pts.last()
                    val x = end.x - width(l) + t.labelDx * outer.width
                    val y = end.y - height(l) - 4f + t.labelDy * outer.height
                    drawLayout(l, x.coerceIn(plot.left, max(plot.left, plot.right - width(l))), y.coerceIn(plot.top, max(plot.top, plot.bottom - height(l))))
                }
            }
        }

        fun DrawScope.drawBubbles(p: ChartPlot, places: Places, plot: Rect) {
            class Bubble(val series: ChartSeries, val i: Int, val at: Offset, val radius: Float)
            val largest = largestDiameter(p, plot) / 2
            // Large ones first, so that none hides a smaller one.
            val all = p.series.flatMap { ser ->
                ser.values.indices.mapNotNull { i ->
                    val part = bubble(p, ser, i) ?: return@mapNotNull null
                    places.point(ser, i)?.let { Bubble(ser, i, it, part * largest) }
                }
            }.sortedByDescending { it.radius }
            for (b in all) {
                val ser = b.series
                val inverted = ser.negativeColor?.takeIf { (ser.bubbleSizes?.getOrNull(b.i) ?: 0.0) < 0 }
                val fill = ser.pointColors?.getOrNull(b.i) ?: ser.color
                drawCircle(Color(inverted ?: fill), b.radius, b.at)
                // One turned white would not show without its line.
                val line = if (inverted == Chart.WHITE && (ser.outline ?: Chart.WHITE) == Chart.WHITE) fill else ser.outline
                line?.let { drawCircle(Color(it), b.radius, b.at, style = Stroke(0.75f)) }
            }
            for (si in p.series.indices) drawErrorBars(p, si, places)
            for (b in all) drawPointLabel(chart, p, b.series, b.i, b.at, b.radius + 2f)
        }
    }

    private fun dashes(lengths: List<Float>, width: Float): PathEffect? =
        if (lengths.isEmpty()) null else PathEffect.dashPathEffect(FloatArray(lengths.size) { lengths[it] * width })

    // ---------------------------------------------------------------- series lines, points and labels

    /** The series line, broken at empty cells; [closed] joins the last point with the first. */
    private fun DrawScope.drawSeriesLine(ser: ChartSeries, pts: List<Offset?>, closed: Boolean = false) {
        if (!ser.showLine) return
        val path = scratchPath.apply { reset() }
        var run = ArrayList<Offset>()
        fun flush() {
            if (run.size >= 2) addRun(path, run, ser.smooth)
            run = ArrayList()
        }
        // A closed line with a gap starts after it.
        val gap = if (closed) pts.indexOfLast { it == null } + 1 else 0
        for (i in pts.indices) {
            val o = pts[(i + gap) % pts.size]
            if (o == null) flush() else run.add(o)
        }
        if (closed && gap == 0 && pts.isNotEmpty()) run.add(run[0])
        flush()
        drawPath(path, Color(ser.color), style = Stroke(ser.lineWidthPt, cap = StrokeCap.Round, join = StrokeJoin.Round))
    }

    private fun DrawScope.drawMarkersAndLabels(chart: Chart, plot: ChartPlot, ser: ChartSeries, pts: List<Offset?>) {
        pts.forEachIndexed { i, o ->
            o ?: return@forEachIndexed
            if (ser.showMarkers) drawCircle(Color(ser.pointColors?.getOrNull(i) ?: ser.color), 2.5f, o)
            drawPointLabel(chart, plot, ser, i, o, 4f)
        }
    }

    /** The label of point [i], [gap] away from [o], the middle of the point. */
    private fun DrawScope.drawPointLabel(chart: Chart, plot: ChartPlot, ser: ChartSeries, i: Int, o: Offset, gap: Float) {
        val l = label(chart, plot, ser, i) ?: return
        val x = when (ser.labels?.position) {
            LabelPosition.LEFT -> o.x - gap - width(l)
            LabelPosition.CENTER, LabelPosition.ABOVE, LabelPosition.BELOW -> o.x - width(l) / 2
            else -> o.x + gap
        }
        val y = when (ser.labels?.position) {
            LabelPosition.ABOVE -> o.y - gap - height(l)
            LabelPosition.BELOW -> o.y + gap
            else -> o.y - height(l) / 2
        }
        drawLayout(l, x, y)
    }

    /** The text of the label of point [i]; null when it has none. */
    private fun label(chart: Chart, plot: ChartPlot, ser: ChartSeries, i: Int): TextLayoutResult? {
        val lb = ser.labels?.takeIf { i !in it.hidden } ?: return null
        val parts = listOfNotNull(
            ser.name.takeIf { lb.showSeries },
            plot.categories.getOrNull(i)?.takeIf { lb.showCategory },
            ser.values.getOrNull(i)?.takeIf { lb.showValue }?.let { format(it, lb.formatCode ?: ser.formatCode) },
            ser.bubbleSizes?.getOrNull(i)?.takeIf { lb.showBubbleSize }?.let { format(it, lb.formatCode) },
        )
        if (parts.isEmpty()) return null
        return text(parts.joinToString(", "), chart.textSizePt, lb.color ?: LABEL_DARK)
    }

    // ---------------------------------------------------------------- radar

    private fun DrawScope.drawRadar(chart: Chart, plots: List<ChartPlot>, area: Rect, px: Float) {
        val n = plots.maxOf { p -> max(p.categories.size, p.series.maxOf { it.values.size }) }
        if (n == 0) return
        val catAx = chart.axes.firstOrNull { it.id == plots[0].categoryAxisId }
        val valAx = chart.axes.firstOrNull { it.id == plots[0].valueAxisId }
        val names = plots.firstOrNull { it.categories.isNotEmpty() }?.categories ?: List(n) { "${it + 1}" }
        val labels = if (catAx?.deleted == true) emptyList() else names.map { text(it, chart.textSizePt, chart.textColor, false, area.width * 0.25f, 2) }

        // The first category is at 12 o'clock, the others follow clockwise.
        val turn = if (catAx?.reversed == true) -1 else 1
        fun direction(i: Int): Offset {
            val a = 2 * Math.PI * i / n * turn
            return Offset(sin(a).toFloat(), -cos(a).toFloat())
        }
        val center = area.center
        var r = min(area.width, area.height) / 2
        labels.forEachIndexed { i, l ->
            val d = direction(i)
            if (abs(d.x) > 0.01f) r = min(r, (area.width / 2 - width(l) - RADAR_GAP) / abs(d.x))
            if (abs(d.y) > 0.01f) r = min(r, (area.height / 2 - height(l) - RADAR_GAP) / abs(d.y))
        }
        r = max(r, min(area.width, area.height) * 0.2f)

        val values = plots.flatMap { p -> p.series.flatMap { it.values.filterNotNull() } }
        val scale = AxisScale.compute(
            values.minOrNull() ?: 0.0, values.maxOrNull() ?: 1.0, valAx?.min, valAx?.max, valAx?.majorUnit,
            max(2, (r / (16f * chart.textSizePt / 9f)).toInt()),
        )
        fun distance(v: Double): Float {
            val f = scale.fraction(v.coerceIn(scale.min, scale.max)).toFloat()
            return r * if (valAx?.reversed == true) 1f - f else f
        }
        fun at(i: Int, distance: Float) = center + direction(i) * distance

        val lineW = max(0.75f, px)
        if (valAx?.majorGridlines != false) {
            for (t in scale.ticks) {
                val path = scratchPath.apply { reset() }
                for (i in 0 until n) at(i, distance(t)).let { if (i == 0) path.moveTo(it.x, it.y) else path.lineTo(it.x, it.y) }
                path.close()
                drawPath(path, Color(GRID), style = Stroke(lineW))
            }
        }
        if (valAx?.deleted != true && valAx?.showLine != false) for (i in 0 until n) drawLine(Color(AXIS), center, at(i, r), lineW)

        // Filled shapes at the back.
        for (p in plots.sortedBy { !it.filled }) for (s in p.series) {
            val pts = List(n) { i -> s.values.getOrNull(i)?.let { at(i, distance(it)) } }
            if (p.filled) {
                val path = scratchPath.apply { reset() }
                pts.forEachIndexed { i, o ->
                    val to = o ?: at(i, distance(0.0))
                    if (i == 0) path.moveTo(to.x, to.y) else path.lineTo(to.x, to.y)
                }
                path.close()
                drawPath(path, Color(s.color))
            }
            drawSeriesLine(s, pts, closed = true)
            drawMarkersAndLabels(chart, p, s, pts)
        }

        if (valAx?.deleted != true) {
            val fmt = valAx?.numberFormat?.takeIf { !valAx.sourceLinked }
                ?: plots.firstNotNullOfOrNull { p -> p.series.firstNotNullOfOrNull { it.formatCode } } ?: valAx?.numberFormat
            for (t in scale.ticks) {
                val l = text(format(t, fmt), chart.textSizePt, chart.textColor)
                drawLayout(l, center.x - RADAR_GAP - width(l), center.y - distance(t) - height(l) / 2)
            }
        }
        // Leave out labels when there is no room for all.
        val step = ceil((labels.maxOfOrNull { height(it) } ?: 0f) / (2 * Math.PI.toFloat() * r / n)).toInt().coerceAtLeast(1)
        for (i in labels.indices step step) {
            val l = labels[i]
            val d = direction(i)
            val o = at(i, r)
            val x = when {
                d.x > 0.01f -> o.x + RADAR_GAP
                d.x < -0.01f -> o.x - RADAR_GAP - width(l)
                else -> o.x - width(l) / 2
            }
            drawLayout(l, x, o.y + d.y * (height(l) / 2 + RADAR_GAP) - height(l) / 2)
        }
    }

    // ---------------------------------------------------------------- surface

    /** A surface chart with its value axis; the legend shows the ranges of that axis too. */
    private inner class Surface(val chart: Chart, val plot: ChartPlot, area: Rect) {
        val view = plot.view ?: ChartView3D()

        /** Seen straight from above, where values have no height. */
        val flat = abs(view.rotX) > 89f
        val catAx = axis(plot.categoryAxisId)
        val valAx = axis(plot.valueAxisId)
        val serAx = axis(plot.seriesAxisId)
        val columns = max(plot.categories.size, plot.series.maxOf { it.values.size })
        val scale: AxisScale
        val format = valAx?.numberFormat?.takeIf { !valAx.sourceLinked }
            ?: plot.series.firstNotNullOfOrNull { it.formatCode } ?: valAx?.numberFormat

        init {
            var lo = Double.POSITIVE_INFINITY
            var hi = Double.NEGATIVE_INFINITY
            for (s in plot.series) for (i in 0 until columns) {
                val v = s.values.getOrNull(i) ?: 0.0
                lo = min(lo, v)
                hi = max(hi, v)
            }
            val room = area.height * 0.7f / (22f * chart.textSizePt / 9f)
            scale = AxisScale.compute(lo, hi, valAx?.min, valAx?.max, valAx?.majorUnit, max(2, room.toInt()), headroom = false)
        }

        val bands = SurfaceBands(scale)

        fun axis(id: Long?): ChartAxis? = chart.axes.firstOrNull { it.id == id }
        fun color(band: Int): Int? = plot.bandColors.let { if (it.isEmpty()) null else it[band % it.size] }
        fun level(v: Double): Double = scale.fraction(v).let { if (valAx?.reversed == true) 1 - it else it }
    }

    private fun DrawScope.drawSurface(s: Surface, area: Rect, px: Float) {
        val chart = s.chart
        val plot = s.plot
        fun title(ax: ChartAxis?, room: Float) = ax?.takeIf { !it.deleted }?.title?.let { text(it, chart.textSizePt + 1f, chart.textColor, true, room, 2) }
        val valTitle = if (s.flat) null else title(s.valAx, area.height)
        val catTitle = title(s.catAx, area.width)
        val serTitle = title(s.serAx, area.height)
        val inner = Rect(
            area.left + (valTitle?.let { height(it) + 3f } ?: 0f), area.top,
            area.right - (serTitle?.let { height(it) + 3f } ?: 0f), area.bottom - (catTitle?.let { height(it) + 3f } ?: 0f),
        )
        if (inner.width < 10f || inner.height < 10f) return

        fun labels(names: List<String>) = names.map { text(it, chart.textSizePt, chart.textColor, false, area.width * 0.25f, 1) }
        val catLabels = if (s.catAx?.deleted == true) emptyList() else labels(List(s.columns) { plot.categories.getOrNull(it) ?: "${it + 1}" })
        val serLabels = if (s.serAx?.deleted == true) emptyList() else labels(plot.series.map { it.name })
        val valLabels = if (s.flat || s.valAx?.deleted == true) emptyList() else labels(s.scale.ticks.map { format(it, s.format) })

        val depth = if (s.flat) 1.0 else s.view.depthPct / 100.0
        val reverseX = s.catAx?.reversed == true
        val reverseZ = s.serAx?.reversed == true
        val out = DoubleArray(2)
        lateinit var projection: SurfaceProjection
        var box = inner
        var scaleX = 1.0
        var scaleY = 1.0
        var dx = 0.0
        var dy = 0.0
        fun at(x: Double, y: Double, z: Double): Offset {
            projection.project(x, y, z, out)
            return Offset((out[0] * scaleX + dx).toFloat(), (out[1] * scaleY + dy).toFloat())
        }

        class Label(val layout: TextLayoutResult, val x: Float, val y: Float) {
            val right get() = x + width(layout)
            fun over(o: Label) = x < o.right && o.x < right && y < o.y + height(o.layout) * 0.8f && o.y < y + height(layout) * 0.8f
        }

        /** Labels along an edge of the box, on the side away from it; some are left out when they are too close. */
        fun along(layouts: List<TextLayoutResult>, others: List<Label>, position: (Int) -> Offset): List<Label> {
            if (layouts.isEmpty()) return emptyList()
            val first = position(0)
            val last = position(layouts.size - 1)
            val edge = last - first
            val length = edge.getDistance()
            // An edge seen end-on has no room for labels.
            if (length < 0.01f && layouts.size > 1) return others
            var away = if (length < 0.01f) Offset(0f, 1f) else Offset(-edge.y / length, edge.x / length)
            val middle = at(0.5, 0.5, 0.5)
            val out1 = (first + last) / 2f - middle
            if (away.x * out1.x + away.y * out1.y < 0) away = -away
            val n = max(1, layouts.size - 1)
            val stepX = abs(edge.x) / n
            val stepY = abs(edge.y) / n
            val step = min(
                if (stepX < 0.01f) Float.MAX_VALUE else (layouts.maxOf { width(it) } + 4f) / stepX,
                if (stepY < 0.01f) Float.MAX_VALUE else layouts.maxOf { height(it) } * 0.9f / stepY,
            ).let { ceil(min(it, layouts.size.toFloat())).toInt().coerceAtLeast(1) }
            val all = others.toMutableList()
            for (i in layouts.indices step step) {
                val l = layouts[i]
                val c = position(i) + away * 4f + Offset(away.x * width(l) / 2, away.y * height(l) / 2)
                var label = Label(l, c.x - width(l) / 2, c.y - height(l) / 2)
                // Two edges meet at a corner of the box, where their labels go side by side.
                all.firstOrNull { label.over(it) }?.let { label = Label(l, if (away.x < 0) it.x - width(l) - 4f else it.right + 4f, label.y) }
                if (all.none { label.over(it) }) all.add(label)
            }
            return all
        }

        fun part(i: Int, n: Int, reversed: Boolean): Double {
            val f = if (n > 1) i.toDouble() / (n - 1) else 0.5
            return if (reversed) 1 - f else f
        }

        var placed = emptyList<Label>()
        // Fit the box, see how far its labels stick out, and make room for them.
        repeat(4) {
            val high = s.view.heightPct?.let { it / 100.0 } ?: SurfaceProjection.heightFor(s.view, depth, box.width, box.height)
            projection = SurfaceProjection(s.view, high, depth)
            var x0 = Double.MAX_VALUE
            var x1 = -Double.MAX_VALUE
            var y0 = Double.MAX_VALUE
            var y1 = -Double.MAX_VALUE
            for (c in 0 until 8) {
                projection.project((c and 1).toDouble(), (c shr 1 and 1).toDouble(), (c shr 2).toDouble(), out)
                x0 = min(x0, out[0])
                x1 = max(x1, out[0])
                y0 = min(y0, out[1])
                y1 = max(y1, out[1])
            }
            scaleX = box.width / (x1 - x0)
            scaleY = box.height / (y1 - y0)
            // From above the chart fills its space like any flat one.
            if (!s.flat || s.view.rotY % 180f != 0f) {
                scaleX = min(scaleX, scaleY)
                scaleY = scaleX
            }
            dx = box.center.x - (x0 + x1) / 2 * scaleX
            dy = box.center.y - (y0 + y1) / 2 * scaleY

            val nearX = projection.nearX
            val nearZ = projection.nearZ
            // Values stand at the left end of the walls.
            val valuesFront = at(1 - nearX, 0.5, nearZ).x <= at(nearX, 0.5, 1 - nearZ).x
            // From below, the far edges of the floor are the lower ones.
            val below = s.view.rotX < 0
            val labelZ = if (below) 1 - nearZ else nearZ
            val labelX = if (below) 1 - nearX else nearX
            placed = along(catLabels, emptyList()) { at(part(it, catLabels.size, reverseX), 0.0, labelZ) }
            placed = along(serLabels, placed) { at(labelX, 0.0, part(it, serLabels.size, reverseZ)) }
            placed = along(valLabels, placed) { i ->
                val y = s.level(s.scale.ticks[i])
                if (valuesFront) at(1 - nearX, y, nearZ) else at(nearX, y, 1 - nearZ)
            }
            if (it < 3 && placed.isNotEmpty()) {
                fun over(v: Float) = max(0f, v)
                val next = Rect(
                    box.left + over(inner.left - placed.minOf { l -> l.x }),
                    box.top + over(inner.top - placed.minOf { l -> l.y }),
                    box.right - over(placed.maxOf { l -> l.x + width(l.layout) } - inner.right),
                    box.bottom - over(placed.maxOf { l -> l.y + height(l.layout) } - inner.bottom),
                )
                if (next.width > inner.width * 0.3f && next.height > inner.height * 0.3f) box = next
            }
        }

        // The walls behind the surface.
        val lineW = max(0.75f, px)
        val farX = 1 - projection.nearX
        val farZ = 1 - projection.nearZ
        val nearX = projection.nearX
        val nearZ = projection.nearZ
        fun line(a: Offset, b: Offset) = drawLine(Color(GRID), a, b, lineW)
        fun around(y: Double) {
            line(at(farX, y, nearZ), at(farX, y, farZ))
            line(at(farX, y, farZ), at(nearX, y, farZ))
        }
        if (!s.flat) {
            if (s.valAx?.majorGridlines != false) for (t in s.scale.ticks) around(s.level(t))
            around(0.0)
            around(1.0)
            for ((x, z) in listOf(farX to nearZ, farX to farZ, nearX to farZ)) line(at(x, 0.0, z), at(x, 1.0, z))
        }
        line(at(farX, 0.0, nearZ), at(nearX, 0.0, nearZ))
        line(at(nearX, 0.0, nearZ), at(nearX, 0.0, farZ))
        if (s.flat) around(0.0)

        // The picture has some room for lines at its edges.
        val left = box.left - 2f
        val top = box.top - 2f
        val place = SurfaceRenderer.Placement(
            projection, scaleX, scaleY, dx - left, dy - top, box.width + 4f, box.height + 4f, s.flat, reverseX, reverseZ, s::level,
        )
        surfaces.draw(drawContext.canvas.nativeCanvas, plot, s.bands, place, left, top, px)

        for (l in placed) drawLayout(l.layout, l.x, l.y)
        valTitle?.let { drawVertical(it, area.left + height(it) / 2, box.center.y) }
        serTitle?.let { drawVertical(it, area.right - height(it) / 2, box.center.y) }
        catTitle?.let { drawLayout(it, box.center.x - width(it) / 2, area.bottom - height(it)) }
    }

    /** Adds a polyline, or for smoothed series a Catmull-Rom curve through the points. */
    private fun addRun(path: Path, pts: List<Offset>, smooth: Boolean) {
        path.moveTo(pts[0].x, pts[0].y)
        if (!smooth || pts.size < 3) {
            for (i in 1 until pts.size) path.lineTo(pts[i].x, pts[i].y)
            return
        }
        for (i in 0 until pts.size - 1) {
            val p0 = pts[max(0, i - 1)]
            val p1 = pts[i]
            val p2 = pts[i + 1]
            val p3 = pts[min(pts.size - 1, i + 2)]
            path.cubicTo(
                p1.x + (p2.x - p0.x) / 6, p1.y + (p2.y - p0.y) / 6,
                p2.x - (p3.x - p1.x) / 6, p2.y - (p3.y - p1.y) / 6,
                p2.x, p2.y,
            )
        }
    }

    private companion object {
        const val PAD = 7f
        const val RADAR_GAP = 3f
        const val GRID = 0xFFD9D9D9.toInt()
        const val AXIS = 0xFFD9D9D9.toInt()
        const val CONNECTOR = 0xFFA6A6A6.toInt()
        const val LABEL_DARK = 0xFF404040.toInt()
        const val BOX_LINE = 0.75f
        const val NODE_LINE = 1.5f
        const val CURVE_STEPS = 80

        /** Half the width of the ends of error bars. */
        const val ERROR_CAP = 2.5f

        /** Forecasts longer than this many categories are cut off. */
        const val MAX_FORECAST = 1000.0

        /** Stands for series whose X values are only their numbers. */
        val PLAIN = ChartSeries("", emptyList(), color = 0)

        /** Names of branches are larger than those of values. */
        const val PARENT_SCALE = 1.25f

        /** The hole of a sunburst, in widths of its rings. */
        const val SUNBURST_HOLE = 0.6f
    }
}
