package com.officeviewer.ui.chart

import androidx.compose.ui.geometry.Offset
import androidx.compose.ui.geometry.Rect
import androidx.compose.ui.geometry.Size
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.graphics.Path
import androidx.compose.ui.graphics.PathFillType
import androidx.compose.ui.graphics.StrokeCap
import androidx.compose.ui.graphics.StrokeJoin
import androidx.compose.ui.graphics.drawscope.DrawScope
import androidx.compose.ui.graphics.drawscope.Stroke
import androidx.compose.ui.graphics.drawscope.clipRect
import androidx.compose.ui.graphics.drawscope.rotate
import androidx.compose.ui.graphics.drawscope.scale
import androidx.compose.ui.graphics.drawscope.translate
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
import com.officeviewer.model.AxisPosition
import com.officeviewer.model.Chart
import com.officeviewer.model.ChartAxis
import com.officeviewer.model.ChartGrouping
import com.officeviewer.model.ChartPlot
import com.officeviewer.model.ChartSeries
import com.officeviewer.model.ChartType
import com.officeviewer.model.LegendPosition
import com.officeviewer.ui.OfficeStrings
import kotlin.math.abs
import kotlin.math.ceil
import kotlin.math.cos
import kotlin.math.max
import kotlin.math.min
import kotlin.math.roundToInt
import kotlin.math.sin

/**
 * Draws a [Chart] the way Excel 2013 and later draw their default chart style. Coordinates are
 * in points; [measurer] measures text with 1pt = [unit] pixels (its density is [unit]).
 * Keep one instance per view: it caches text layouts.
 */
internal class ChartPainter(private val measurer: TextMeasurer, private val unit: Float, private val strings: OfficeStrings) {

    private data class TextKey(val text: String, val size: Float, val color: Int, val bold: Boolean, val maxW: Int, val lines: Int)

    private val defaultFont = OfficeFonts.resolve("Calibri")
    private val scratchPath = Path()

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
            chart.legend?.let { area = drawLegend(chart, it, area) }
            if (area.width < 10f || area.height < 10f) return@clipRect

            val drawable = chart.plots.filter { it.type != ChartType.UNSUPPORTED && it.series.isNotEmpty() }
            val pie = drawable.firstOrNull { it.type == ChartType.PIE || it.type == ChartType.DOUGHNUT }
            when {
                drawable.isEmpty() -> drawUnsupported(area, chart)
                pie != null -> drawPie(chart, pie, area)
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

    private class LegendEntry(val label: String, val color: Int, val line: Boolean, val marker: Boolean)

    private fun legendEntries(chart: Chart): List<LegendEntry> {
        val pie = chart.plots.firstOrNull { it.type == ChartType.PIE || it.type == ChartType.DOUGHNUT }
        if (pie != null) {
            val s = pie.series.firstOrNull() ?: return emptyList()
            val n = max(pie.categories.size, s.values.size)
            return (0 until n).map { i ->
                LegendEntry(pie.categories.getOrNull(i) ?: "${i + 1}", s.pointColors?.getOrNull(i) ?: s.color, false, false)
            }
        }
        return chart.plots.filter { it.type != ChartType.UNSUPPORTED }.flatMap { p ->
            p.series.map { s ->
                val lineLike = p.type == ChartType.LINE || p.type == ChartType.SCATTER
                LegendEntry(s.name, s.color, lineLike && s.showLine, lineLike && s.showMarkers)
            }
        }
    }

    private fun DrawScope.drawLegend(chart: Chart, pos: LegendPosition, area: Rect): Rect {
        val entries = legendEntries(chart)
        if (entries.isEmpty()) return area
        val vertical = pos == LegendPosition.LEFT || pos == LegendPosition.RIGHT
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
        if (e.line) drawLine(c, Offset(x, cy), Offset(x + sw, cy), 2f * k, cap = StrokeCap.Round)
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
                    val parts = listOfNotNull(
                        plot.categories.getOrNull(i)?.takeIf { lb.showCategory },
                        if (lb.showValue) format(s.values[i] ?: 0.0, lb.formatCode ?: s.formatCode) else null,
                        if (lb.showPercent) format(values[i] / total, "0%") else null,
                    )
                    val l = text(parts.joinToString(", "), chart.textSizePt, LABEL_DARK)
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

    private fun DrawScope.drawUnsupported(area: Rect, chart: Chart) {
        val name = chart.plots.firstOrNull()?.sourceName?.removeSuffix("Chart") ?: ""
        val l = text(strings.chartUnsupported(name), chart.textSizePt + 1f, chart.textColor, false, area.width, 3)
        drawLayout(l, area.center.x - width(l) / 2, area.center.y - height(l) / 2)
    }

    // ---------------------------------------------------------------- bar, line, area, scatter

    /** Axes, gridlines and series of the chart types drawn against axes. */
    private inner class Cartesian(
        val scope: DrawScope,
        val chart: Chart,
        val plots: List<ChartPlot>,
        val outer: Rect,
        val px: Float,
    ) {
        val horizontal = plots.any { it.type == ChartType.BAR && it.horizontal }
        val scatterOnly = plots.all { it.type == ChartType.SCATTER }
        val nCat = plots.filter { it.type != ChartType.SCATTER }
            .maxOfOrNull { p -> max(p.categories.size, p.series.maxOfOrNull { it.values.size } ?: 0) }?.coerceAtLeast(1) ?: 1
        val categories = plots.firstOrNull { it.categories.isNotEmpty() && it.type != ChartType.SCATTER }?.categories
            ?: List(nCat) { "${it + 1}" }

        fun axis(id: Long?): ChartAxis? = chart.axes.firstOrNull { it.id == id }

        val primary = plots.first()
        val primaryValAx = axis(primary.valueAxisId)
        val catAx = axis(primary.categoryAxisId)

        /** A plot on a second value axis (one placed at the right or top). */
        fun isSecondary(p: ChartPlot) = p.valueAxisId != null && p.valueAxisId != primary.valueAxisId &&
            axis(p.valueAxisId)?.position.let { it == AxisPosition.RIGHT || it == AxisPosition.TOP }

        fun percent(p: ChartPlot) = p.grouping == ChartGrouping.PERCENT_STACKED && p.type != ChartType.SCATTER
        fun stacked(p: ChartPlot) = p.grouping != ChartGrouping.CLUSTERED && p.type != ChartType.SCATTER

        /** For each series, the values it is drawn from and to, after stacking and percent scaling. */
        fun stackedValues(p: ChartPlot): List<Pair<List<Double?>, List<Double?>>> {
            val n = max(nCat, p.series.maxOfOrNull { it.values.size } ?: 0)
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

        val stacks = plots.associateWith { stackedValues(it) }

        fun extent(sec: Boolean): Pair<Double, Double> {
            var lo = Double.POSITIVE_INFINITY
            var hi = Double.NEGATIVE_INFINITY
            for (p in plots) {
                if (isSecondary(p) != sec) continue
                for ((from, to) in stacks.getValue(p)) {
                    val fromCounts = stacked(p) || p.type == ChartType.BAR || p.type == ChartType.AREA
                    for (v in to) if (v != null) { lo = min(lo, v); hi = max(hi, v) }
                    if (fromCounts) for (v in from) if (v != null) { lo = min(lo, v); hi = max(hi, v) }
                }
            }
            if (lo > hi) return 0.0 to 1.0
            return lo to hi
        }

        val hasSecondary = plots.any { isSecondary(it) }
        val secValAx = plots.firstOrNull { isSecondary(it) }?.let { axis(it.valueAxisId) }

        fun valueFormat(sec: Boolean): String {
            val ax = if (sec) secValAx else primaryValAx
            val ps = plots.filter { isSecondary(it) == sec }
            if (ps.any { percent(it) }) return ax?.numberFormat?.takeIf { !ax.sourceLinked } ?: "0%"
            if (ax?.numberFormat != null && !ax.sourceLinked) return ax.numberFormat
            return ps.firstNotNullOfOrNull { p -> p.series.firstNotNullOfOrNull { it.formatCode } }
                ?: ax?.numberFormat ?: "General"
        }

        fun scaleFor(sec: Boolean, lengthPt: Float): AxisScale {
            val ax = if (sec) secValAx else primaryValAx
            val (lo, hi) = extent(sec)
            val pct = plots.any { isSecondary(it) == sec && percent(it) }
            val labelSpace = (if (horizontal) 50f else 22f) * chart.textSizePt / 9f
            return AxisScale.compute(
                lo, hi,
                fixedMin = ax?.min ?: if (pct && lo >= 0) 0.0 else null,
                fixedMax = ax?.max ?: if (pct && hi <= 1.0) 1.0 else null,
                fixedUnit = ax?.majorUnit,
                maxTicks = max(2, (lengthPt / labelSpace).toInt()),
            )
        }

        /** X scale of scatter charts. */
        fun scatterXScale(lengthPt: Float): AxisScale {
            var lo = Double.POSITIVE_INFINITY
            var hi = Double.NEGATIVE_INFINITY
            for (p in plots) for (s in p.series) {
                val xs = s.xValues ?: List(s.values.size) { (it + 1).toDouble() }
                for (v in xs) if (v != null) { lo = min(lo, v); hi = max(hi, v) }
            }
            if (lo > hi) {
                lo = 0.0
                hi = 1.0
            }
            return AxisScale.compute(lo, hi, catAx?.min, catAx?.max, catAx?.majorUnit, max(2, (lengthPt / 50f).toInt()))
        }

        fun xFormat(): String = catAx?.numberFormat?.takeIf { !catAx.sourceLinked }
            ?: plots.firstNotNullOfOrNull { p -> p.series.firstNotNullOfOrNull { it.formatCode } } ?: "General"

        fun draw() = with(scope) {
            val sampleH = height(text("0", chart.textSizePt, chart.textColor))
            val valAxShown = primaryValAx?.deleted != true
            val catAxShown = catAx?.deleted != true
            val secShown = hasSecondary && secValAx?.deleted != true
            val valFmt = valueFormat(false)
            val secFmt = valueFormat(true)
            fun valueLabelW(s: AxisScale, fmt: String) =
                s.ticks.maxOfOrNull { width(text(format(it, fmt), chart.textSizePt, chart.textColor)) } ?: 0f

            val valTitle = primaryValAx?.title?.let { text(it, chart.textSizePt + 1f, chart.textColor, true, if (horizontal) outer.width else outer.height, 2) }
            val catTitle = catAx?.title?.let { text(it, chart.textSizePt + 1f, chart.textColor, true, if (horizontal) outer.height else outer.width, 2) }

            // Guess the plot box, work out the scales and the room their labels take, then once more.
            var plot = outer
            var scale = scaleFor(false, if (horizontal) outer.width else outer.height)
            var secScale = if (hasSecondary) scaleFor(true, if (horizontal) outer.width else outer.height) else null
            var xScale = if (scatterOnly) scatterXScale(outer.width) else null
            repeat(2) {
                var left = outer.left
                var right = outer.right
                var top = outer.top + sampleH / 2
                var bottom = outer.bottom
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
                    right -= valueLabelW(scale, valFmt) / 2
                } else {
                    if (valAxShown) left += valueLabelW(scale, valFmt) + 4f
                    valTitle?.let { left += height(it) + 3f }
                    if (secShown) right -= valueLabelW(secScale!!, secFmt) + 4f
                    if (scatterOnly) right -= valueLabelW(xScale!!, xFormat()) / 2
                    if (catAxShown) bottom -= sampleH * (if (scatterOnly) 1 else categoryLines(right - left)) + 3f
                    catTitle?.let { bottom -= height(it) + 3f }
                }
                plot = Rect(left, top, right, bottom)
                val len = if (horizontal) plot.width else plot.height
                scale = scaleFor(false, len)
                if (hasSecondary) secScale = scaleFor(true, len)
                if (scatterOnly) xScale = scatterXScale(plot.width)
            }
            if (plot.width < 5f || plot.height < 5f) return@with
            val lineW = max(0.75f, px)

            val grid = Color(GRID)
            if (primaryValAx?.majorGridlines != false) {
                for (t in scale.ticks) {
                    val p = valuePos(scale, t, plot, primaryValAx)
                    if (horizontal) drawLine(grid, Offset(p, plot.top), Offset(p, plot.bottom), lineW)
                    else drawLine(grid, Offset(plot.left, p), Offset(plot.right, p), lineW)
                }
            }
            if (scatterOnly && catAx?.majorGridlines == true) {
                for (t in xScale!!.ticks) {
                    val x = plot.left + (xScale!!.fraction(t) * plot.width).toFloat()
                    drawLine(grid, Offset(x, plot.top), Offset(x, plot.bottom), lineW)
                }
            }

            clipRect(plot.left - 1f, plot.top - 1f, plot.right + 1f, plot.bottom + 1f) {
                // Areas at the back, then bars, then lines and points on top.
                for (type in listOf(ChartType.AREA, ChartType.BAR, ChartType.LINE, ChartType.SCATTER)) {
                    for (p in plots.filter { it.type == type }) {
                        val s = if (isSecondary(p)) secScale!! else scale
                        val ax = if (isSecondary(p)) secValAx else primaryValAx
                        when (type) {
                            ChartType.AREA -> drawArea(p, s, ax, plot)
                            ChartType.BAR -> drawBars(p, s, ax, plot)
                            ChartType.LINE -> drawLines(p, s, ax, plot)
                            else -> drawScatter(p, s, ax, xScale ?: scatterXScale(plot.width), plot)
                        }
                    }
                }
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
                        val x = plot.left + (xs.fraction(t) * plot.width).toFloat()
                        drawLayout(l, x - width(l) / 2, plot.bottom + 3f)
                    }
                } else {
                    drawCategoryLabels(plot)
                }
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
            val band = plotW / nCat
            val widest = categories.maxOfOrNull { width(text(it, chart.textSizePt, chart.textColor)) } ?: 0f
            return if (widest > band * 0.95f && band >= 24f) 2 else 1
        }

        fun DrawScope.drawCategoryLabels(plot: Rect) {
            val len = if (horizontal) plot.height else plot.width
            val band = len / nCat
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

        /** Center of category [i], or with [edges] its position when points sit on the plot's edges. */
        fun categoryCenter(i: Int, plot: Rect, edges: Boolean): Float {
            val len = if (horizontal) plot.height else plot.width
            val f = if (edges && nCat > 1) i.toFloat() / (nCat - 1) else (i + 0.5f) / nCat
            val ff = if (catAx?.reversed == true) 1f - f else f
            // Horizontal bar charts list the first category at the bottom.
            return if (horizontal) plot.bottom - ff * len else plot.left + ff * len
        }

        fun point(along: Float, value: Float): Offset = if (horizontal) Offset(value, along) else Offset(along, value)

        fun DrawScope.drawBars(p: ChartPlot, s: AxisScale, ax: ChartAxis?, plot: Rect) {
            val st = stacks.getValue(p)
            val len = if (horizontal) plot.height else plot.width
            val band = len / nCat
            val k = if (stacked(p)) 1 else p.series.size.coerceAtLeast(1)
            val ov = if (stacked(p)) 1f else (p.overlapPct / 100f).coerceIn(-1f, 1f)
            val gap = (p.gapWidthPct / 100f).coerceIn(0f, 5f)
            val barW = band / (k - (k - 1) * ov + gap)
            val groupW = barW * (k - (k - 1) * ov)
            // Columns go left to right in series order; horizontal bars bottom to top.
            val flip = horizontal != (catAx?.reversed == true)
            for (i in 0 until nCat) {
                val center = categoryCenter(i, plot, false)
                p.series.forEachIndexed { si, ser ->
                    val (fromL, toL) = st[si]
                    val from = fromL.getOrNull(i) ?: return@forEachIndexed
                    val to = toL.getOrNull(i) ?: return@forEachIndexed
                    val slot = if (stacked(p)) 0 else si
                    val a0 = if (flip) groupW / 2 - slot * barW * (1 - ov) - barW else -groupW / 2 + slot * barW * (1 - ov)
                    val v0 = valuePos(s, from.coerceIn(s.min, s.max), plot, ax)
                    val v1 = valuePos(s, to.coerceIn(s.min, s.max), plot, ax)
                    val r = if (horizontal) {
                        Rect(min(v0, v1), center + a0, max(v0, v1), center + a0 + barW)
                    } else {
                        Rect(center + a0, min(v0, v1), center + a0 + barW, max(v0, v1))
                    }
                    drawRect(Color(ser.pointColors?.getOrNull(i) ?: ser.color), r.topLeft, r.size)
                    ser.labels?.takeIf { it.showValue }?.let { lb ->
                        val raw = ser.values.getOrNull(i) ?: return@let
                        val l = text(format(raw, lb.formatCode ?: ser.formatCode), chart.textSizePt, LABEL_DARK)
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
        }

        fun DrawScope.drawLines(p: ChartPlot, s: AxisScale, ax: ChartAxis?, plot: Rect) {
            val edges = primaryValAx?.betweenCategories == false
            val st = stacks.getValue(p)
            p.series.forEachIndexed { si, ser ->
                val pts = st[si].second.mapIndexed { i, v ->
                    v?.let { point(categoryCenter(i, plot, edges), valuePos(s, it, plot, ax)) }
                }
                drawSeriesLine(ser, pts)
                drawMarkersAndLabels(ser, pts)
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
        }

        fun DrawScope.drawScatter(p: ChartPlot, s: AxisScale, ax: ChartAxis?, xs: AxisScale, plot: Rect) {
            for (ser in p.series) {
                val xv = ser.xValues ?: List(ser.values.size) { (it + 1).toDouble() }
                val pts = ser.values.mapIndexed { i, y ->
                    val x = xv.getOrNull(i)
                    if (y == null || x == null) null
                    else Offset(plot.left + (xs.fraction(x) * plot.width).toFloat(), valuePos(s, y, plot, ax))
                }
                drawSeriesLine(ser, pts)
                drawMarkersAndLabels(ser, pts)
            }
        }

        /** The series line, broken at empty cells. */
        fun DrawScope.drawSeriesLine(ser: ChartSeries, pts: List<Offset?>) {
            if (!ser.showLine) return
            val path = scratchPath.apply { reset() }
            var run = ArrayList<Offset>()
            fun flush() {
                if (run.size >= 2) addRun(path, run, ser.smooth)
                run = ArrayList()
            }
            for (o in pts) if (o == null) flush() else run.add(o)
            flush()
            drawPath(path, Color(ser.color), style = Stroke(ser.lineWidthPt, cap = StrokeCap.Round, join = StrokeJoin.Round))
        }

        fun DrawScope.drawMarkersAndLabels(ser: ChartSeries, pts: List<Offset?>) {
            pts.forEachIndexed { i, o ->
                o ?: return@forEachIndexed
                if (ser.showMarkers) drawCircle(Color(ser.pointColors?.getOrNull(i) ?: ser.color), 2.5f, o)
                ser.labels?.takeIf { it.showValue }?.let { lb ->
                    val v = ser.values.getOrNull(i) ?: return@let
                    val l = text(format(v, lb.formatCode ?: ser.formatCode), chart.textSizePt, LABEL_DARK)
                    drawLayout(l, o.x + 4f, o.y - height(l) / 2)
                }
            }
        }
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
        const val GRID = 0xFFD9D9D9.toInt()
        const val AXIS = 0xFFD9D9D9.toInt()
        const val LABEL_DARK = 0xFF404040.toInt()
    }
}
