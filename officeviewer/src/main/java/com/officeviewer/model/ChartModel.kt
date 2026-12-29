package com.officeviewer.model

/**
 * A DrawingML chart (the chart parts of XLSX, DOCX and PPTX), built from the values the file
 * caches for it. Formulas are not recalculated: the chart shows what Office saved.
 */
class Chart(
    val title: ChartTitle?,
    val plots: List<ChartPlot>,
    val axes: List<ChartAxis>,
    val legend: LegendPosition?,
    /** Chart area fill; null for none. */
    val background: Int? = WHITE,
    /** Chart area border; null for none. */
    val border: Int? = BORDER,
    /** Size of axis and data labels. */
    val textSizePt: Float = 9f,
    val legendSizePt: Float = 9f,
    /** Color of axis labels, axis titles and the legend. */
    val textColor: Int = TEXT_GRAY,
    /** Fill behind the series of charts with axes; null for none. */
    val plotBackground: Int? = null,
    /** Entries taken out of the legend, counted from 0: series, or the points of a pie. */
    val legendLeftOut: Set<Int> = emptySet(),
) {
    /**
     * The axis that the X values of [plot], a scatter or bubble chart, are along. Null when they count the categories of
     * the other plots from 1: as in Excel, points share the axis of the columns unless one of their own is in the chart.
     */
    fun xAxisOf(plot: ChartPlot): ChartAxis? {
        val own = axes.firstOrNull { it.id == plot.categoryAxisId }
        if (plots.all { it.type.isXY }) return own
        return own?.takeIf { it.isValue && !it.absent } ?: axes.firstOrNull { it.id == horizontalBars?.valueAxisId }
    }

    /**
     * The axis that the Y values of [plot], a scatter or bubble chart, are along. Null when they count the categories of
     * horizontal bars from 1. Those have their categories up the side and their values along the bottom, where the X values
     * of the points are too, unless the points have axes of their own.
     */
    fun yAxisOf(plot: ChartPlot): ChartAxis? {
        val own = axes.firstOrNull { it.id == plot.valueAxisId }
        return if (horizontalBars == null) own else own?.takeIf { it.isValue && !it.absent && it.id != horizontalBars.valueAxisId }
    }

    private val horizontalBars = plots.firstOrNull { it.type == ChartType.BAR && it.horizontal }

    companion object {
        const val WHITE = 0xFFFFFFFF.toInt()
        const val BORDER = 0xFFD9D9D9.toInt()

        /** Excel's default color for chart text. */
        const val TEXT_GRAY = 0xFF595959.toInt()
    }
}

class ChartTitle(val text: String, val sizePt: Float = 14f, val bold: Boolean = false, val color: Int = Chart.TEXT_GRAY)

enum class ChartType { BAR, LINE, AREA, PIE, DOUGHNUT, SCATTER, RADAR, BUBBLE, SURFACE, WATERFALL, FUNNEL, TREEMAP, SUNBURST, BOX_WHISKER, UNSUPPORTED;

    /** Points are placed by an X and a Y value instead of by category. */
    val isXY: Boolean get() = this == SCATTER || this == BUBBLE
}

enum class ChartGrouping { CLUSTERED, STACKED, PERCENT_STACKED }

enum class LegendPosition { RIGHT, LEFT, TOP, BOTTOM }

/** One chart group of the plot area, such as the columns of a column-and-line combo chart. */
class ChartPlot(
    val type: ChartType,
    val series: List<ChartSeries>,
    val categories: List<String>,
    /** For [ChartType.BAR]: horizontal bars instead of columns. */
    val horizontal: Boolean = false,
    val grouping: ChartGrouping = ChartGrouping.CLUSTERED,
    val gapWidthPct: Float = 150f,
    val overlapPct: Float = 0f,
    val holeSizePct: Float = 50f,
    /** Degrees clockwise from 12 o'clock where the first pie slice starts. */
    val firstSliceAngle: Float = 0f,
    /** For [ChartType.RADAR]: the series are filled shapes instead of lines. */
    val filled: Boolean = false,
    /** For [ChartType.BUBBLE]: percent of the usual size, where the largest bubble is a quarter of the plot area. */
    val bubbleScalePct: Float = 100f,
    /** Bubble sizes are diameters; false when they are areas. */
    val sizeIsWidth: Boolean = false,
    /** Bubbles of negative size are drawn, as large as positive ones. */
    val showNegativeBubbles: Boolean = false,
    /** Axis ids: categories (X values for scatter and bubble charts) and values. */
    val categoryAxisId: Long? = null,
    val valueAxisId: Long? = null,
    /** For [ChartType.SURFACE]: only lines are drawn, without fill. */
    val wireframe: Boolean = false,
    /** For [ChartType.SURFACE]: color of each value range from the lowest on, starting over after the last; null for none. */
    val bandColors: List<Int?> = emptyList(),
    /** For [ChartType.SURFACE]: lines around the cells, for the value ranges that have them. */
    val bandLines: Map<Int, Int> = emptyMap(),
    /** For [ChartType.SURFACE]: axis id of the series, which lie behind each other. */
    val seriesAxisId: Long? = null,
    val view: ChartView3D? = null,
    /** For [ChartType.WATERFALL]: points that are totals, drawn from zero instead of from where the last one ended. */
    val totals: Set<Int> = emptySet(),
    /** For [ChartType.WATERFALL]: lines lead from each column to the next. */
    val connectorLines: Boolean = false,
    /** For [ChartType.WATERFALL]: colors of increases, decreases and totals in the legend. */
    val changeColors: List<Int> = emptyList(),
    val showInLegend: Boolean = true,
    /** For [ChartType.TREEMAP] and [ChartType.SUNBURST]: the outermost branches, in the order of the data. */
    val nodes: List<ChartNode> = emptyList(),
    /** For [ChartType.TREEMAP]: where the names of the outermost branches go. */
    val parentLabels: ParentLabels = ParentLabels.OVERLAPPING,
    /** For [ChartType.BOX_WHISKER]: lines connect the means of each series. */
    val meanLine: Boolean = false,
    /** For [ChartType.UNSUPPORTED]: the kind of chart, as the file names it, such as "treemap". */
    val sourceName: String? = null,
    /** For [ChartType.PIE]: the plot beside the pie that shows some of its slices, in pie-of-pie and bar-of-pie charts. */
    val second: SecondPlot? = null,
)

enum class ParentLabels { NONE, BANNER, OVERLAPPING }

/** A branch of a treemap or sunburst chart, or with no [children] one of its values. */
class ChartNode(
    val label: String,
    /** The sum of the children, if there are any. */
    val value: Double,
    val color: Int,
    /** The first row of the data it stands for. */
    val index: Int,
    val children: List<ChartNode> = emptyList(),
)

/** What a box-and-whisker chart shows of the values of a category. */
class ChartBox(
    /** Ends of the whiskers. */
    val low: Double,
    val q1: Double,
    val median: Double,
    val q3: Double,
    val high: Double,
    val mean: Double,
    val outliers: List<Double> = emptyList(),
    /** The values that are not outliers. */
    val inner: List<Double> = emptyList(),
    val showMean: Boolean = true,
    val showOutliers: Boolean = true,
    val showInner: Boolean = false,
)

/** The side a 3-D chart is seen from. Angles are in degrees. */
class ChartView3D(
    /** How far from above; 90 looks straight down. */
    val rotX: Float = 15f,
    /** Turn around the vertical axis; larger angles show more of the chart's right side. */
    val rotY: Float = 20f,
    /** Angle the chart is seen in; 0 for no perspective. */
    val fieldOfView: Float = 15f,
    /** Height in percent of the width; null to fit the space there is. */
    val heightPct: Float? = null,
    /** Depth in percent of the width. */
    val depthPct: Float = 100f,
)

class ChartSeries(
    val name: String,
    val values: List<Double?>,
    /** X values of a scatter or bubble series. */
    val xValues: List<Double?>? = null,
    /** Fill of bars, areas and slices; line color of lines. */
    val color: Int,
    /** Per-point colors (pie slices, varied colors, or points formatted one by one). */
    val pointColors: List<Int>? = null,
    val lineWidthPt: Float = 2.25f,
    val showLine: Boolean = true,
    val showMarkers: Boolean = false,
    val smooth: Boolean = false,
    val labels: DataLabels? = null,
    val formatCode: String? = null,
    val xFormatCode: String? = null,
    val bubbleSizes: List<Double?>? = null,
    /** Line around bubbles, bars and columns; null for none. */
    val outline: Int? = null,
    /** Fill of bubbles of negative size, when it differs from the others. */
    val negativeColor: Int? = null,
    /** For [ChartType.BOX_WHISKER]: the box of each category; null where there are no values. */
    val boxes: List<ChartBox?> = emptyList(),
    val trendlines: List<ChartTrendline> = emptyList(),
    val errorBars: List<ChartErrorBars> = emptyList(),
)

/** Lines that show how far off the values of a series may be. */
class ChartErrorBars(
    /** Along the values, else along X. */
    val vertical: Boolean,
    /** How far each point's line goes towards larger values, and towards smaller ones; null where it does not. */
    val plus: List<Double?>,
    val minus: List<Double?>,
    /** Where the lines start instead of at the points: the mean, for standard deviations. */
    val center: Double? = null,
    val endCaps: Boolean = true,
    val color: Int,
    val lineWidthPt: Float = 0.75f,
    /** Lengths of dashes and gaps in widths of the line; empty for a solid one. */
    val dashes: List<Float> = emptyList(),
)

/** The smaller plot of a pie-of-pie or bar-of-pie chart; in the pie one slice stands for all that it shows. */
class SecondPlot(
    /** A stacked column instead of a pie. */
    val bar: Boolean,
    /** Indexes of the points shown here. */
    val points: Set<Int>,
    /** Of the size of the pie. */
    val sizePct: Float = 75f,
    /** Of half the average width of both. */
    val gapWidthPct: Float = 100f,
    /** Color of the slice that stands for [points]. */
    val restColor: Int,
    /** Color of the lines from that slice to this plot; null for none. */
    val lineColor: Int? = null,
    val lineWidthPt: Float = 0.75f,
)

enum class TrendlineType { LINEAR, EXPONENTIAL, LOGARITHMIC, POLYNOMIAL, POWER, MOVING_AVERAGE }

/** A line that shows where the values of a series are heading. X counts categories from 1. */
class ChartTrendline(
    val type: TrendlineType,
    /** Null for the usual name, made of the type and the series. */
    val name: String?,
    val color: Int,
    val lineWidthPt: Float = 1f,
    /** Lengths of dashes and gaps in widths of the line; empty for a solid one. */
    val dashes: List<Float> = emptyList(),
    /** The X values where the line starts and ends, forecasts included. */
    val from: Double = 0.0,
    val to: Double = 0.0,
    /**
     * Of the powers of x from 0 on for lines and polynomials; c and b of c·e^(bx) and c·x^b; b and a of b + a·ln(x).
     * Empty for a moving average.
     */
    val coefficients: List<Double> = emptyList(),
    val rSquared: Double? = null,
    /** How many points each value of a moving average is of. */
    val period: Int = 0,
    /** For [TrendlineType.MOVING_AVERAGE]: its value at each point; null where there is none. */
    val averages: List<Double?> = emptyList(),
    /** The equation and R², as far as they are shown. */
    val label: String? = null,
    /** How far the label was moved from its usual place, in widths and heights of the chart. */
    val labelDx: Float = 0f,
    val labelDy: Float = 0f,
    private val curve: (Double) -> Double = { Double.NaN },
) {
    /** The height of the line at [x]; not for moving averages. */
    fun valueAt(x: Double): Double = curve(x)
}

enum class LabelPosition { CENTER, LEFT, RIGHT, ABOVE, BELOW, INSIDE_END, INSIDE_BASE }

class DataLabels(
    val showValue: Boolean,
    val showPercent: Boolean = false,
    val showCategory: Boolean = false,
    val formatCode: String? = null,
    val showSeries: Boolean = false,
    val showBubbleSize: Boolean = false,
    /** Null for the usual place of the chart type. */
    val position: LabelPosition? = null,
    /** Points without a label. */
    val hidden: Set<Int> = emptySet(),
    /** Null for the usual color. */
    val color: Int? = null,
)

enum class AxisPosition { LEFT, RIGHT, TOP, BOTTOM }

class ChartAxis(
    val id: Long,
    /** False for category, date and series axes. */
    val isValue: Boolean,
    val position: AxisPosition,
    val deleted: Boolean = false,
    val min: Double? = null,
    val max: Double? = null,
    val majorUnit: Double? = null,
    /** Values are as far apart as their logarithms to this base; null for an even axis. */
    val logBase: Double? = null,
    val majorGridlines: Boolean = false,
    val numberFormat: String? = null,
    /** True when the number format comes from the data rather than [numberFormat]. */
    val sourceLinked: Boolean = true,
    val title: String? = null,
    val reversed: Boolean = false,
    /** "midCat" puts points on category edges, "between" in their middle. */
    val betweenCategories: Boolean = true,
    val crossAxisId: Long? = null,
    /** The axis itself is drawn; for the values of a radar chart, lines from its center to each category. */
    val showLine: Boolean = true,
    /** The axis is not in the chart at all, while one that is only [deleted] may have no more than its labels missing. */
    val absent: Boolean = false,
)
