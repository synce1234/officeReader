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
) {
    companion object {
        const val WHITE = 0xFFFFFFFF.toInt()
        const val BORDER = 0xFFD9D9D9.toInt()

        /** Excel's default color for chart text. */
        const val TEXT_GRAY = 0xFF595959.toInt()
    }
}

class ChartTitle(val text: String, val sizePt: Float = 14f, val bold: Boolean = false, val color: Int = Chart.TEXT_GRAY)

enum class ChartType { BAR, LINE, AREA, PIE, DOUGHNUT, SCATTER, UNSUPPORTED }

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
    /** Axis ids: categories (X values for scatter) and values. */
    val categoryAxisId: Long? = null,
    val valueAxisId: Long? = null,
    /** For [ChartType.UNSUPPORTED]: the chart element's name, such as "radarChart". */
    val sourceName: String? = null,
)

class ChartSeries(
    val name: String,
    val values: List<Double?>,
    /** X values of a scatter series. */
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
)

class DataLabels(
    val showValue: Boolean,
    val showPercent: Boolean = false,
    val showCategory: Boolean = false,
    val formatCode: String? = null,
)

enum class AxisPosition { LEFT, RIGHT, TOP, BOTTOM }

class ChartAxis(
    val id: Long,
    /** False for category and date axes. */
    val isValue: Boolean,
    val position: AxisPosition,
    val deleted: Boolean = false,
    val min: Double? = null,
    val max: Double? = null,
    val majorUnit: Double? = null,
    val majorGridlines: Boolean = false,
    val numberFormat: String? = null,
    /** True when the number format comes from the data rather than [numberFormat]. */
    val sourceLinked: Boolean = true,
    val title: String? = null,
    val reversed: Boolean = false,
    /** "midCat" puts points on category edges, "between" in their middle. */
    val betweenCategories: Boolean = true,
    val crossAxisId: Long? = null,
)
