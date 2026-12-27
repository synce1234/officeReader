package com.officeviewer.internal.chart

import com.officeviewer.internal.ColorResolver
import com.officeviewer.internal.OpcPackage
import com.officeviewer.model.Chart
import com.officeviewer.model.ChartPlot
import com.officeviewer.model.ChartType

/** Reads chart parts of either kind. */
internal object ChartParts {

    /** The chart in [part]; one that cannot be read is null, to be left out rather than failing the document. */
    fun read(pkg: OpcPackage, part: String?, colors: ColorResolver, slides: Boolean = false, cells: ChartCells? = null): Chart? {
        val root = pkg.xml(part ?: return null) ?: return null
        return try {
            when {
                ChartExParser.isChartEx(root) -> {
                    val style = pkg.relByType(part, "/chartStyle")?.let { pkg.xml(it) }
                    val colorStyle = pkg.relByType(part, "/chartColorStyle")?.let { pkg.xml(it) }
                    // The sizes PowerPoint gives a new chart, for one saved without its style.
                    if (slides) ChartExParser(colors, style, colorStyle, cells, 11.97f, 18.62f).parse(root)
                    else ChartExParser(colors, style, colorStyle, cells).parse(root)
                }
                // Text a chart gives no size for follows the presentation's 18pt default, as PowerPoint draws it.
                slides -> ChartParser(colors, defaultTextPt = 18f, defaultTitlePt = 21.6f).parse(root)
                else -> ChartParser(colors).parse(root)
            }
        } catch (e: Exception) {
            null
        }
    }

    /** In place of a chart that cannot be read. */
    fun unsupported() = Chart(null, listOf(ChartPlot(ChartType.UNSUPPORTED, emptyList(), emptyList())), emptyList(), null, border = Chart.BORDER)

    /** Nothing of [chart] is drawn but the name of its kind. */
    fun isUnsupported(chart: Chart): Boolean = chart.plots.isNotEmpty() && chart.plots.all { it.type == ChartType.UNSUPPORTED }
}
