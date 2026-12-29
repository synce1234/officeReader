package com.officeviewer

import com.officeviewer.model.Chart
import com.officeviewer.model.ChartType
import org.junit.Assert.assertEquals
import org.junit.Assert.assertNull
import org.junit.Test

/** Columns and points placed by X values in one chart. */
class MixedChartTest {
    private val columns = ChartFile.columns(listOf("a", "b", "c"), listOf(3.0, 5.0, 7.0))

    private fun points(xAxis: Int, yAxis: Int) = ChartFile.scatter(listOf(10.0, 20.0), listOf(4.0, 6.0)).substringBefore("<c:valAx>")
        .replace("""axId val="1"""", """axId val="$xAxis"""").replace("""axId val="2"""", """axId val="$yAxis"""")

    private fun secondary(x: String) =
        """<c:valAx><c:axId val="4"/><c:axPos val="r"/></c:valAx><c:valAx><c:axId val="3"/>$x<c:axPos val="t"/></c:valAx>"""

    private fun Chart.xAxis() = xAxisOf(plots.single { it.type == ChartType.SCATTER })?.id

    @Test
    fun pointsOnTheAxisOfTheColumnsCountCategories() {
        assertNull(ChartFile.read(columns.replace("<c:catAx>", points(1, 2) + "<c:catAx>")).xAxis())
    }

    @Test
    fun pointsWithAnXAxisOfTheirOwnUseIt() {
        assertEquals(3L, ChartFile.read(columns.replace("<c:catAx>", points(3, 4) + "<c:catAx>") + secondary("""<c:delete val="0"/>""")).xAxis())
        // One without labels still sets where the points are.
        assertEquals(3L, ChartFile.read(columns.replace("<c:catAx>", points(3, 4) + "<c:catAx>") + secondary("""<c:tickLblPos val="none"/>""")).xAxis())
    }

    /** Excel uses the axis of the columns until the second one is added to the chart. */
    @Test
    fun pointsWhoseXAxisIsNotInTheChartCountCategories() {
        assertNull(ChartFile.read(columns.replace("<c:catAx>", points(3, 4) + "<c:catAx>") + secondary("""<c:delete val="1"/>""")).xAxis())
    }

    @Test
    fun pointsAloneKeepTheirAxisEvenWhenItIsNotShown() {
        val alone = ChartFile.scatter(listOf(10.0, 20.0), listOf(4.0, 6.0))
        assertEquals(1L, ChartFile.read(alone).xAxis())
        assertEquals(1L, ChartFile.read(alone.replace("""<c:axPos val="b"/>""", """<c:delete val="1"/><c:axPos val="b"/>""")).xAxis())
    }

    private fun Chart.axesOfPoints() = plots.single { it.type == ChartType.SCATTER }.let { listOf(xAxisOf(it)?.id, yAxisOf(it)?.id) }

    /** Horizontal bars have their categories, on axis 1, at the left, and their values, on axis 2, along the bottom. */
    private fun acrossBars(xAxis: Int, yAxis: Int, more: String = "") = ChartFile.read(
        columns.replace("<c:barChart>", """<c:barChart><c:barDir val="bar"/>""").replace("""axPos val="b"""", """axPos val="x"""").replace("""axPos val="l"""", """axPos val="b"""")
            .replace("""axPos val="x"""", """axPos val="l"""").replace("<c:catAx>", points(xAxis, yAxis) + "<c:catAx>") + more,
    ).axesOfPoints()

    /** As Jon Peltier's pages on bar-XY combination charts tell: the points have an axis of their own at the right for their Y values. */
    @Test
    fun pointsAcrossBarsGoByTheValuesOfTheBars() {
        assertEquals(listOf(2L, 4L), acrossBars(3, 4, secondary("""<c:delete val="1"/>""")))
        assertEquals(listOf(3L, 4L), acrossBars(3, 4, secondary("""<c:delete val="0"/>""")))
    }

    /** With no such axis their Y values count the bars. */
    @Test
    fun pointsAcrossBarsWithoutAxesCountThem() {
        assertEquals(listOf(2L, null), acrossBars(1, 2))
        assertEquals(listOf(2L, null), acrossBars(3, 4, """<c:valAx><c:axId val="4"/><c:delete val="1"/><c:axPos val="r"/></c:valAx><c:valAx><c:axId val="3"/><c:delete val="1"/><c:axPos val="t"/></c:valAx>"""))
    }
}
