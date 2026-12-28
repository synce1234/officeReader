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
}
