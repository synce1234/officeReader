package com.officeviewer

import com.officeviewer.model.ChartTrendline
import com.officeviewer.model.TrendlineType
import com.officeviewer.model.Workbook
import org.junit.Assert.assertEquals
import org.junit.Assert.assertNull
import org.junit.Assert.assertTrue
import org.junit.Test
import java.io.File
import kotlin.math.exp
import kotlin.math.ln
import kotlin.math.pow

/** Trendlines of charts, as read from files. Expected numbers are certified ones of NIST, examples of Microsoft, or exact curves. */
class TrendlineTest {
    private fun d(vararg v: Number) = v.map { it.toDouble() }

    private fun xml(type: String, extra: String = "", before: String = "") = """<c:trendline>$before<c:trendlineType val="$type"/>$extra</c:trendline>"""

    private fun lines(x: List<Double?>, y: List<Double?>, trend: String) = ChartFile.read(ChartFile.scatter(x, y, trend)).plots.single().series.single().trendlines
    private fun line(x: List<Double?>, y: List<Double?>, trend: String): ChartTrendline = lines(x, y, trend).single()

    private val label = """<c:dispRSqr val="1"/><c:dispEq val="1"/>"""

    @Test
    fun linear() {
        val t = line(d(1, 2, 3, 4, 5), d(2, 4, 5, 4, 5), xml("linear", label))
        assertEquals(TrendlineType.LINEAR, t.type)
        assertEquals(2.2, t.coefficients[0], 1e-9)
        assertEquals(0.6, t.coefficients[1], 1e-9)
        assertEquals(0.6, t.rSquared!!, 1e-9)
        assertEquals(listOf(1.0, 5.0), listOf(t.from, t.to))
        assertEquals("y = 0.6x + 2.2\nR² = 0.6", t.label)
    }

    /** NIST StRD, NoInt1: a line through the origin. */
    @Test
    fun interceptIsKept() {
        val t = line((60..70).map { it.toDouble() }, (130..140).map { it.toDouble() }, xml("linear", """<c:intercept val="0"/>$label"""))
        assertEquals(0.0, t.coefficients[0], 0.0)
        assertEquals(2.07438016528926, t.coefficients[1], 1e-12)
        assertEquals(0.999365492298663, t.rSquared!!, 1e-12)
        assertEquals("y = 2.0744x\nR² = 0.9994", t.label)
        val c = line(d(1, 2, 3), d(5, 7, 9), xml("poly", """<c:order val="2"/><c:intercept val="3"/>"""))
        assertEquals(3.0, c.coefficients[0], 0.0)
        assertEquals(2.0, c.coefficients[1], 1e-9)
    }

    /** NIST StRD, Wampler1: all six coefficients are 1. */
    @Test
    fun polynomial() {
        val x = (0..20).map { it.toDouble() }
        val t = line(x, x.map { v -> (0..5).sumOf { v.pow(it) } }, xml("poly", """<c:order val="5"/>$label"""))
        assertEquals(6, t.coefficients.size)
        for (c in t.coefficients) assertEquals(1.0, c, 1e-4)
        assertEquals(1.0, t.rSquared!!, 1e-12)
        assertEquals("y = x⁵ + x⁴ + x³ + x² + x + 1\nR² = 1", t.label)
    }

    /** Microsoft's example for LOGEST: units sold in months 11 to 16 are 495.3 times 1.4633 to the power of the month. */
    @Test
    fun exponential() {
        val t = line(d(11, 12, 13, 14, 15, 16), d(33100, 47300, 69000, 102000, 150000, 220000), xml("exp", label))
        assertEquals(495.3, t.coefficients[0], 0.05)
        assertEquals(ln(1.4633), t.coefficients[1], 1e-4)
        assertTrue(t.label!!, t.label!!.startsWith("y = 495.3e^(0.3807x)\nR² = 0.999"))
    }

    @Test
    fun logarithmicAndPower() {
        val x = d(1, 2, 5, 9)
        val l = line(x, x.map { 3 * ln(it) - 1 }, xml("log", label))
        assertEquals(-1.0, l.coefficients[0], 1e-9)
        assertEquals(3.0, l.coefficients[1], 1e-9)
        assertEquals("y = 3ln(x) - 1\nR² = 1", l.label)
        val p = line(x, x.map { 2 * it.pow(1.5) }, xml("power", label))
        assertEquals(2.0, p.coefficients[0], 1e-9)
        assertEquals(1.5, p.coefficients[1], 1e-9)
        assertEquals("y = 2x^1.5\nR² = 1", p.label)
        assertEquals(2 * 4.0.pow(1.5), p.valueAt(4.0), 1e-9)
    }

    @Test
    fun movingAverage() {
        val t = line(d(1, 2, 3, 4), d(2, 4, 9, 3), xml("movingAvg", """<c:period val="2"/>"""))
        assertEquals(TrendlineType.MOVING_AVERAGE, t.type)
        assertEquals(listOf(null, 3.0, 6.5, 6.0), t.averages)
        assertNull(t.label)
    }

    @Test
    fun forecastsMakeTheLineLonger() {
        val t = line(d(1, 2, 3), d(1, 2, 3), xml("linear", """<c:forward val="2"/><c:backward val="0.5"/>"""))
        assertEquals(listOf(0.5, 5.0), listOf(t.from, t.to))
        assertEquals(5.0, t.valueAt(5.0), 1e-9)
    }

    /** Categories count from 1; empty cells are left out. */
    @Test
    fun columnsHaveTrendlinesToo() {
        val c = ChartFile.read(ChartFile.columns(listOf("a", "b", "c", "d"), listOf(3.0, null, 7.0, 9.0), xml("linear", label)))
        val t = c.plots.single().series.single().trendlines.single()
        assertEquals("y = 2x + 1\nR² = 1", t.label)
        assertEquals(listOf(1.0, 4.0), listOf(t.from, t.to))
    }

    /** Excel counts days from 1900 on a date axis. */
    @Test
    fun equationsOnDateAxesAreInDays() {
        val area = ChartFile.columns(listOf("a"), listOf(10.0, 20.0, 40.0), xml("linear", """<c:dispEq val="1"/>"""), "lineChart")
            .replace("catAx", "dateAx").replace(ChartFile.texts("cat", listOf("a")), ChartFile.numbers("cat", d(100, 101, 103)))
        assertEquals("y = 10x - 990", ChartFile.read(area).plots.single().series.single().trendlines.single().label)
    }

    @Test
    fun linesThatCannotBeWorkedOutAreLeftOut() {
        val x = d(1, 2, 3)
        assertTrue(lines(x, d(1, -2, 3), xml("exp")).isEmpty())
        assertTrue(lines(x, d(1, 0, 3), xml("power")).isEmpty())
        assertTrue(lines(d(0, 1, 2), d(1, 2, 3), xml("log")).isEmpty())
        assertTrue(lines(x, d(1, 2, 3), xml("poly", """<c:order val="4"/>""")).isEmpty())
        assertTrue(lines(d(2, 2, 2), d(1, 2, 3), xml("linear")).isEmpty())
        assertTrue(lines(listOf(null, null), listOf(null, null), xml("linear")).isEmpty())
        assertEquals(3, ChartFile.read(ChartFile.scatter(x, d(1, -2, 3), xml("exp"))).plots.single().series.single().values.size)
    }

    @Test
    fun looksAndNames() {
        val look = """<c:spPr><a:ln w="25400"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:prstDash val="dash"/></a:ln></c:spPr>"""
        val t = line(d(1, 2, 3), d(1, 2, 4), xml("linear", before = "<c:name>Xu hướng</c:name>$look"))
        assertEquals("Xu hướng", t.name)
        assertEquals(0xFFFF0000.toInt(), t.color)
        assertEquals(2f, t.lineWidthPt, 0f)
        assertEquals(listOf(4f, 3f), t.dashes)
        val two = lines(d(1, 2, 3), d(1, 2, 4), xml("linear") + xml("poly", """<c:order val="2"/>"""))
        assertEquals(listOf(null, null), two.map { it.name })
        // Numbers of the equation as the file wants them.
        val format = """$label<c:trendlineLbl><c:numFmt formatCode="0.00" sourceLinked="0"/></c:trendlineLbl>"""
        assertEquals("y = 1.50x - 0.67\nR² = 0.96", line(d(1, 2, 3), d(1, 2, 4), xml("linear", format)).label)
    }

    @Test
    fun trendlinesOfOldWorkbooks() {
        val file = File(javaClass.classLoader!!.getResource("charts97.xls")!!.toURI())
        val copy = File("build/office-writer").apply { mkdirs() }.resolve("charts97_trend.xlsx").also { OfficeWriter.convert(file, it) }
        fun trends(f: File) = (OfficeReader.read(f) as Workbook).sheets.flatMap { it.charts }.flatMap { it.chart.plots }.flatMap { it.series }.flatMap { it.trendlines }
        val old = trends(file).single()
        assertEquals(TrendlineType.LINEAR, old.type)
        assertEquals(old.coefficients, trends(copy).single().coefficients)
    }

    @Test
    fun anUnseenLineKeepsItsEquation() {
        val line = """<c:trendline><c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:trendlineType val="linear"/><c:dispEq val="1"/></c:trendline>"""
        val t = ChartFile.read(ChartFile.columns(listOf("a", "b", "c"), listOf(3.0, 5.0, 7.0), line)).plots[0].series[0].trendlines.single()
        assertEquals("y = 2x + 1", t.label)
        assertEquals(0, t.color ushr 24)
    }

    /** On a date axis a forecast is in days, while each date has as much room as the next. */
    @Test
    fun forecastsAreInDaysOnADateAxis() {
        val line = """<c:trendline><c:trendlineType val="linear"/><c:forward val="14"/><c:backward val="7"/></c:trendline>"""
        fun read(vararg dates: Double) = ChartFile.read(
            ChartFile.columns(listOf("a"), listOf(3.0, 5.0, 7.0), line).replace("catAx", "dateAx").replace(ChartFile.texts("cat", listOf("a")), ChartFile.numbers("cat", dates.toList())),
        ).plots[0].series[0].trendlines.single()
        val weeks = read(100.0, 107.0, 114.0)
        assertEquals(0.0, weeks.from, 1e-9)
        assertEquals(5.0, weeks.to, 1e-9)
        assertEquals(17.0, read(100.0, 101.0, 102.0).to, 1e-9)
        // Months are counted as such.
        assertEquals(17.0, read(0.0, 31.0, 59.0).to, 1e-9)
    }
}
