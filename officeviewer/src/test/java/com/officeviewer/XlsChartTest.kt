package com.officeviewer

import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.edit.SheetEditSession
import com.officeviewer.internal.edit.XmlDom
import com.officeviewer.model.Chart
import com.officeviewer.model.ChartGrouping
import com.officeviewer.model.ChartType
import com.officeviewer.model.LabelPosition
import com.officeviewer.model.LegendPosition
import com.officeviewer.model.Sheet
import com.officeviewer.model.Workbook
import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertNotNull
import org.junit.Assert.assertNull
import org.junit.Assert.assertTrue
import org.junit.Test
import org.w3c.dom.Element
import java.io.File

/** Charts of Excel 97–2003 workbooks, as shown and as converted. charts97.xls has one of each kind. */
class XlsChartTest {
    private fun resource(name: String): File = File(javaClass.classLoader!!.getResource(name)!!.toURI())

    private val converted: File by lazy {
        File("build/office-writer").apply { mkdirs() }.resolve("charts97.xlsx").also { OfficeWriter.convert(resource("charts97.xls"), it) }
    }

    private val old: Workbook by lazy { OfficeReader.read(resource("charts97.xls")) as Workbook }

    private fun sheet(book: Workbook, name: String): Sheet = book.sheets.first { it.name == name }
    private val charts: List<Chart> by lazy { sheet(old, "Biểu đồ").charts.map { it.chart } }

    private fun describe(c: Chart): String = buildString {
        append(listOf(c.title?.text, c.legend, c.background, c.plotBackground, c.textSizePt)).append('\n')
        for (a in c.axes) append(listOf(a.title, a.deleted, a.min, a.max, a.majorUnit, a.majorGridlines, a.reversed, a.position)).append('\n')
        for (p in c.plots) {
            append(listOf(p.type, p.grouping, p.horizontal, p.categories, p.gapWidthPct, p.overlapPct, p.holeSizePct, p.firstSliceAngle)).append('\n')
            for (s in p.series) append(listOf(s.name, s.color, s.values, s.formatCode, s.pointColors, s.labels?.position, s.smooth, s.bubbleSizes)).append('\n')
        }
    }

    @Test
    fun chartsStandWhereTheirAnchorsSay() {
        val placed = sheet(old, "Biểu đồ").charts
        assertEquals(12, placed.size)
        assertEquals(listOf(2 to 0, 2 to 6, 16 to 0), placed.take(3).map { it.row to it.col })
        val s = sheet(old, "Biểu đồ")
        val width = (0 until 5).sumOf { s.columnWidthsPt[it].toDouble() } + s.columnWidthsPt[5] / 2
        assertEquals(width.toFloat(), placed[0].widthPt, 1f)
        val height = (2 until 14).sumOf { s.rowHeightsPt[it].toDouble() } + s.rowHeightsPt[14] / 2
        assertEquals(height.toFloat(), placed[0].heightPt, 1f)
    }

    @Test
    fun columnsHaveTitlesColorsAndLabels() {
        val c = charts[0]
        assertEquals("Doanh thu 2005\nhai chi nhánh", c.title!!.text)
        assertEquals(0xFF333399.toInt(), c.title!!.color)
        assertEquals(LegendPosition.BOTTOM, c.legend)
        assertEquals(listOf("Tháng", "Số lượng"), c.axes.map { it.title })
        assertEquals(listOf(0.0, 200.0, 50.0), c.axes[1].let { listOf(it.min, it.max, it.majorUnit) })
        val p = c.plots.single()
        assertEquals(ChartType.BAR, p.type)
        assertEquals(listOf("Tháng 1", "Tháng 2", "Tháng 3", "Tháng 4"), p.categories)
        assertEquals(listOf("Hà Nội", "Đà Nẵng"), p.series.map { it.name })
        assertEquals(listOf(120.0, 150.0, 90.0, 180.0), p.series[0].values)
        assertEquals(0xFF4F81BD.toInt(), p.series[0].color)
        assertEquals(0xFFFF0000.toInt(), p.series[0].pointColors!![2])
        assertTrue(p.series[0].labels!!.showValue)
        assertNull(p.series[1].labels)
        // The shape's own fill is nearer the truth than the palette color beside it.
        assertEquals(0xFFED7D31.toInt(), p.series[1].color)
        assertEquals(0xFFC0C0C0.toInt(), c.plotBackground)
    }

    @Test
    fun everyKindIsRead() {
        val stacked = charts[1].plots.single()
        assertEquals(ChartGrouping.PERCENT_STACKED, stacked.grouping)
        assertTrue(stacked.horizontal)
        assertTrue(charts[1].axes[0].reversed)
        // Colors nobody chose are those Excel 2003 takes from the palette.
        assertEquals(listOf(0xFF9999FF.toInt(), 0xFF993366.toInt()), stacked.series.map { it.color })
        assertNull("a deleted title", charts[1].title)

        assertEquals(listOf(ChartType.BAR, ChartType.LINE), charts[2].plots.map { it.type })
        assertEquals("0%", charts[2].plots[1].series.single().formatCode)
        assertEquals(0.5, charts[2].axes[3].max!!, 0.0)
        assertTrue(charts[2].plots[1].series.single().smooth)

        val doughnut = charts[3].plots.single()
        assertEquals(ChartType.DOUGHNUT, doughnut.type)
        assertEquals(50f, doughnut.holeSizePct)
        assertEquals(90f, doughnut.firstSliceAngle)
        assertEquals("the title is the name of the only series", "Hà Nội", charts[3].title!!.text)
        assertTrue(doughnut.series.single().labels!!.showPercent)

        assertEquals(ChartType.PIE, charts[4].plots.single().type)
        assertEquals(ChartType.RADAR, charts[5].plots.single().type)
        val bubbles = charts[6].plots.single()
        assertEquals(ChartType.BUBBLE, bubbles.type)
        assertEquals(listOf(10.0, 30.0, 20.0, -15.0), bubbles.series.single().bubbleSizes)
        // The bounds of a logarithmic axis are stored as powers.
        assertEquals(ChartType.SCATTER, charts[7].plots.single().type)
        assertEquals(1.0 to 10000.0, charts[7].axes[0].min to charts[7].axes[0].max)
        assertEquals("the trend line is no series", 1, charts[7].plots.single().series.size)
        assertEquals(listOf(5.0, 7.0, 6.0), charts[8].plots.single().series.single().values)
        assertEquals(ChartType.AREA, charts[9].plots.single().type)
        assertEquals("1/1/2005", charts[9].plots.single().categories[0])
        val kept = charts[10].plots.single()
        assertEquals(listOf("Bút", "Vở", "Sách"), kept.categories)
        assertEquals("Tồn", kept.series.single().name)
        assertEquals(ChartType.UNSUPPORTED, charts[11].plots.single().type)
    }

    @Test
    fun chartSheetsAreSheetsWithTheChartAlone() {
        assertEquals(listOf("Dữ liệu", "Biểu đồ", "Tổng hợp"), old.sheets.map { it.name })
        val s = sheet(old, "Tổng hợp")
        assertFalse(s.showGridLines)
        val c = s.charts.single()
        assertEquals(700f to 480f, c.widthPt to c.heightPt)
        assertEquals("Tổng hợp cả năm", c.chart.title!!.text)
        assertEquals(ChartGrouping.STACKED, c.chart.plots.single().grouping)
        assertEquals(LegendPosition.RIGHT, c.chart.legend)
    }

    @Test
    fun convertedChartsAreTheSame() {
        val new = OfficeReader.read(converted) as Workbook
        assertEquals(old.sheets.map { it.name }, new.sheets.map { it.name })
        for ((a, b) in old.sheets.zip(new.sheets)) {
            // One of an unknown kind has nothing to convert.
            val before = a.charts.filter { it.chart.plots.none { p -> p.type == ChartType.UNSUPPORTED } }
            assertEquals(before.map { describe(it.chart) }, b.charts.map { describe(it.chart) })
            for ((x, y) in before.zip(b.charts)) {
                assertEquals(x.row to x.col, y.row to y.col)
                assertEquals(x.widthPt, y.widthPt, 1f)
                assertEquals(x.heightPt, y.heightPt, 1f)
            }
        }
    }

    @Test
    fun convertedChartsFollowTheirCells() = OpcPackage(converted).use { pkg ->
        fun formulas(n: Int) = Regex("<c:f>(.*?)</c:f>").findAll(pkg.bytes("xl/charts/chart$n.xml")!!.decodeToString()).map { it.groupValues[1] }.toList()
        val cat = "'Dữ liệu'!\$A\$2:\$A\$5"
        assertEquals(listOf("'Dữ liệu'!\$B\$1", cat, "'Dữ liệu'!\$B\$2:\$B\$5", "'Dữ liệu'!\$C\$1", cat, "'Dữ liệu'!\$C\$2:\$C\$5"), formulas(1).map { it.replace("&apos;", "'") })
        assertTrue(formulas(11).all { it.startsWith("'Kho'!") })
        val text = pkg.bytes("xl/charts/chart8.xml")!!.decodeToString()
        assertTrue("<c:trendlineType val=\"linear\"/>" in text && "<c:logBase val=\"10\"/>" in text)
        assertTrue("<c:multiLvlStrRef>" in pkg.bytes("xl/charts/chart9.xml")!!.decodeToString())
        assertTrue("<c:dateAx>" in pkg.bytes("xl/charts/chart10.xml")!!.decodeToString())
        assertTrue("<c:bar3DChart>" in pkg.bytes("xl/charts/chart11.xml")!!.decodeToString())
    }

    @Test
    fun convertedChartsFollowTheSchema() = OpcPackage(converted).use { pkg ->
        // Excel repairs, that is drops, a chart whose elements are in another order than the schema's.
        val parts = pkg.partNames().filter { it.startsWith("xl/charts/chart") }.toList()
        assertEquals(12, parts.size)
        for (part in parts) {
            fun walk(e: Element) {
                val names = XmlDom.childElements(e).map { it.localName }
                ORDER[e.localName]?.let { order ->
                    val at = names.map { n -> order.indexOf(n).also { assertTrue("$part ${e.localName} has $n", it >= 0) } }
                    assertEquals("$part ${e.localName}: $names", at.sorted(), at)
                }
                XmlDom.childElements(e).forEach { walk(it) }
            }
            walk(XmlDom.parse(pkg.bytes(part)!!).documentElement)
        }
    }

    @Test
    fun editingAConvertedWorkbookKeepsItsCharts() {
        val session = OfficeReader.readEditable(converted, workDir = converted.parentFile).session as SheetEditSession
        val saved = File(converted.parentFile, "charts97-edited.xlsx")
        try {
            assertNotNull(session.setCell(0, 1, 1, "500"))
            session.writeTo(saved)
        } finally {
            session.close()
        }
        val book = OfficeReader.read(saved) as Workbook
        assertEquals("500", book.sheets[0].cell(1, 1)!!.text)
        assertEquals(11, sheet(book, "Biểu đồ").charts.size)
    }

    @Test
    fun damagedChartsDoNotStopTheRest() {
        val bytes = resource("charts97.xls").readBytes()
        val random = kotlin.random.Random(15)
        val file = File(converted.parentFile, "damaged97.xls")
        // Past the header, tables, directory and the workbook's own records; bodies only change, sizes may too.
        repeat(150) {
            val bad = bytes.copyOf()
            repeat(12) { bad[random.nextInt(4096, bad.size)] = random.nextInt(256).toByte() }
            file.writeBytes(bad)
            try {
                OfficeReader.read(file)
            } catch (_: OfficeReadException) {
            }
        }
    }

    private companion object {
        fun names(s: String) = s.split(' ')

        val SER = names("idx order tx spPr invertIfNegative marker explosion dPt dLbls trendline errBars cat xVal val yVal bubbleSize bubble3D smooth shape")
        val AXIS = names(
            "axId scaling delete axPos majorGridlines minorGridlines title numFmt majorTickMark minorTickMark tickLblPos spPr txPr crossAx crosses crossesAt " +
                "crossBetween auto lblAlgn lblOffset baseTimeUnit tickLblSkip tickMarkSkip noMultiLvlLbl majorUnit majorTimeUnit minorUnit minorTimeUnit dispUnits",
        )
        val GROUP = names(
            "barDir ofPieType scatterStyle radarStyle wireframe grouping varyColors ser dLbls dropLines hiLowLines upDownBars marker gapWidth overlap gapDepth " +
                "splitType splitPos custSplit secondPieSize serLines firstSliceAng holeSize bubbleScale showNegBubbles sizeRepresents axId",
        )
        val ORDER = mapOf(
            "chartSpace" to names("date1904 roundedCorners chart spPr txPr"),
            "chart" to names("title autoTitleDeleted view3D plotArea legend plotVisOnly dispBlanksAs"),
            "title" to names("tx overlay spPr txPr"),
            "view3D" to names("rotX hPercent rotY depthPercent rAngAx perspective"),
            "ser" to SER,
            "dPt" to names("idx invertIfNegative marker explosion spPr"),
            "dLbls" to names("dLbl numFmt spPr txPr dLblPos showLegendKey showVal showCatName showSerName showPercent showBubbleSize separator"),
            "dLbl" to names("idx delete tx numFmt spPr txPr dLblPos showLegendKey showVal showCatName showSerName showPercent showBubbleSize separator"),
            "trendline" to names("name spPr trendlineType order period forward backward intercept dispRSqr dispEq"),
            "legend" to names("legendPos legendEntry overlay spPr txPr"),
            "scaling" to names("logBase orientation max min"),
            "catAx" to AXIS, "valAx" to AXIS, "dateAx" to AXIS, "serAx" to AXIS,
        ) + names("barChart bar3DChart lineChart areaChart pieChart doughnutChart ofPieChart radarChart scatterChart bubbleChart").associateWith { GROUP }
    }
}
