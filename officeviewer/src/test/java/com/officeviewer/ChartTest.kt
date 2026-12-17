package com.officeviewer

import com.officeviewer.internal.ColorResolver
import com.officeviewer.internal.Theme
import com.officeviewer.internal.chart.AxisScale
import com.officeviewer.internal.chart.ChartParser
import com.officeviewer.internal.xml.Xml
import com.officeviewer.model.Chart
import com.officeviewer.model.ChartElement
import com.officeviewer.model.ChartGrouping
import com.officeviewer.model.ChartType
import com.officeviewer.model.LegendPosition
import com.officeviewer.model.Presentation
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.Workbook
import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertNull
import org.junit.Assert.assertTrue
import org.junit.Test
import java.io.File

class ChartTest {
    private fun resource(name: String): File = File(javaClass.classLoader!!.getResource(name)!!.toURI())

    private fun parse(plotArea: String, extra: String = ""): Chart {
        val xml = """<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart>$extra
            <c:plotArea>$plotArea</c:plotArea></c:chart></c:chartSpace>"""
        return ChartParser(ColorResolver(Theme.DEFAULT)).parse(Xml.parse(xml.byteInputStream()))
    }

    private fun ser(idx: Int, name: String?, cats: List<String>, vals: List<Double>, extra: String = ""): String {
        val tx = name?.let { "<c:tx><c:strRef><c:strCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>$it</c:v></c:pt></c:strCache></c:strRef></c:tx>" } ?: ""
        val c = cats.mapIndexed { i, s -> "<c:pt idx=\"$i\"><c:v>$s</c:v></c:pt>" }.joinToString("")
        val v = vals.mapIndexed { i, d -> "<c:pt idx=\"$i\"><c:v>$d</c:v></c:pt>" }.joinToString("")
        return """<c:ser><c:idx val="$idx"/><c:order val="$idx"/>$tx$extra
            <c:cat><c:strRef><c:strCache><c:ptCount val="${cats.size}"/>$c</c:strCache></c:strRef></c:cat>
            <c:val><c:numRef><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${vals.size}"/>$v</c:numCache></c:numRef></c:val></c:ser>"""
    }

    @Test
    fun readsColumnChartFromXlsx() {
        val wb = OfficeReader.read(resource("chart_column.xlsx")) as Workbook
        val sheet = wb.sheets[0]
        assertEquals("2100", sheet.cell(7, 1)?.text)
        val placed = sheet.charts.single()
        assertEquals(1, placed.row)
        assertEquals(3, placed.col)
        assertTrue(placed.widthPt > 200 && placed.heightPt > 150)
        // The chart reaches column K, so the sheet's used range includes it.
        assertTrue(sheet.colCount >= 11)

        val chart = placed.chart
        val plot = chart.plots.single()
        assertEquals(ChartType.BAR, plot.type)
        assertFalse(plot.horizontal)
        assertEquals(ChartGrouping.CLUSTERED, plot.grouping)
        assertEquals(listOf("T1", "T2", "T3", "T4", "T5", "T6"), plot.categories)
        val s = plot.series.single()
        assertEquals(listOf(100.0, 200.0, 300.0, 400.0, 500.0, 600.0), s.values)
        assertEquals("Series1", s.name)
        // The file's theme is Office 2007-2010, whose accent 1 is 4F81BD.
        assertEquals(0xFF4F81BD.toInt(), s.color)
        assertEquals(LegendPosition.RIGHT, chart.legend)
        assertNull(chart.title)
        val valAx = chart.axes.single { it.isValue }
        assertTrue(valAx.majorGridlines)
    }

    @Test
    fun excelAxisBounds() {
        val s = AxisScale.compute(100.0, 600.0, maxTicks = 8)
        assertEquals(0.0, s.min, 0.0)
        assertEquals(700.0, s.max, 0.0)
        assertEquals(100.0, s.unit, 0.0)
        assertEquals(8, s.ticks.size)

        val neg = AxisScale.compute(-35.0, 80.0, maxTicks = 8)
        assertTrue(neg.min <= -35 && neg.max >= 80)
        assertTrue(neg.ticks.contains(0.0))

        val fixed = AxisScale.compute(0.0, 1.0, fixedMin = 0.0, fixedMax = 1.0, maxTicks = 10)
        assertEquals(1.0, fixed.max, 0.0)
        assertEquals(0.1, fixed.unit, 1e-12)
    }

    @Test
    fun readsTitleLegendAndSeriesNames() {
        val title = """<c:title><c:tx><c:rich><a:p><a:pPr><a:defRPr sz="1600" b="1"/></a:pPr><a:r><a:t>Doanh thu</a:t></a:r></a:p></c:rich></c:tx></c:title>"""
        val chart = parse(
            """<c:lineChart><c:grouping val="standard"/>
               ${ser(0, "Năm 2025", listOf("Q1", "Q2"), listOf(1.0, 2.0))}
               ${ser(1, "Năm 2026", listOf("Q1", "Q2"), listOf(3.0, 4.0), "<c:marker><c:symbol val=\"none\"/></c:marker>")}
               <c:marker val="1"/><c:axId val="1"/><c:axId val="2"/></c:lineChart>""",
            "$title<c:legend><c:legendPos val=\"b\"/></c:legend>",
        )
        assertEquals("Doanh thu", chart.title?.text)
        assertEquals(16f, chart.title!!.sizePt, 0f)
        assertTrue(chart.title!!.bold)
        assertEquals(LegendPosition.BOTTOM, chart.legend)
        val plot = chart.plots.single()
        assertEquals(ChartType.LINE, plot.type)
        assertEquals(listOf("Năm 2025", "Năm 2026"), plot.series.map { it.name })
        assertTrue(plot.series[0].showMarkers)
        assertFalse(plot.series[1].showMarkers)
        // The second series takes the second accent color.
        assertEquals(0xFFED7D31.toInt(), plot.series[1].color)
    }

    @Test
    fun pieSlicesGetTheirOwnColors() {
        val dPt = "<c:dPt><c:idx val=\"1\"/><c:spPr><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></c:spPr></c:dPt>"
        val chart = parse(
            """<c:pieChart><c:varyColors val="1"/>
               ${ser(0, null, listOf("A", "B", "C"), listOf(5.0, 3.0, 2.0), dPt)}
               <c:dLbls><c:showPercent val="1"/></c:dLbls></c:pieChart>""",
        )
        val s = chart.plots.single().series.single()
        assertEquals(ChartType.PIE, chart.plots.single().type)
        val colors = s.pointColors!!
        assertEquals(0xFF4472C4.toInt(), colors[0])
        assertEquals(0xFFFF0000.toInt(), colors[1])
        assertEquals(0xFFA5A5A5.toInt(), colors[2])
        assertTrue(s.labels!!.showPercent)
    }

    @Test
    fun stackedBarsAndScatter() {
        val bar = parse(
            """<c:barChart><c:barDir val="bar"/><c:grouping val="percentStacked"/>
               ${ser(0, "A", listOf("x"), listOf(1.0))}${ser(1, "B", listOf("x"), listOf(3.0))}</c:barChart>""",
        ).plots.single()
        assertTrue(bar.horizontal)
        assertEquals(ChartGrouping.PERCENT_STACKED, bar.grouping)
        assertEquals(100f, bar.overlapPct, 0f)

        val scatter = parse(
            """<c:scatterChart><c:scatterStyle val="lineMarker"/><c:ser><c:idx val="0"/><c:order val="0"/>
               <c:xVal><c:numRef><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>1.5</c:v></c:pt><c:pt idx="1"><c:v>2.5</c:v></c:pt></c:numCache></c:numRef></c:xVal>
               <c:yVal><c:numRef><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt></c:numCache></c:numRef></c:yVal>
               </c:ser></c:scatterChart>""",
        ).plots.single()
        assertEquals(ChartType.SCATTER, scatter.type)
        assertEquals(listOf(1.5, 2.5), scatter.series[0].xValues)
        assertEquals(listOf(10.0, 20.0), scatter.series[0].values)
    }

    @Test
    fun readsChartsInWordText() {
        val doc = OfficeReader.read(resource("chart_word.docx")) as WordDocument
        val charts = doc.blocks.filterIsInstance<WordParagraph>().flatMap { it.inlines }
            .filterIsInstance<WordInline.ChartObject>()
        assertEquals(2, charts.size)
        val column = charts[0]
        assertEquals(432f, column.widthPt, 0.5f)
        assertEquals(252f, column.heightPt, 0.5f)
        val plot = column.chart.plots.single()
        assertEquals(ChartType.BAR, plot.type)
        assertEquals(listOf("Q1", "Q2", "Q3", "Q4"), plot.categories)
        assertEquals(listOf("2025", "2026"), plot.series.map { it.name })
        // The chart's own text size (c:txPr sz="1800") wins over Word's default.
        assertEquals(18f, column.chart.textSizePt, 0f)
        assertNull(column.chart.title)

        val pie = charts[1].chart
        assertEquals(ChartType.PIE, pie.plots.single().type)
        // One named series and no title element: Office shows the series name as the title.
        assertEquals("Thị phần", pie.title?.text)
        assertTrue(pie.plots.single().series.single().labels!!.showPercent)
    }

    @Test
    fun readsChartsOnSlides() {
        val p = OfficeReader.read(resource("chart_slides.pptx")) as Presentation
        val first = p.slides[0].elements.filterIsInstance<ChartElement>()
        assertEquals(listOf(ChartType.BAR, ChartType.PIE), first.map { it.chart.plots.single().type })
        // 0.7in from the left, 7.5in wide.
        assertEquals(0.7f * 914400f, first[0].xf.x, 1f)
        assertEquals(7.5f * 914400f, first[0].xf.w, 1f)
        assertEquals(LegendPosition.BOTTOM, first[0].chart.legend)

        val line = p.slides[1].elements.filterIsInstance<ChartElement>().single().chart
        assertEquals(ChartType.LINE, line.plots.single().type)
        assertEquals(14f, line.textSizePt, 0f)
        assertTrue(line.plots.single().series.all { it.showMarkers })
    }

    @Test
    fun chartTextSizes() {
        // No sizes in the chart: Excel and Word use 9pt labels and a 14pt title.
        val plain = parse("<c:barChart>${ser(0, "A", listOf("x"), listOf(1.0))}</c:barChart>", "<c:title/>")
        assertEquals(9f, plain.textSizePt, 0f)
        assertEquals(14f, plain.title!!.sizePt, 0f)

        // A size for the whole chart: labels use it, the title is 20% larger.
        val xml = """<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:title/><c:plotArea>
            <c:barChart>${ser(0, "A", listOf("x"), listOf(1.0))}</c:barChart>
            <c:valAx><c:axId val="2"/><c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1100"/></a:pPr></a:p></c:txPr></c:valAx>
            </c:plotArea><c:legend><c:legendPos val="r"/></c:legend></c:chart>
            <c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1500"/></a:pPr></a:p></c:txPr></c:chartSpace>"""
        val sized = ChartParser(ColorResolver(Theme.DEFAULT)).parse(Xml.parse(xml.byteInputStream()))
        assertEquals(11f, sized.textSizePt, 0f)
        assertEquals(15f, sized.legendSizePt, 0f)
        assertEquals(18f, sized.title!!.sizePt, 0.01f)
    }
}
