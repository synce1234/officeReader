package com.officeviewer

import androidx.compose.ui.geometry.Rect
import com.officeviewer.internal.ColorResolver
import com.officeviewer.internal.NumberFormatter
import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.Theme
import com.officeviewer.internal.chart.AxisScale
import com.officeviewer.internal.chart.BoxStatistics
import com.officeviewer.internal.chart.ChartParser
import com.officeviewer.internal.chart.ChartTree
import com.officeviewer.internal.chart.HistogramBins
import com.officeviewer.internal.chart.SurfaceBands
import com.officeviewer.internal.chart.SurfaceGeometry
import com.officeviewer.internal.chart.SurfaceGrid
import com.officeviewer.internal.chart.SurfaceProjection
import com.officeviewer.internal.xlsx.XlsxParser
import com.officeviewer.internal.xml.Xml
import com.officeviewer.model.Chart
import com.officeviewer.model.ChartElement
import com.officeviewer.model.ChartGrouping
import com.officeviewer.model.ChartNode
import com.officeviewer.model.ChartType
import com.officeviewer.model.ChartView3D
import com.officeviewer.model.LabelPosition
import com.officeviewer.model.LegendPosition
import com.officeviewer.model.ParentLabels
import com.officeviewer.model.PictureElement
import com.officeviewer.model.Presentation
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.Workbook
import com.officeviewer.ui.chart.TreemapLayout
import org.junit.Assert.assertArrayEquals
import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertNull
import org.junit.Assert.assertTrue
import org.junit.Test
import java.io.File
import kotlin.math.abs
import kotlin.random.Random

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
    fun logarithmicAxesGoByPowers() {
        val s = AxisScale.logarithmic(3.0, 800.0, 10.0)
        assertEquals(listOf(1.0, 10.0, 100.0, 1000.0), s.ticks.map { Math.round(it).toDouble() })
        assertEquals(1.0 / 3, s.fraction(10.0), 1e-9)
        assertEquals("nothing at or under zero has a place", 0.0, s.fraction(-5.0), 0.0)
        assertEquals(0.01, AxisScale.logarithmic(0.02, 5.0, 10.0).min, 1e-12)
        // Too many powers for the room there is: every few.
        assertEquals(4, AxisScale.logarithmic(1.0, 1e9, 10.0, maxTicks = 3).ticks.size)
        val c = parse("""<c:lineChart>${ser(0, "a", listOf("x"), listOf(5.0))}<c:axId val="1"/><c:axId val="2"/></c:lineChart>
            <c:catAx><c:axId val="1"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:logBase val="10"/></c:scaling></c:valAx>""")
        assertEquals(10.0, c.axes[1].logBase!!, 0.0)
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
            "$title<c:legend><c:legendPos val=\"b\"/><c:legendEntry><c:idx val=\"0\"/><c:delete val=\"0\"/></c:legendEntry><c:legendEntry><c:idx val=\"1\"/><c:delete val=\"1\"/></c:legendEntry></c:legend>",
        )
        assertEquals("Doanh thu", chart.title?.text)
        assertEquals(16f, chart.title!!.sizePt, 0f)
        assertTrue(chart.title!!.bold)
        assertEquals(LegendPosition.BOTTOM, chart.legend)
        assertEquals(setOf(1), chart.legendLeftOut)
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

    private fun points(name: String, vararg v: Double) = "<c:$name><c:numRef><c:numCache><c:formatCode>0.0</c:formatCode><c:ptCount val=\"${v.size}\"/>" +
        v.mapIndexed { i, d -> "<c:pt idx=\"$i\"><c:v>$d</c:v></c:pt>" }.joinToString("") + "</c:numCache></c:numRef></c:$name>"

    @Test
    fun radarStyles() {
        fun radar(style: String, extra: String = "") =
            parse("<c:radarChart><c:radarStyle val=\"$style\"/>${ser(0, "A", listOf("x", "y", "z"), listOf(1.0, 2.0, 3.0), extra)}</c:radarChart>").plots.single()
        val none = "<c:marker><c:symbol val=\"none\"/></c:marker>"
        val plain = radar("standard")
        assertEquals(ChartType.RADAR, plain.type)
        assertEquals(listOf("x", "y", "z"), plain.categories)
        assertTrue(plain.series[0].showLine)
        assertFalse(plain.series[0].showMarkers || plain.filled)
        assertTrue(radar("marker").series[0].showMarkers)
        // How Excel writes a radar chart without markers.
        assertFalse(radar("marker", none).series[0].showMarkers)
        val fill = "<c:spPr><a:solidFill><a:srgbClr val=\"00FF00\"/></a:solidFill><a:ln><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></a:ln></c:spPr>"
        val filled = radar("filled", fill)
        assertTrue(filled.filled)
        assertFalse(filled.series[0].showLine || filled.series[0].showMarkers)
        assertEquals(0xFF00FF00.toInt(), filled.series[0].color)
        assertEquals(0xFFFF0000.toInt(), radar("standard", fill).series[0].color)
    }

    @Test
    fun radarSpokesFollowTheValueAxisLine() {
        fun axis(line: String) = parse("<c:valAx><c:axId val=\"2\"/><c:spPr><a:ln>$line</a:ln></c:spPr></c:valAx>").axes.single()
        assertFalse(axis("<a:noFill/>").showLine)
        assertTrue(axis("<a:solidFill><a:srgbClr val=\"00FF00\"/></a:solidFill>").showLine)
    }

    @Test
    fun bubbleSettings() {
        fun bubble(extra: String, inSeries: String = "") = parse(
            """<c:bubbleChart><c:varyColors val="0"/><c:ser><c:idx val="0"/><c:order val="0"/>$inSeries
               ${points("xVal", 1.0, 2.0)}${points("yVal", 10.0, 20.0)}${points("bubbleSize", 4.0, -9.0)}</c:ser>$extra</c:bubbleChart>""",
        ).plots.single()
        val usual = bubble("")
        assertEquals(ChartType.BUBBLE, usual.type)
        val s = usual.series[0]
        assertEquals(listOf(1.0, 2.0), s.xValues)
        assertEquals(listOf(10.0, 20.0), s.values)
        assertEquals(listOf(4.0, -9.0), s.bubbleSizes)
        assertEquals("0.0", s.xFormatCode)
        assertEquals(100f, usual.bubbleScalePct, 0f)
        assertFalse(usual.sizeIsWidth || usual.showNegativeBubbles)
        assertEquals(Chart.WHITE, s.outline)
        assertNull(s.negativeColor)

        val set = bubble(
            """<c:dLbls><c:dLblPos val="ctr"/><c:showSerName val="1"/><c:showBubbleSize val="1"/></c:dLbls>
               <c:bubbleScale val="50"/><c:showNegBubbles val="1"/><c:sizeRepresents val="w"/>""",
            """<c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:invertIfNegative val="1"/>""",
        )
        assertEquals(50f, set.bubbleScalePct, 0f)
        assertTrue(set.sizeIsWidth && set.showNegativeBubbles)
        assertNull(set.series[0].outline)
        assertEquals(Chart.WHITE, set.series[0].negativeColor)
        val labels = set.series[0].labels!!
        assertTrue(labels.showSeries && labels.showBubbleSize)
        assertEquals(LabelPosition.CENTER, labels.position)
        assertEquals(300f, bubble("<c:bubbleScale val=\"900\"/>").bubbleScalePct, 0f)
    }

    @Test
    fun readsRadarAndBubbleChartsFromFiles() {
        val sheet = (OfficeReader.read(resource("radar_bubble.xlsx")) as Workbook).sheets[0]
        val inSheet = sheet.charts.map { it.chart.plots.single() }
        assertEquals(listOf(ChartType.RADAR, ChartType.BUBBLE), inSheet.map { it.type })
        assertEquals(listOf("T1", "T2", "T3", "T4", "T5", "T6"), inSheet[0].categories)
        assertEquals(listOf(3.0, 60.0, 5.0, 25.0), inSheet[1].series[0].bubbleSizes)
        assertEquals(150f, inSheet[1].bubbleScalePct, 0f)

        val doc = OfficeReader.read(resource("radar_bubble.docx")) as WordDocument
        val inText = doc.blocks.filterIsInstance<WordParagraph>().flatMap { it.inlines }.filterIsInstance<WordInline.ChartObject>().map { it.chart.plots.single() }
        assertEquals(listOf(ChartType.BUBBLE, ChartType.RADAR), inText.map { it.type })
        assertTrue(inText[0].sizeIsWidth)

        val slides = (OfficeReader.read(resource("radar_bubble.pptx")) as Presentation).slides
        val onSlides = slides.map { s -> s.elements.filterIsInstance<ChartElement>().map { it.chart.plots.single() } }
        assertEquals(listOf(listOf(ChartType.RADAR, ChartType.BUBBLE), listOf(ChartType.RADAR, ChartType.RADAR)), onSlides.map { l -> l.map { it.type } })
        assertTrue(onSlides[0][0].filled && onSlides[0][1].showNegativeBubbles)
        assertEquals(listOf(true, false), onSlides[1].map { p -> p.series.all { it.showMarkers } })
    }

    @Test
    fun surfaceBandsFollowTheValueAxis() {
        val bands = SurfaceBands(AxisScale(-20.0, 60.0, 20.0))
        assertEquals(listOf(-20.0, 0.0, 20.0, 40.0, 60.0), bands.limits.toList())
        assertEquals(listOf(0, 1, 2, 3, 3), listOf(-20.0, 0.0, 39.9, 40.0, 60.0).map { bands.of(it) })
        assertEquals(1..2, bands.between(0.0, 40.0))
        // Level ground on a limit shows in one band only.
        assertEquals(1..1, bands.between(0.0, 0.0))
        assertEquals(0..0, bands.between(-5.0, 0.0))
        // A fixed maximum between two gridlines ends the last band.
        assertEquals(listOf(0.0, 20.0, 40.0, 50.0), SurfaceBands(AxisScale(0.0, 50.0, 20.0)).limits.toList())
        assertEquals(60.0, AxisScale.compute(0.0, 60.0, maxTicks = 6, headroom = false).max, 0.0)
    }

    @Test
    fun surfaceBandsCoverATriangleExactly() {
        fun area(p: DoubleArray, n: Int) = abs((0 until n).sumOf { val j = (it + 1) % n; p[it * 3] * p[j * 3 + 1] - p[j * 3] * p[it * 3 + 1] }) / 2
        val random = Random(7)
        val bands = SurfaceBands(AxisScale(0.0, 100.0, 10.0))
        repeat(500) {
            val t = DoubleArray(9) { random.nextDouble() * 100 }
            val v = listOf(t[2], t[5], t[8])
            val tmp = DoubleArray(24)
            val out = DoubleArray(24)
            val sum = bands.between(v.min(), v.max()).sumOf { b ->
                val n = SurfaceGeometry.clip(t, 3, bands.limits[b], bands.limits[b + 1], tmp, out)
                for (i in 0 until n) assertTrue(out[i * 3 + 2] in bands.limits[b] - 1e-9..bands.limits[b + 1] + 1e-9)
                area(out, n)
            }
            assertEquals(area(t, 3), sum, 1e-6)
        }
    }

    @Test
    fun surfaceProjection() {
        fun at(p: SurfaceProjection, x: Double, y: Double, z: Double) = DoubleArray(2).also { p.project(x, y, z, it) }
        // From above: categories left to right, the first series at the bottom, values without height.
        val top = SurfaceProjection(ChartView3D(90f, 0f, 0f), 1.0, 1.0)
        assertArrayEquals(doubleArrayOf(-0.5, 0.5), at(top, 0.0, 0.0, 0.0), 1e-9)
        assertArrayEquals(doubleArrayOf(0.5, -0.5), at(top, 1.0, 1.0, 1.0), 1e-9)
        // Office's usual view: from the front, right and above.
        val usual = SurfaceProjection(ChartView3D(), 0.6, 1.0)
        assertTrue(usual.nearX == 1.0 && usual.nearZ == 0.0 && usual.eyeX > 1 && usual.eyeZ < 0)
        assertTrue(at(usual, 0.5, 0.0, 1.0)[0] > at(usual, 0.5, 0.0, 0.0)[0])
        assertTrue(at(usual, 0.5, 0.0, 1.0)[1] < at(usual, 0.5, 0.0, 0.0)[1])
        // With perspective the far side looks smaller.
        fun width(z: Double) = at(usual, 1.0, 0.5, z)[0] - at(usual, 0.0, 0.5, z)[0]
        assertTrue(width(1.0) < width(0.0))
        val behind = SurfaceProjection(ChartView3D(15f, 200f), 0.6, 1.0)
        assertTrue(behind.nearX == 0.0 && behind.nearZ == 1.0)
    }

    @Test
    fun surfaceCellsAreDrawnBackToFront() {
        assertEquals(listOf(3, 2, 1, 0), SurfaceGeometry.backToFront(4, -5.0, false))
        assertEquals(listOf(0, 1, 2, 3), SurfaceGeometry.backToFront(4, 5.0, false))
        assertEquals(listOf(0, 1, 2, 3), SurfaceGeometry.backToFront(4, -5.0, true))
        // Seen from the middle, both ends come first.
        assertEquals(setOf(1, 2), SurfaceGeometry.backToFront(4, 0.5, false).takeLast(2).toSet())
    }

    @Test
    fun largeSurfacesAreThinnedOut() {
        val grid = SurfaceGrid(List(500) { r -> List(3) { c -> if (r == 499 && c == 1) null else r * 10.0 + c } }, 3, 100)
        assertEquals(100, grid.rows)
        assertEquals(3, grid.columns)
        assertEquals(2.0, grid.value(0, 2), 0.0)
        assertEquals(4992.0, grid.value(99, 2), 0.0)
        assertEquals(0.0, grid.value(99, 1), 0.0)
        assertEquals(2, SurfaceGrid(listOf(listOf(1.0)), 1, 100).rows)
    }

    @Test
    fun readsSurfaceChartsFromFiles() {
        val sheet = (OfficeReader.read(resource("surface.xlsx")) as Workbook).sheets[0]
        val (solid, contour) = sheet.charts.map { it.chart.plots.single() }
        assertEquals(ChartType.SURFACE, solid.type)
        assertEquals(12, solid.series.size)
        assertEquals(15, solid.categories.size)
        assertEquals(listOf(15f, 20f, 15f), solid.view!!.let { listOf(it.rotX, it.rotY, it.fieldOfView) })
        assertEquals(listOf(90f, 0f, 0f), contour.view!!.let { listOf(it.rotX, it.rotY, it.fieldOfView) })
        assertEquals(3L, solid.seriesAxisId)
        assertEquals(3, sheet.charts[0].chart.axes.size)

        val doc = OfficeReader.read(resource("surface.docx")) as WordDocument
        val (formatted, wire) = doc.blocks.filterIsInstance<WordParagraph>().flatMap { it.inlines }.filterIsInstance<WordInline.ChartObject>().map { it.chart.plots.single() }
        assertEquals(0xFFFF0000.toInt(), formatted.bandColors[1])
        assertEquals(mapOf(1 to 0xFF000000.toInt()), formatted.bandLines)
        assertEquals(solid.bandColors[0], formatted.bandColors[0])
        assertTrue(wire.wireframe && !formatted.wireframe)

        val slides = (OfficeReader.read(resource("surface.pptx")) as Presentation).slides
        val onSlides = slides.flatMap { it.elements }.filterIsInstance<ChartElement>().map { it.chart.plots.single() }
        assertEquals(List(4) { ChartType.SURFACE }, onSlides.map { it.type })
        assertEquals(listOf(90f, 35f, -20f, 0f), onSlides.map { it.view!!.rotX })
    }

    @Test
    fun surfaceViewDefaults() {
        fun view(name: String) = parse("<c:$name>${ser(0, "A", listOf("x", "y"), listOf(1.0, 2.0))}</c:$name>").plots.single().view!!
        assertEquals(90f, view("surfaceChart").rotX, 0f)
        assertEquals(0f, view("surfaceChart").fieldOfView, 0f)
        assertEquals(15f, view("surface3DChart").rotX, 0f)
        assertNull(view("surface3DChart").heightPct)
    }

    // ---------------------------------------------------------------- charts of Office 2016

    private fun bins(values: List<Double>, rule: HistogramBins.Rule): List<Pair<String, Int>> =
        HistogramBins.of(values, rule) { NumberFormatter.format(it, "General").text }.let { it.labels.zip(it.counts) }

    private val few = listOf(12.0, 10.0, 11.0, 13.0, 15.0)

    @Test
    fun histogramChoosesRangesByScottsRule() {
        // 3.5 * 1.9235 / cbrt(5) = 3.937, to two digits.
        assertEquals(listOf("[10, 13.9]" to 4, "(13.9, 17.8]" to 1), bins(few, HistogramBins.Rule()))
        assertEquals(listOf("[5, 6]" to 3), bins(listOf(5.0, 5.0, 5.0), HistogramBins.Rule()))
        assertEquals(emptyList<Pair<String, Int>>(), bins(emptyList(), HistogramBins.Rule()))
    }

    @Test
    fun histogramFollowsTheRangesOfTheFile() {
        assertEquals(
            listOf("≤ 11" to 2, "(11, 13]" to 2, "(13, 14]" to 0, "> 14" to 1),
            bins(few, HistogramBins.Rule(width = 2.0, underflow = HistogramBins.Limit(11.0), overflow = HistogramBins.Limit(14.0))),
        )
        assertEquals(
            listOf("< 11" to 1, "[11, 13)" to 2, "[13, 15)" to 1, "≥ 15" to 1),
            bins(few, HistogramBins.Rule(2.0, null, HistogramBins.Limit(11.0), HistogramBins.Limit(15.0), closedLeft = true)),
        )
        // A value on a border counts once: below it, or above it when ranges are closed at the left.
        assertEquals(listOf("[0, 1]" to 2, "(1, 2]" to 1), bins(listOf(0.0, 1.0, 2.0), HistogramBins.Rule(count = 2)))
        assertEquals(listOf("[0, 1)" to 1, "[1, 2]" to 2), bins(listOf(0.0, 1.0, 2.0), HistogramBins.Rule(count = 2, closedLeft = true)))
        // The number of bins includes those at the ends.
        assertEquals(4, bins(few, HistogramBins.Rule(count = 4, underflow = HistogramBins.Limit(11.0), overflow = HistogramBins.Limit(14.0))).size)
        assertEquals("(1.67, 3.33]", bins(listOf(0.0, 5.0), HistogramBins.Rule(count = 3))[1].first)
        // Adding up tenths leaves no trace in the labels.
        assertEquals("(0.3, 0.4]", bins(listOf(0.0, 0.7), HistogramBins.Rule(width = 0.1))[3].first)
        // A tiny width does not make millions of columns.
        assertTrue(bins(listOf(0.0, 1e9), HistogramBins.Rule(width = 1.0)).size <= 1001)
        // Automatic limits are three deviations from the mean, here past all values.
        assertEquals(few.size, bins(few, HistogramBins.Rule(underflow = HistogramBins.Limit(null), overflow = HistogramBins.Limit(null))).sumOf { it.second })
    }

    @Test
    fun histogramCountsEveryValueOnce() {
        val random = Random(13)
        repeat(300) {
            val values = List(random.nextInt(1, 60)) { random.nextInt(-50, 50) / 4.0 }
            val rule = HistogramBins.Rule(
                width = if (random.nextBoolean()) random.nextInt(1, 9) / 4.0 else null,
                count = if (random.nextBoolean()) random.nextInt(1, 12) else null,
                underflow = if (random.nextBoolean()) HistogramBins.Limit(random.nextInt(-60, 60) / 4.0) else null,
                overflow = if (random.nextBoolean()) HistogramBins.Limit(random.nextInt(-60, 60) / 4.0) else null,
                closedLeft = random.nextBoolean(),
            )
            assertEquals(values.size, bins(values, rule).sumOf { it.second })
        }
    }

    @Test
    fun readsOffice2016ChartsFromCellsOfAHiddenSheet() {
        val sheet = (OfficeReader.read(resource("chartex.xlsx")) as Workbook).sheets.single()
        val charts = sheet.charts.map { it.chart }
        assertEquals(6, charts.size)

        val waterfall = charts[0].plots.single()
        assertEquals("Dòng tiền", charts[0].title?.text)
        assertEquals(ChartType.WATERFALL, waterfall.type)
        assertEquals(listOf(120.0, 60.0, 35.0, -25.0, 190.0, -80.0, -30.0, 80.0), waterfall.series[0].values)
        assertEquals("Hoàn tiền", waterfall.categories[3])
        assertEquals("#,##0\" tr\"", waterfall.series[0].formatCode)
        assertEquals(setOf(0, 4, 7), waterfall.totals)
        assertTrue(waterfall.connectorLines)
        val (up, down, total) = waterfall.changeColors
        assertEquals(listOf(total, up, up, down, total, down, down, total), waterfall.series[0].pointColors)
        assertEquals(3, setOf(up, down, total).size)

        val histogram = charts[1].plots.single()
        assertEquals(ChartType.BAR, histogram.type)
        assertEquals(25.0, histogram.series[0].values.sumOf { it!! }, 0.0)
        assertTrue(histogram.categories[0].startsWith("[10, "))

        // Causes that appear more than once are added up, the largest first, with the share so far as a line.
        val (bars, line) = charts[2].plots
        assertEquals(listOf("Giao trễ", "Hỏng", "Sai màu", "Thiếu", "Khác"), bars.categories)
        assertEquals(listOf(69.0, 25.0, 9.0, 6.0, 4.0), bars.series[0].values)
        assertEquals(ChartType.LINE, line.type)
        assertEquals(69.0 / 113, line.series[0].values[0]!!, 1e-9)
        assertEquals(1.0, line.series[0].values.last()!!, 1e-9)
        assertFalse(line.showInLegend)
        assertEquals(1.0, charts[2].axes.single { it.id == line.valueAxisId }.max!!, 0.0)

        assertEquals(ChartType.FUNNEL, charts[3].plots.single().type)
        assertEquals(listOf("< 15", "[15, 20)", "[20, 25)", "[25, 30)", "[30, 35)", "≥ 35"), charts[4].plots.single().categories)
        assertEquals(ChartType.UNSUPPORTED, charts[5].plots.single().type)
        assertEquals("regionMap", charts[5].plots.single().sourceName)
    }

    @Test
    fun readsOffice2016ChartsWhileEditing() {
        OpcPackage(resource("chartex.xlsx")).use { pkg ->
            val parsed = XlsxParser(pkg, pkg.mainPart()!!).parseEditable()
            assertEquals(ChartType.WATERFALL, parsed.workbook.sheets[0].charts[0].chart.plots.single().type)
            assertEquals(1, parsed.hiddenSheets.size)
        }
    }

    @Test
    fun readsOffice2016ChartsFromDocx() {
        val doc = OfficeReader.read(resource("chartex.docx")) as WordDocument
        val inlines = doc.blocks.filterIsInstance<WordParagraph>().flatMap { it.inlines }
        val charts = inlines.filterIsInstance<WordInline.ChartObject>().map { it.chart }
        assertEquals(listOf(ChartType.WATERFALL, ChartType.BAR, ChartType.BAR), charts.map { it.plots[0].type })
        assertEquals(0xFFC00000.toInt(), charts[0].plots[0].changeColors[1])
        assertEquals(6, charts[2].plots[0].categories.size)
        // A kind that is not drawn shows the picture Word saved of it.
        assertEquals(1, inlines.filterIsInstance<WordInline.Image>().size)
    }

    @Test
    fun readsOffice2016ChartsFromPptx() {
        val slides = (OfficeReader.read(resource("chartex.pptx")) as Presentation).slides
        val types = slides.take(2).flatMap { s -> s.elements.map { (it as ChartElement).chart.plots[0].type } }
        assertEquals(listOf(ChartType.WATERFALL, ChartType.FUNNEL, ChartType.BAR, ChartType.BAR), types)
        assertTrue(slides[2].elements[0] is PictureElement)
        assertEquals("regionMap", (slides[2].elements[1] as ChartElement).chart.plots.single().sourceName)
    }

    private fun box(inclusive: Boolean, vararg v: Int) = BoxStatistics.of(v.map { it.toDouble() }, inclusive)!!

    @Test
    fun boxQuartilesIncludeOrLeaveOutTheMedian() {
        // The exclusive values are those Excel showed in a question on Microsoft's forum.
        val out = box(false, 13, 5, 6, 8, 9, 12, 12, 13)
        assertEquals(listOf(6.5, 10.5, 12.75), listOf(out.q1, out.median, out.q3))
        val with = box(true, 5, 6, 8, 9, 12, 12, 13, 13)
        assertEquals(listOf(7.5, 10.5, 12.25), listOf(with.q1, with.median, with.q3))
        val odd = listOf(false, true).map { box(it, 1, 2, 3, 4, 5, 6, 7) }
        assertEquals(listOf(2.0 to 6.0, 2.5 to 5.5), odd.map { it.q1 to it.q3 })
        assertEquals(listOf(4.0, 4.0), odd.map { it.median })
    }

    @Test
    fun boxWhiskersLeaveOutOutliers() {
        val b = box(true, 1, 2, 3, 4, 5, 6, 7, 30)
        assertEquals(listOf(30.0), b.outliers)
        assertEquals(1.0 to 7.0, b.low to b.high)
        assertEquals(7.25, b.mean, 1e-9)
        assertEquals(7, b.inner.size)
        for (inclusive in listOf(false, true)) {
            assertNull(BoxStatistics.of(emptyList(), inclusive))
            val one = box(inclusive, 4)
            assertEquals(setOf(4.0), setOf(one.low, one.q1, one.median, one.q3, one.high, one.mean))
        }
    }

    private fun outline(n: ChartNode): String =
        "${n.label}=${n.value.toInt()}" + if (n.children.isEmpty()) "" else n.children.joinToString(",", "(", ")") { outline(it) }

    @Test
    fun treeTakesEmptyLabelsFromTheRowAbove() {
        val rows = listOf(
            listOf("Best", "First", "A") to 3.0, listOf("", "", "B") to 4.0, listOf("", "Second", "C") to 5.0,
            listOf("Worst", "Third", "E") to 4.0, listOf("", "Fourth", "") to 3.0, listOf("", "Fifth", "") to null,
            // Labels repeated in each row, and a branch that comes back later.
            listOf("Best", "First", "D") to 1.0, listOf("Best", "", "F") to 2.0, listOf("", "Zero", "") to -1.0,
        )
        val nodes = ChartTree.build(List(3) { l -> rows.map { it.first[l] } }, rows.map { it.second }, mapOf(1 to 99)) { it }
        assertEquals(
            listOf("Best=15(First=10(A=3,B=4,D=1,F=2),Second=5(C=5))", "Worst=7(Third=4(E=4),Fourth=3)"),
            nodes.map { outline(it) },
        )
        assertEquals(listOf(0, 1), nodes.map { it.color })
        assertEquals(listOf(0, 99, 0, 0), nodes[0].children[0].children.map { it.color })
        // Without labels every value stands for itself.
        assertEquals(listOf("=1", "=2"), ChartTree.build(emptyList(), listOf(1.0, 2.0), emptyMap()) { it }.map { outline(it) })
    }

    @Test
    fun treemapPartsFillTheAreaBySize() {
        val random = Random(14)
        repeat(200) {
            val area = Rect(10f, 20f, 10f + random.nextInt(20, 400), 20f + random.nextInt(20, 400))
            val sizes = List(random.nextInt(1, 40)) { random.nextDouble(0.1, 100.0) }.sortedDescending()
            val parts = TreemapLayout.split(sizes, area)
            assertEquals(sizes.size, parts.size)
            val scale = area.width.toDouble() * area.height / sizes.sum()
            parts.forEachIndexed { i, r ->
                assertEquals(sizes[i] * scale, r.width.toDouble() * r.height, area.width * area.height * 1e-3)
                assertTrue(r.left >= area.left - 0.01f && r.top >= area.top - 0.01f && r.right <= area.right + 0.01f && r.bottom <= area.bottom + 0.01f)
                for (o in parts.drop(i + 1)) assertTrue(minOf(r.right, o.right) - maxOf(r.left, o.left) < 0.01f || minOf(r.bottom, o.bottom) - maxOf(r.top, o.top) < 0.01f)
            }
        }
    }

    @Test
    fun readsHierarchyAndBoxChartsFromXlsx() {
        val charts = (OfficeReader.read(resource("hierarchy.xlsx")) as Workbook).sheets[0].charts.map { it.chart.plots.single() }
        assertEquals(
            listOf(ChartType.TREEMAP, ChartType.TREEMAP, ChartType.SUNBURST, ChartType.BOX_WHISKER, ChartType.BOX_WHISKER, ChartType.UNSUPPORTED),
            charts.map { it.type },
        )
        assertEquals("regionMap", charts[5].sourceName)
        assertEquals(listOf(ParentLabels.OVERLAPPING, ParentLabels.BANNER), charts.take(2).map { it.parentLabels })
        for (c in charts.take(3)) {
            assertEquals("Đồ uống=87(Cà phê=52(Phin=30,Pha máy=22),Trà=23(Trà sen=14,Trà đào=9),Nước ép=12)", outline(c.nodes[0]))
            assertEquals(4, c.nodes.map { it.color }.toSet().size)
            assertEquals(listOf("Đồ uống", "Món chính", "Tráng miệng", "Khác"), c.nodes.map { it.label })
        }
        val (a, b) = charts[3].series
        assertEquals(listOf("Sáng", "Tối"), charts[3].categories)
        assertEquals(listOf(30.0), a.boxes[0]!!.outliers)
        assertEquals(listOf(14.0, 19.0), a.boxes[1]!!.let { listOf(it.q1, it.q3) })
        assertEquals(listOf(9.5, 12.0), b.boxes[1]!!.let { listOf(it.q1, it.q3) })
        assertTrue(charts[4].meanLine && charts[4].series[0].boxes[0]!!.showInner)
        assertFalse(charts[3].meanLine || a.boxes[0]!!.showInner)
    }

    @Test
    fun readsHierarchyAndBoxChartsFromDocxAndPptx() {
        val inlines = (OfficeReader.read(resource("hierarchy.docx")) as WordDocument).blocks.filterIsInstance<WordParagraph>().flatMap { it.inlines }
        val word = inlines.filterIsInstance<WordInline.ChartObject>().map { it.chart.plots.single() }
        val slides = (OfficeReader.read(resource("hierarchy.pptx")) as Presentation).slides
        val ppt = slides.take(2).flatMap { s -> s.elements.map { (it as ChartElement).chart.plots.single() } }
        assertEquals(listOf(ChartType.TREEMAP, ChartType.SUNBURST, ChartType.BOX_WHISKER), word.map { it.type })
        assertEquals(listOf(ChartType.TREEMAP, ChartType.SUNBURST, ChartType.BOX_WHISKER, ChartType.TREEMAP), ppt.map { it.type })
        for (c in (word + ppt).filter { it.nodes.isNotEmpty() }) {
            assertEquals("Đồ uống=87(Cà phê=52(Phin=30,Pha máy=22),Trà=23(Trà sen=14,Trà đào=9),Nước ép=12)", outline(c.nodes[0]))
        }
        assertEquals(0xFFC00000.toInt(), word[0].nodes[0].children[0].children[1].color)
        assertEquals(ParentLabels.NONE, ppt[0].parentLabels)
        assertEquals(2, word[2].series.size)
    }
}
