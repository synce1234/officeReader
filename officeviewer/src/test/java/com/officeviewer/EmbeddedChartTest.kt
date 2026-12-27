package com.officeviewer

import com.officeviewer.model.Chart
import com.officeviewer.model.ChartElement
import com.officeviewer.model.ChartType
import com.officeviewer.model.PictureElement
import com.officeviewer.model.Presentation
import com.officeviewer.model.SlideElement
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import org.junit.Assert.assertEquals
import org.junit.Assert.assertNotNull
import org.junit.Assert.assertNull
import org.junit.Test
import java.io.File
import kotlin.random.Random

/**
 * Charts embedded in DOC and PPT files. embedded97.doc and embedded97.ppt hold the same objects: two charts of
 * Microsoft Graph, a chart sheet of Excel, cells of Excel with a chart among them, a damaged chart with its
 * picture and one without, a chart shown as an icon, and a chart sheet in an XLSX. The PPT also has the first
 * chart with a part of it cut off.
 */
class EmbeddedChartTest {
    private fun resource(name: String): File = File(javaClass.classLoader!!.getResource(name)!!.toURI())

    private fun objects(d: WordDocument): List<WordInline> =
        d.blocks.filterIsInstance<WordParagraph>().flatMap { it.inlines }.filter { it is WordInline.ChartObject || it is WordInline.Image }

    private fun objects(p: Presentation): List<SlideElement> =
        p.slides.flatMap { it.elements }.filter { it is ChartElement || it is PictureElement }

    private val word: List<WordInline> by lazy { objects(OfficeReader.read(resource("embedded97.doc")) as WordDocument) }
    private val slides: List<SlideElement> by lazy { objects(OfficeReader.read(resource("embedded97.ppt")) as Presentation) }

    private fun converted(name: String): OfficeReader.() -> Any = {
        val out = File("build/office-writer").apply { mkdirs() }.resolve(name + "x")
        OfficeWriter.convert(resource(name), out)
        read(out)
    }

    private val expected = listOf("BAR", "LINE", "PIE", "picture", "picture", "UNSUPPORTED", "picture", "AREA")

    private fun kind(c: Chart) = c.plots.single().type.name

    @Test
    fun onlyChartsAreShownAsCharts() {
        assertEquals(expected, word.map { if (it is WordInline.ChartObject) kind(it.chart) else "picture" })
        assertEquals(expected + "picture", slides.map { if (it is ChartElement) kind(it.chart) else "picture" })
    }

    @Test
    fun graphChartsHaveTheNumbersOfTheirDataSheet() {
        for (c in listOf((word[0] as WordInline.ChartObject).chart, (slides[0] as ChartElement).chart)) {
            assertEquals("Doanh thu", c.title!!.text)
            val p = c.plots.single()
            assertEquals(listOf("Quý 1", "Quý 2", "Quý 3", "Quý 4"), p.categories)
            assertEquals(listOf("Miền Bắc", "Miền Nam"), p.series.map { it.name })
            assertEquals(listOf(20.5, 27.5, 90.0, 20.25), p.series[0].values)
            assertEquals(listOf(30.5, 38.5, 34.5, 31.5), p.series[1].values)
            assertEquals(0xFF4F81BD.toInt(), p.series[0].color)
        }
    }

    @Test
    fun seriesMayBeColumnsAndSomeLeftOut() {
        val p = (word[1] as WordInline.ChartObject).chart.plots.single()
        assertEquals(ChartType.LINE, p.type)
        assertEquals(listOf("T1", "T2", "T3"), p.categories)
        assertEquals(mapOf("Nhập" to listOf(5.0, 7.0, 9.0), "Xuất" to listOf(8.0, 6.0, 4.0)), p.series.associate { it.name to it.values })
    }

    @Test
    fun aChartSheetOfExcelReadsItsCells() {
        val p = (word[2] as WordInline.ChartObject).chart.plots.single()
        assertEquals(listOf("Bút", "Vở", "Sách"), p.categories)
        assertEquals(listOf(11.0, 22.0, 33.0), p.series.single().values)
    }

    @Test
    fun chartsTakeTheSizeOfTheirPicture() {
        for (o in word.filterIsInstance<WordInline.ChartObject>()) {
            assertEquals(300f, o.widthPt, 0.1f)
            assertEquals(200f, o.heightPt, 0.1f)
        }
        // The text of a chart is resized with it: 18 points in one 360 by 240.
        assertEquals(15f, (word[0] as WordInline.ChartObject).chart.textSizePt, 0.01f)
        val xf = slides[1].xf
        assertEquals(listOf(2950f, 900f, 2500f, 1700f), listOf(xf.x, xf.y, xf.w, xf.h).map { it / 1587.5f })
    }

    @Test
    fun convertingKeepsThePictures() {
        val pictures = word.map { o -> if (o is WordInline.ChartObject) o.preview else o as WordInline.Image }
        assertNull(pictures[5])
        assertEquals(1, pictures.count { it == null })
        val docx = objects(converted("embedded97.doc")(OfficeReader) as WordDocument)
        assertEquals(pictures.filterNotNull().map { it.image.bytes.toList() }, docx.map { (it as WordInline.Image).image.bytes.toList() })

        val before = slides.mapNotNull { o -> if (o is ChartElement) o.preview else o as PictureElement }
        val after = objects(converted("embedded97.ppt")(OfficeReader) as Presentation).map { it as PictureElement }
        assertEquals(8, before.size)
        assertEquals(before.map { it.image.bytes.toList() }, after.map { it.image.bytes.toList() })
        assertEquals(0.5f, after.last().cropLeft, 0.001f)
    }

    @Test
    fun damagedObjectsDoNotKeepADocumentFromOpening() {
        val random = Random(16)
        for (name in listOf("embedded97.doc", "embedded97.ppt")) {
            val bytes = resource(name).readBytes()
            val f = File.createTempFile("damaged", name.takeLast(4))
            try {
                repeat(150) {
                    val b = bytes.copyOf()
                    // Past the directory and the text, where the objects are.
                    repeat(40) { b[random.nextInt(b.size / 8, b.size)] = random.nextInt().toByte() }
                    f.writeBytes(b)
                    try {
                        assertNotNull(OfficeReader.read(f))
                    } catch (e: OfficeReadException) {
                        // The document around the objects may be hit too.
                    }
                }
            } finally {
                f.delete()
            }
        }
    }
}
