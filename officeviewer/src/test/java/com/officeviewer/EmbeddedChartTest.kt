package com.officeviewer

import com.officeviewer.internal.OpcPackage
import com.officeviewer.model.Chart
import com.officeviewer.model.ChartElement
import com.officeviewer.model.ChartType
import com.officeviewer.model.PictureElement
import com.officeviewer.model.Presentation
import com.officeviewer.model.SlideElement
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.Workbook
import org.junit.Assert.assertArrayEquals
import org.junit.Assert.assertEquals
import org.junit.Assert.assertNotNull
import org.junit.Assert.assertTrue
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

    /** What a chart shows, to compare two of them. */
    private fun shown(c: Chart) = listOf(c.title?.text, c.title?.sizePt, c.textSizePt, c.legendSizePt, c.textColor, c.legend, c.legendLeftOut, c.background, c.border, c.plotBackground) +
        c.plots.flatMap { p -> listOf(p.type, p.categories) + p.series.flatMap { listOf(it.name, it.values, it.color, it.pointColors?.toList()) } }

    @Test
    fun convertedDocumentsHoldTheCharts() {
        val docx = objects(converted("embedded97.doc")(OfficeReader) as WordDocument)
        // The damaged chart without a picture has nothing to keep.
        val before = word.filterIndexed { i, _ -> i != 5 }
        assertEquals(before.size, docx.size)
        for ((a, b) in before.zip(docx)) {
            if (a is WordInline.ChartObject) {
                b as WordInline.ChartObject
                assertEquals(shown(a.chart), shown(b.chart))
                assertEquals(listOf(a.widthPt, a.heightPt), listOf(b.widthPt, b.heightPt))
            } else {
                assertArrayEquals((a as WordInline.Image).image.bytes, (b as WordInline.Image).image.bytes)
            }
        }

        val pptx = objects(converted("embedded97.ppt")(OfficeReader) as Presentation)
        val old = slides.filterIndexed { i, _ -> i != 5 }
        assertEquals(old.size, pptx.size)
        for ((a, b) in old.zip(pptx)) {
            assertEquals(a.xf, b.xf)
            if (a is ChartElement) assertEquals(shown(a.chart), shown((b as ChartElement).chart))
            else assertArrayEquals((a as PictureElement).image.bytes, (b as PictureElement).image.bytes)
        }
        // Only the picture can show a part of a chart.
        assertEquals(0.5f, (pptx.last() as PictureElement).cropLeft, 0.001f)
    }

    @Test
    fun chartsComeWithTheWorkbookTheyReferTo() {
        for ((name, dir) in listOf("embedded97.doc" to "word", "embedded97.ppt" to "ppt")) {
            converted(name)(OfficeReader)
            OpcPackage(File("build/office-writer/${name}x")).use { pkg ->
                val charts = pkg.partNames().filter { it.startsWith("$dir/charts/") && !it.contains("_rels") }
                assertEquals(4, charts.size)
                for (part in charts) {
                    val root = pkg.xml(part)!!
                    val book = pkg.relTarget(part, root.child("externalData")!!.relAttr("id"))!!
                    val file = File.createTempFile("book", ".xlsx")
                    val workbook = try {
                        file.writeBytes(pkg.bytes(book)!!)
                        OfficeReader.read(file) as Workbook
                    } finally {
                        file.delete()
                    }
                    for (ref in root.descendants("numRef") + root.descendants("strRef")) {
                        val (sheetName, range) = ref.child("f")!!.text.split("!")
                        val sheet = workbook.sheets.single { it.name == sheetName.trim('\'') }
                        val (from, to) = range.replace("$", "").split(":").let { it.first() to it.last() }.let { (a, b) -> at(a) to at(b) }
                        val cells = (from.first..to.first).flatMap { r -> (from.second..to.second).mapNotNull { sheet.cell(r, it) } }
                        val points = ref.descendants("pt").map { it.child("v")!!.text }
                        for (p in points) assertTrue("$p in $range", cells.any { it.text == p || it.number == p.toDoubleOrNull() })
                    }
                }
            }
        }
    }

    private fun at(cell: String): Pair<Int, Int> = cell.dropWhile { it.isLetter() }.toInt() - 1 to cell.first() - 'A'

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
