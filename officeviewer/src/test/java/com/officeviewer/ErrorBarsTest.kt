package com.officeviewer

import com.officeviewer.internal.OpcPackage
import com.officeviewer.model.ChartErrorBars
import com.officeviewer.model.Workbook
import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertNull
import org.junit.Assert.assertTrue
import org.junit.Test
import java.io.File
import java.nio.ByteBuffer
import java.nio.ByteOrder

/** Error bars of charts, as read from files. Expected numbers follow the equations in Microsoft's help on error bars. */
class ErrorBarsTest {
    private fun d(vararg v: Number) = v.map { it.toDouble() }

    private fun xml(kind: String, extra: String = "", type: String = "both", dir: String = "y", before: String = "") =
        """<c:errBars><c:errDir val="$dir"/><c:errBarType val="$type"/><c:errValType val="$kind"/>$extra$before</c:errBars>"""

    private fun bars(area: String): List<ChartErrorBars> = ChartFile.read(area).plots.single().series.single().errorBars
    private fun columns(y: List<Double?>, bar: String) = bars(ChartFile.columns(y.indices.map { "c$it" }, y, bar)).single()

    @Test
    fun fixedValuesAndSides() {
        val both = columns(d(10, 20), xml("fixedVal", """<c:val val="3"/>"""))
        assertTrue(both.vertical)
        assertTrue(both.endCaps)
        assertEquals(d(3, 3), both.plus)
        assertEquals(d(3, 3), both.minus)
        assertNull(both.center)
        val plus = columns(d(10, 20), xml("fixedVal", """<c:noEndCap val="1"/><c:val val="3"/>""", "plus"))
        assertFalse(plus.endCaps)
        assertEquals(d(3, 3) to listOf(null, null), plus.plus to plus.minus)
        val minus = columns(d(10, 20), xml("fixedVal", """<c:val val="3"/>""", "minus"))
        assertEquals(listOf(null, null) to d(3, 3), minus.plus to minus.minus)
    }

    @Test
    fun percentagesAreOfEachValue() {
        assertEquals(listOf(1.0, null, 4.0), columns(listOf(10.0, null, 40.0), xml("percentage", """<c:val val="10"/>""")).plus)
    }

    /** 2, 4, 4, 4, 5, 5, 7, 9: the mean is 5, the squares of the distances from it come to 32. */
    @Test
    fun deviationsAndStandardErrors() {
        val y = d(2, 4, 4, 4, 5, 5, 7, 9)
        val deviation = columns(y, xml("stdDev", """<c:val val="2"/>"""))
        assertEquals(5.0, deviation.center!!, 1e-12)
        for (v in deviation.plus) assertEquals(2 * 2.13808993529940, v!!, 1e-12)
        val error = columns(y, xml("stdErr"))
        assertNull(error.center)
        for (v in error.minus) assertEquals(0.755928946018454, v!!, 1e-12)
        // One value has neither.
        assertTrue(bars(ChartFile.columns(listOf("a"), d(4), xml("stdErr"))).isEmpty())
    }

    @Test
    fun valuesOfItsOwn() {
        val own = xml("cust", ChartFile.numbers("plus", listOf(1.0, null, 3.0)) + ChartFile.numbers("minus", d(0.5)))
        val b = columns(d(10, 20, 30), own)
        assertEquals(listOf(1.0, null, 3.0), b.plus)
        assertEquals("one value is for all points", d(0.5, 0.5, 0.5), b.minus)
    }

    @Test
    fun pointsHaveThemBothWays() {
        val look = """<c:spPr><a:ln w="19050"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill><a:prstDash val="sysDot"/></a:ln></c:spPr>"""
        val all = bars(ChartFile.scatter(d(1, 2, 4), d(5, 6, 7), xml("percentage", """<c:val val="50"/>""", dir = "x", before = look) + xml("fixedVal", """<c:val val="1"/>""")))
        assertEquals(listOf(false, true), all.map { it.vertical })
        assertEquals(d(0.5, 1, 2), all[0].plus)
        assertEquals(0xFF00FF00.toInt(), all[0].color)
        assertEquals(1.5f, all[0].lineWidthPt, 0f)
        assertEquals(listOf(1f, 1f), all[0].dashes)
    }

    @Test
    fun onesThatCannotBeWorkedOutAreLeftOut() {
        assertTrue(bars(ChartFile.columns(listOf("a", "b"), d(1, 2), xml("fixedVal"))).isEmpty())
        assertTrue(bars(ChartFile.columns(listOf("a", "b"), d(1, 2), xml("cust"))).isEmpty())
        val hidden = xml("fixedVal", """<c:val val="1"/>""", before = "<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>")
        assertTrue(bars(ChartFile.columns(listOf("a", "b"), d(1, 2), hidden)).isEmpty())
    }

    /** charts97.xls with the record of its trendline (28 bytes) turned into one of error bars (14 bytes) and one to skip. */
    private fun workbook(direction: Int, source: Int, caps: Int, value: Double): File {
        val bytes = File(javaClass.classLoader!!.getResource("charts97.xls")!!.toURI()).readBytes()
        val at = (0 until bytes.size - 4).single { bytes[it] == 0x4B.toByte() && bytes[it + 1] == 0x10.toByte() && bytes[it + 2] == 0x1C.toByte() && bytes[it + 3] == 0.toByte() }
        ByteBuffer.wrap(bytes, at, 32).order(ByteOrder.LITTLE_ENDIAN).putShort(0x105B).putShort(14)
            .put(direction.toByte()).put(source.toByte()).put(caps.toByte()).put(1).putDouble(value).putShort(0)
            .putShort(0x1FFF).putShort(10).put(ByteArray(10))
        return File("build/office-writer").apply { mkdirs() }.resolve("charts97_errors_$direction$source.xls").apply { writeBytes(bytes) }
    }

    private fun read(f: File) = (OfficeReader.read(f) as Workbook).sheets.first { it.name == "Biểu đồ" }.charts[7].chart.plots.single().series.single()
    private fun describe(b: ChartErrorBars) = listOf(b.vertical, b.plus, b.minus, b.center, b.endCaps, b.color, b.lineWidthPt)

    @Test
    fun errorBarsOfOldWorkbooks() {
        for ((direction, source) in listOf(3 to 2, 4 to 1, 1 to 5, 2 to 3)) {
            val file = workbook(direction, source, caps = direction % 2, value = 2.0)
            val series = read(file)
            val b = series.errorBars.single()
            val n = series.values.size
            assertEquals(direction > 2, b.vertical)
            assertEquals(direction % 2 == 1, b.endCaps)
            val (there, none) = if (direction % 2 == 1) b.plus to b.minus else b.minus to b.plus
            assertEquals(List(n) { null }, none)
            if (source == 2) assertEquals(List(n) { 2.0 }, there)
            if (source == 1) assertEquals(series.values.map { it!! / 50 }, there)
            assertEquals(source == 3, b.center != null)

            val copy = File("build/office-writer/charts97_errors_$direction$source.xlsx").also { OfficeWriter.convert(file, it) }
            assertEquals(describe(b), describe(read(copy).errorBars.single()))
            val text = OpcPackage(copy).use { it.bytes("xl/charts/chart8.xml")!!.decodeToString() }
            assertTrue(text, text.indexOf("<c:errBars>") in 1 until text.indexOf("<c:xVal>"))
        }
    }
}
