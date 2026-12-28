package com.officeviewer

import com.officeviewer.model.ChartType
import com.officeviewer.model.SecondPlot
import com.officeviewer.model.Workbook
import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertNull
import org.junit.Assert.assertTrue
import org.junit.Test
import java.io.File

/** Pie-of-pie and bar-of-pie charts, as read from files. */
class PieOfPieTest {
    private fun d(vararg v: Number) = v.map { it.toDouble() }

    private fun plot(values: List<Double?>, settings: String, type: String = "pie", extra: String = "") = ChartFile.read(
        """<c:ofPieChart><c:ofPieType val="$type"/><c:varyColors val="1"/><c:ser><c:idx val="0"/><c:order val="0"/>$extra""" +
            """${ChartFile.texts("cat", values.indices.map { "c$it" })}${ChartFile.numbers("val", values)}</c:ser>$settings</c:ofPieChart>""",
    ).plots.single()

    private fun split(values: List<Double?>, settings: String): Set<Int> = plot(values, settings).second!!.points

    private val ten = d(30, 5, 20, 3, 12, 8, 2, 10, 6, 4)

    @Test
    fun splitsByPositionValueAndPercent() {
        assertEquals(setOf(8, 9), split(ten, """<c:splitType val="pos"/><c:splitPos val="2"/>"""))
        assertEquals(setOf(1, 3, 6, 9), split(ten, """<c:splitType val="val"/><c:splitPos val="6"/>"""))
        val half = ten.map { it!! / 2 }
        assertEquals(setOf(1, 3, 6, 9), split(half, """<c:splitType val="percent"/><c:splitPos val="6"/>"""))
        val own = """<c:splitType val="cust"/><c:custSplit><c:secondPiePt val="0"/><c:secondPiePt val="4"/></c:custSplit>"""
        assertEquals(setOf(0, 4), split(ten, own))
        assertEquals("all but the first, when more are asked for than there are", (1..9).toSet(), split(ten, """<c:splitType val="pos"/><c:splitPos val="40"/>"""))
    }

    @Test
    fun splitsOnItsOwn() {
        assertEquals(setOf(6, 7, 8, 9), split(ten, """<c:splitType val="auto"/>"""))
        assertEquals(setOf(6, 7, 8), split(ten.take(9), ""))
        assertEquals(setOf(2), split(ten.take(3), ""))
    }

    @Test
    fun sizesGapsAndLines() {
        val lines = """<c:serLines><c:spPr><a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></c:spPr></c:serLines>"""
        val p = plot(ten, """<c:gapWidth val="200"/><c:splitType val="pos"/><c:splitPos val="3"/><c:secondPieSize val="50"/>$lines""", "bar")
        assertEquals(ChartType.PIE, p.type)
        val s: SecondPlot = p.second!!
        assertTrue(s.bar)
        assertEquals(listOf(50f, 200f, 1f), listOf(s.sizePct, s.gapWidthPct, s.lineWidthPt))
        assertEquals(0xFFFF0000.toInt(), s.lineColor)
        val plain = plot(ten, "").second!!
        assertFalse(plain.bar)
        assertEquals(75f, plain.sizePct)
        assertNull(plain.lineColor)
    }

    @Test
    fun restHasAColorOfItsOwn() {
        val red = """<c:dPt><c:idx val="10"/><c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></c:spPr></c:dPt>"""
        val p = plot(ten, "", extra = red)
        assertEquals(0xFFFF0000.toInt(), p.second!!.restColor)
        assertEquals("the slices keep theirs", plot(ten, "").series.single().pointColors, p.series.single().pointColors)
        assertEquals(10, p.series.single().pointColors!!.size)
    }

    @Test
    fun nothingToSplitIsAPlainPie() {
        assertNull(plot(ten, """<c:splitType val="val"/><c:splitPos val="1"/>""").second)
        assertNull(plot(d(5), "").second)
        assertNull(plot(emptyList(), "").second)
    }

    /** charts97.xls has a bar of pie; its record at that place says pie (1) or bar (2), then how it is split. */
    private fun workbook(name: String, vararg patch: Int): File {
        val bytes = File(javaClass.classLoader!!.getResource("charts97.xls")!!.toURI()).readBytes()
        val head = byteArrayOf(0x61, 0x10, 0x16, 0)
        val at = (0 until bytes.size - 4).single { i -> head.indices.all { bytes[i + it] == head[it] } }
        patch.forEachIndexed { i, b -> bytes[at + 4 + i] = b.toByte() }
        return File("build/office-writer").apply { mkdirs() }.resolve("charts97_$name.xls").apply { writeBytes(bytes) }
    }

    private fun second(f: File) = (OfficeReader.read(f) as Workbook).sheets.first { it.name == "Biểu đồ" }.charts[4].chart.plots.single().second!!
    private fun describe(s: SecondPlot) = listOf(s.bar, s.points, s.sizePct, s.gapWidthPct, s.lineColor, s.restColor)

    @Test
    fun oldWorkbooks() {
        val old = workbook("bar_of_pie")
        val s = second(old)
        assertEquals(listOf(true, setOf(2, 3), 60f, 120f), listOf(s.bar, s.points, s.sizePct, s.gapWidthPct))
        val pie = workbook("pie_of_pie", 1, 0, 0, 0, 1, 0)
        assertEquals(listOf(false, setOf(3)), second(pie).let { listOf(it.bar, it.points) })
        // The record after it links to nothing: in its place 5, for four points, bits for the first and third, and a record to skip.
        val custom = workbook("custom_pie", 1, 0, 3, 0, 0, 0, 0, 0, 60, 0, 120, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0x67, 0x10, 3, 0, 5, 0, 0x14, 0xFF, 0x1F, 3, 0)
        assertEquals(setOf(0, 2), second(custom).points)
        for (f in listOf(old, pie, custom)) {
            val copy = File(f.path + "x").also { OfficeWriter.convert(f, it) }
            assertEquals(describe(second(f)), describe(second(copy)))
        }
    }
}
