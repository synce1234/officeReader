package com.officeviewer

import com.officeviewer.model.Sheet
import com.officeviewer.model.Workbook
import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertNotNull
import org.junit.Assert.assertNull
import org.junit.Assert.assertTrue
import org.junit.Test
import java.io.File

/** conditional_formats.xlsx: rules on rows 2–11 of "Luật", data bars with negatives on "Âm". */
class ConditionalFormatTest {
    private val book by lazy {
        OfficeReader.read(File(javaClass.classLoader!!.getResource("conditional_formats.xlsx")!!.toURI())) as Workbook
    }
    private val rules: Sheet get() = book.sheets.first { it.name == "Luật" }
    private val bars: Sheet get() = book.sheets.first { it.name == "Âm" }

    /** Fill of a cell like "A2", without alpha; null when none. */
    private fun Sheet.fill(ref: String) = at(ref)?.style?.fill?.and(0xFFFFFF)
    private fun Sheet.font(ref: String) = at(ref)?.style?.color?.and(0xFFFFFF)
    private fun Sheet.at(ref: String) = cell(ref.drop(1).toInt() - 1, ref[0] - 'A')

    @Test
    fun comparisons() {
        val s = rules
        // 100: the first rule matches and stops the others, so no green fill.
        assertEquals(0x0000FF, s.font("A2"))
        assertNull(s.fill("A2"))
        // Above 80: green; 50 to 60 with both ends: yellow; below $J$1 (30): bold red; 70: nothing.
        for (r in listOf("A3", "A7", "A11")) assertEquals(r, 0xC6EFCE, s.fill(r))
        for (r in listOf("A4", "A8", "A9")) assertEquals(r, 0xFFEB9C, s.fill(r))
        for (r in listOf("A5", "A10")) {
            assertEquals(r, 0xFF0000, s.font(r))
            assertTrue(r, s.at(r)!!.style.bold)
        }
        assertNull(s.fill("A6"))
        assertEquals(s.font("A1"), s.font("A6")) // the sheet's own font color
        assertFalse(s.at("A6")!!.style.bold)
    }

    @Test
    fun text() {
        val s = rules
        // Contains "an", without case: An, Trang, Lan, Thanh. Trân has "ân", not "an".
        val bold = (2..11).filter { s.at("B$it")!!.style.bold }.map { s.at("B$it")!!.text }
        assertEquals(listOf("An", "Trang", "Lan", "Thanh"), bold)
        val italic = (2..11).filter { s.at("B$it")!!.style.italic }.map { s.at("B$it")!!.text }
        assertEquals(listOf("Trang", "Trân"), italic)
    }

    @Test
    fun rankAndAverage() {
        val s = rules
        val top = (2..11).filter { s.fill("C$it") == 0xF4B084 }.map { s.at("C$it")!!.text }
        assertEquals(listOf("1200", "1500", "1100"), top)
        val bottom = (2..11).filter { s.fill("C$it") == 0xD9D9D9 }.map { s.at("C$it")!!.text }
        assertEquals(listOf("300", "200"), bottom)
        // The average is 765.
        val above = (2..11).filter { s.at("C$it")!!.style.bold }.map { s.at("C$it")!!.text }
        assertEquals(listOf("1200", "800", "1500", "950", "1100"), above)
    }

    @Test
    fun formulas() {
        val s = rules
        // MOD(ROW(),2)=0 bands even rows; INDIRECT and another sheet cannot be evaluated: no red.
        for (r in 2..11) assertEquals("D$r", if (r % 2 == 0) 0xF2F2F2 else null, s.fill("D$r"))
        // $A2>90, relative to each row: rows with 100 and 95.
        assertEquals(listOf(2, 7), (2..11).filter { s.fill("I$it") == 0x9BC2E6 })
    }

    @Test
    fun duplicatesAndBlanks() {
        val s = rules
        val dup = (2..11).filter { s.fill("G$it") == 0xFFC7CE }.map { s.at("G$it")!!.text }
        assertEquals(listOf("X1", "X2", "x1", "X2"), dup)
        // Blank cells in H2:H6 are filled even though the file has no cell there.
        assertEquals(listOf(3, 5), (2..6).filter { s.fill("H$it") == 0xFFFF00 })
    }

    @Test
    fun colorScale() {
        val s = rules
        assertEquals(0xF8696B, s.fill("E2")) // the lowest
        assertEquals(0x63BE7B, s.fill("E11")) // the highest
        // 40 lies between the lowest and the median (45): from red toward yellow, near yellow.
        val c = s.fill("E6")!!
        assertTrue((c shr 16) >= 0xF8)
        assertTrue((c shr 8 and 0xFF) in 0xD0 until 0xEB)
    }

    @Test
    fun xls() {
        // conditional_formats97.xls: A = 10..100, B = 5, 50, 15, 60…, C = A, rules from Excel 97 records.
        val s = (OfficeReader.read(File(javaClass.classLoader!!.getResource("conditional_formats97.xls")!!.toURI())) as Workbook).sheets[0]
        // A above 50: red and bold; 20 to 30: yellow.
        assertEquals(listOf(6, 7, 8, 9, 10), (1..10).filter { s.fill("A$it") == 0xFF0000 })
        assertTrue((6..10).all { s.at("A$it")!!.style.bold })
        assertFalse(s.at("A5")!!.style.bold)
        assertEquals(listOf(2, 3), (1..10).filter { s.fill("A$it") == 0xFFFF00 })
        // B1>A1 for each row: green; MOD(ROW(),2)=0: italic; the rule with a defined name is skipped.
        assertEquals(listOf(2, 4, 6), (1..10).filter { s.fill("B$it") == 0x00FF00 })
        assertEquals(listOf(2, 4, 6, 8, 10), (1..10).filter { s.at("B$it")!!.style.italic })
        assertTrue((1..10).none { s.fill("B$it") == 0xFF0000 })
        // C1>=$A$5 with a relative (RefN) reference: rows 5 to 10.
        assertEquals((5..10).toList(), (1..10).filter { s.fill("C$it") == 0x0000FF })
    }

    @Test
    fun dataBars() {
        val s = rules
        // Excel 2007 bars: from 10% for the lowest to 90% for the highest.
        assertEquals(0.1f, s.at("F2")!!.bar!!.to, 1e-4f)
        assertEquals(0.9f, s.at("F11")!!.bar!!.to, 1e-4f)
        assertEquals(0.1f + 0.8f * 4 / 9, s.at("F6")!!.bar!!.to, 1e-4f) // 40 of 0..90
        assertNull(s.at("F2")!!.bar!!.axis)

        val b = bars
        // Excel 2010 bars with negatives: the axis sits at a third (−50 to 100), negatives are red.
        val pos = b.at("B8")!!.bar!! // 100
        assertEquals(1f / 3, pos.axis!!, 1e-4f)
        assertEquals(1f, pos.to, 1e-4f)
        assertEquals(0x638EC6, pos.color and 0xFFFFFF)
        assertFalse(pos.gradient)
        assertNotNull(pos.border)
        val neg = b.at("B2")!!.bar!! // −50
        assertEquals(0f, neg.to, 1e-4f)
        assertEquals(0xFF0000, neg.color and 0xFFFFFF)
        assertEquals(2f / 3, b.at("B6")!!.bar!!.to, 1e-4f) // 50
        // showValue="0": the bar alone.
        assertTrue(b.at("C2")!!.bar!!.hideValue)
        assertFalse(b.at("B2")!!.bar!!.hideValue)
    }
}
