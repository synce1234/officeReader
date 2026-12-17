package com.officeviewer

import com.officeviewer.model.Workbook
import org.junit.Assert.assertEquals
import org.junit.Assert.assertTrue
import org.junit.Rule
import org.junit.Test
import org.junit.rules.TemporaryFolder
import java.io.File

class FreezePanesTest {
    @get:Rule
    val tmp = TemporaryFolder()

    private fun resource(name: String) = File(javaClass.classLoader!!.getResource(name)!!.toURI())

    @Test
    fun xlsx() {
        val book = OfficeReader.read(resource("freeze_panes.xlsx")) as Workbook
        val byName = book.sheets.associateBy { it.name }
        // Frozen at C3: two rows and two columns.
        assertEquals(2, byName.getValue("Bảng").frozenRows)
        assertEquals(2, byName.getValue("Bảng").frozenCols)
        // Frozen at A2: the top row only.
        assertEquals(1, byName.getValue("Hàng").frozenRows)
        assertEquals(0, byName.getValue("Hàng").frozenCols)
        // A split that is not frozen scrolls on both sides, as does a sheet without panes.
        for (name in listOf("Chia", "Không")) {
            assertEquals(0, byName.getValue(name).frozenRows)
            assertEquals(0, byName.getValue(name).frozenCols)
        }
    }

    @Test
    fun xls() {
        // Excel 97 stores frozen panes as a flag in WINDOW2 and the pane sizes in a PANE record.
        // Turn the first sheet's 18-byte WINDOW2 into a 4-byte one plus a PANE of 10, the same 22 bytes.
        val bytes = resource("mau_excel97.xls").readBytes()
        val at = (0 until bytes.size - 4).first {
            bytes[it] == 0x3E.toByte() && bytes[it + 1] == 0x02.toByte() && bytes[it + 2] == 0x12.toByte() && bytes[it + 3] == 0.toByte()
        }
        val flags = (bytes[at + 4].toInt() and 0xFF) or ((bytes[at + 5].toInt() and 0xFF) shl 8) or 0x0008
        val patch = byteArrayOf(
            0x3E, 0x02, 0x04, 0x00, flags.toByte(), (flags shr 8).toByte(), 0, 0,
            0x41, 0x00, 0x0A, 0x00, 1, 0, 2, 0, 2, 0, 1, 0, 0, 0,
        )
        patch.copyInto(bytes, at)
        val file = File(tmp.root, "frozen.xls").apply { writeBytes(bytes) }
        val book = OfficeReader.read(file) as Workbook
        assertEquals(2, book.sheets[0].frozenRows)
        assertEquals(1, book.sheets[0].frozenCols)
        assertTrue(book.sheets.drop(1).all { it.frozenRows == 0 && it.frozenCols == 0 })
        // The file as saved has none.
        val plain = OfficeReader.read(resource("mau_excel97.xls")) as Workbook
        assertTrue(plain.sheets.all { it.frozenRows == 0 && it.frozenCols == 0 })
    }
}
