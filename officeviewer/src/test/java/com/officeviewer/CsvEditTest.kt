package com.officeviewer

import com.officeviewer.internal.csv.CsvEditSession
import com.officeviewer.internal.edit.EditCommand
import com.officeviewer.internal.edit.SafeFileSaver
import com.officeviewer.internal.edit.UndoStack
import com.officeviewer.model.CellKind
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.Workbook
import com.officeviewer.ui.OfficeEditState
import com.officeviewer.ui.SaveResult
import kotlinx.coroutines.runBlocking
import org.junit.Assert.assertArrayEquals
import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertNotNull
import org.junit.Assert.assertNull
import org.junit.Assert.assertTrue
import org.junit.Rule
import org.junit.Test
import org.junit.rules.TemporaryFolder
import java.io.File
import java.io.IOException
import java.nio.charset.Charset

class CsvEditTest {
    @get:Rule
    val tmp = TemporaryFolder()

    private fun writeFile(name: String, bytes: ByteArray): File = File(tmp.root, name).apply { writeBytes(bytes) }

    private fun openState(file: File): OfficeEditState {
        val opened = OfficeReader.readEditable(file)
        assertNotNull("Expected editable session for ${file.name}", opened.session)
        return OfficeEditState(enabled = true).apply {
            attach(opened.session, file = file, uri = null, fileName = file.name, overwriteAllowed = file.canWrite(), appCacheDir = tmp.root)
        }
    }

    @Test
    fun undoStackDirtyAndBranching() {
        val stack = UndoStack(maxDepth = 5)
        var value = 0
        fun set(next: Int) {
            val prev = value
            value = next
            stack.push(object : EditCommand {
                override fun undo() { value = prev }
                override fun redo() { value = next }
            })
        }

        assertFalse(stack.isDirty)
        assertFalse(stack.canUndo)
        assertFalse(stack.canRedo)

        set(1)
        set(2)
        assertTrue(stack.isDirty)
        assertEquals(2, value)

        assertTrue(stack.undo())
        assertEquals(1, value)
        assertTrue(stack.isDirty)

        assertTrue(stack.undo())
        assertEquals(0, value)
        // Back at initial save point -> clean again.
        assertFalse(stack.isDirty)

        assertTrue(stack.redo())
        assertEquals(1, value)
        stack.markSaved()
        assertFalse(stack.isDirty)

        // Undo past save mark, then branch with a new edit -> old save mark is unreachable.
        assertTrue(stack.undo())
        assertTrue(stack.isDirty)
        set(99)
        assertEquals(99, value)
        assertFalse(stack.canRedo)
        assertTrue(stack.isDirty)
    }

    @Test
    fun editCellsRecalculateFormulasAndUndoRedo() = runBlocking {
        val f = writeFile(
            "sales.csv",
            "Mã,Tên,SL,Giá,Thành tiền\n00123,Bút bi,2,5000,=C2*D2\n00456,Vở,3,10000,=C3*D3\n,Tổng,,,=SUM(E2:E3)\n".toByteArray(),
        )
        val state = openState(f)
        assertTrue(state.isEditable)
        assertEquals(OfficeFormat.CSV, state.format)
        assertFalse(state.isDirty)

        // Raw values preserve leading zeros and formulas.
        assertEquals("00123", state.rawCell(0, 1, 0))
        assertEquals("=C2*D2", state.rawCell(0, 1, 4))
        assertEquals("=SUM(E2:E3)", state.rawCell(0, 3, 4))
        assertEquals("40000", (state.document as Workbook).sheets[0].cell(3, 4)?.text)

        // Edit quantity in C2: 2 -> 10 => E2 becomes 50000, E4 becomes 80000.
        assertTrue(state.setCell(0, 1, 2, "10"))
        assertTrue(state.isDirty)
        assertTrue(state.canUndo)
        var s = (state.document as Workbook).sheets[0]
        assertEquals("10", s.cell(1, 2)?.text)
        assertEquals("50000", s.cell(1, 4)?.text)
        assertEquals("80000", s.cell(3, 4)?.text)

        // Add a new formula outside original columns (col 5, row 1).
        assertTrue(state.setCell(0, 1, 5, "=E2+100"))
        s = (state.document as Workbook).sheets[0]
        assertEquals("50100", s.cell(1, 5)?.text)
        assertEquals("=E2+100", state.rawCell(0, 1, 5))

        // Undo twice returns cleanly to original state and clears isDirty.
        assertTrue(state.undo())
        assertTrue(state.undo())
        s = (state.document as Workbook).sheets[0]
        assertEquals("2", s.cell(1, 2)?.text)
        assertEquals("10000", s.cell(1, 4)?.text)
        assertEquals("40000", s.cell(3, 4)?.text)
        assertNull(s.cell(1, 5))
        assertFalse(state.isDirty)

        // Redo brings both edits back, then save and reopen.
        assertTrue(state.redo())
        assertTrue(state.redo())
        assertEquals(SaveResult.Saved, state.saveTo(f))
        assertFalse(state.isDirty)

        val reopened = OfficeReader.read(f) as Workbook
        val rs = reopened.sheets[0]
        assertEquals("00123", rs.cell(1, 0)?.text)
        assertEquals("10", rs.cell(1, 2)?.text)
        assertEquals("50000", rs.cell(1, 4)?.text)
        assertEquals("80000", rs.cell(3, 4)?.text)
        assertEquals("50100", rs.cell(1, 5)?.text)
    }

    @Test
    fun roundTripPreservesSepDirectiveCrlfAndDecimalComma() = runBlocking {
        val raw = "sep=;\r\nMặt hàng;Giá\r\nGạo;10,5\r\nĐường;2,5\r\nTổng;=SUM(B2:B3)\r\n"
        val f = writeFile("euro.csv", raw.toByteArray(Charsets.UTF_8))
        val state = openState(f)
        assertEquals("13", (state.document as Workbook).sheets[0].cell(3, 1)?.text)

        assertTrue(state.setCell(0, 1, 1, "12,5"))
        assertEquals("15", (state.document as Workbook).sheets[0].cell(3, 1)?.text)
        assertEquals(SaveResult.Saved, state.saveTo(f))

        val savedText = f.readText(Charsets.UTF_8)
        assertTrue(savedText.startsWith("sep=;\r\n"))
        assertTrue(savedText.endsWith("\r\n"))
        assertTrue(savedText.contains("Gạo;12,5\r\n"))
        assertTrue(savedText.contains("Tổng;=SUM(B2:B3)\r\n"))

        val reopened = (OfficeReader.read(f) as Workbook).sheets[0]
        assertEquals("12,5", reopened.cell(1, 1)?.text)
        assertEquals("15", reopened.cell(3, 1)?.text)
    }

    @Test
    fun roundTripPreservesBomUtf16AndTsv() = runBlocking {
        // UTF-8 with BOM
        val utf8Bom = byteArrayOf(0xEF.toByte(), 0xBB.toByte(), 0xBF.toByte())
        val fBom = writeFile("bom.csv", utf8Bom + "Họ tên,Ghi chú\nAn,OK".toByteArray(Charsets.UTF_8))
        val sBom = openState(fBom)
        assertTrue(sBom.setCell(0, 1, 1, "Có dấu, \"ngoặc\""))
        assertEquals(SaveResult.Saved, sBom.saveTo(fBom))
        val outBom = fBom.readBytes()
        assertArrayEquals(utf8Bom, outBom.copyOf(3))
        val reopenedBom = (OfficeReader.read(fBom) as Workbook).sheets[0]
        assertEquals("Có dấu, \"ngoặc\"", reopenedBom.cell(1, 1)?.text)

        // UTF-16LE with BOM, TSV
        val u16Bom = byteArrayOf(0xFF.toByte(), 0xFE.toByte())
        val f16 = writeFile("u16.tsv", u16Bom + "Tên\tSố\r\nBình\t25\r\n".toByteArray(Charsets.UTF_16LE))
        val s16 = openState(f16)
        assertEquals(OfficeFormat.TSV, s16.format)
        assertTrue(s16.setCell(0, 1, 0, "Chiến"))
        assertEquals(SaveResult.Saved, s16.saveTo(f16))
        val out16 = f16.readBytes()
        assertArrayEquals(u16Bom, out16.copyOf(2))
        val reopened16 = OfficeReader.read(f16) as Workbook
        assertEquals(OfficeFormat.TSV, reopened16.format)
        assertEquals("Chiến", reopened16.sheets[0].cell(1, 0)?.text)
        assertEquals("25", reopened16.sheets[0].cell(1, 1)?.text)
    }

    @Test
    fun windows1258PreservedForVietnameseAndUpgradedForUnicode() = runBlocking {
        val win1258 = try {
            Charset.forName("windows-1258")
        } catch (_: Exception) {
            return@runBlocking
        }
        // "Tiếng Việt;Số\nMột;1\n" in Windows-1258
        val initial = CsvEditSession.toWindows1258("Tiếng Việt;Số\nMột;1\n").toByteArray(win1258)
        val f = writeFile("legacy_vn.csv", initial)

        // Editing with Vietnamese text keeps Windows-1258 encoding.
        val s1 = openState(f)
        assertTrue(s1.setCell(0, 1, 0, "Đơn hàng mới"))
        assertEquals(SaveResult.Saved, s1.saveTo(f))
        val bytes1 = f.readBytes()
        // Verify it stayed Windows-1258 (not valid UTF-8 because of 0xD0/0xF4/0xEC bytes).
        assertEquals("Đơn hàng mới", (OfficeReader.read(f) as Workbook).sheets[0].cell(1, 0)?.text)
        assertEquals(win1258, (OfficeReader.readEditable(f).session as CsvEditSession).meta.charset)

        // Adding a non-Windows-1258 character (emoji / Japanese) upgrades safely to UTF-8.
        val s2 = openState(f)
        assertTrue(s2.setCell(0, 1, 0, "Xong ✅ 東京"))
        assertEquals(SaveResult.Saved, s2.saveTo(f))
        assertEquals(Charsets.UTF_8, (OfficeReader.readEditable(f).session as CsvEditSession).meta.charset)
        assertEquals("Xong ✅ 東京", (OfficeReader.read(f) as Workbook).sheets[0].cell(1, 0)?.text)
        assertTrue(bytes1.isNotEmpty())
    }

    @Test
    fun safeFileSaverStagesTruncatesAndProtectsOriginalOnError() {
        val target = writeFile("data.csv", "A,B,C\n1234567890,1234567890,1234567890\n".toByteArray())
        val originalBytes = target.readBytes()

        // Failure while staging leaves original file completely untouched.
        val failRes = SafeFileSaver.saveToFile(target, tmp.root) { staged ->
            staged.writeText("partial")
            throw IOException("disk full")
        }
        assertTrue(failRes is SaveResult.Failed)
        assertArrayEquals(originalBytes, target.readBytes())

        // Writing shorter content truncates cleanly with zero trailing garbage bytes.
        val okRes = SafeFileSaver.saveToFile(target, tmp.root) { staged ->
            staged.writeText("A,B\n1,2\n")
        }
        assertEquals(SaveResult.Saved, okRes)
        assertEquals("A,B\n1,2\n", target.readText())

        // Read-only file yields NeedsSaveAs.
        target.setReadOnly()
        try {
            val roRes = SafeFileSaver.saveToFile(target, tmp.root) { staged -> staged.writeText("x") }
            assertEquals(SaveResult.NeedsSaveAs, roRes)
        } finally {
            target.setWritable(true)
        }
    }

    @Test
    fun beforeSaveHookFlushesPendingDraftAndDetachCleansWorkingFile() = runBlocking {
        val f = writeFile("draft.csv", "A,B\n1,2\n".toByteArray())
        val working = writeFile("work_copy.tmp", "tmp".toByteArray())
        val parsed = com.officeviewer.internal.csv.CsvParser(f, "draft", null, null).parseEditable()
        val session = CsvEditSession(parsed.workbook.sheets.single(), parsed.meta, parsed.rawOverrides, workingFile = working)
        val state = OfficeEditState(enabled = true)
        state.attach(session, file = f, uri = null, fileName = f.name, overwriteAllowed = true, appCacheDir = tmp.root)

        state.beforeSaveHook = { state.setCell(0, 1, 1, "99") }
        assertEquals(SaveResult.Saved, state.saveTo(f))
        assertEquals("99", (OfficeReader.read(f) as Workbook).sheets[0].cell(1, 1)?.text)

        assertTrue(working.exists())
        state.detach()
        assertFalse(working.exists())
        assertFalse(state.isEditable)
    }

    @Test
    fun rfc4180QuotesEdgeCasesAndClearAllCells() = runBlocking {
        val f = writeFile("edge.csv", "a,b\n1,2".toByteArray())
        val state = openState(f)
        // Editing A1 to "sep=;" must be quoted so reopening doesn't treat it as a separator directive.
        assertTrue(state.setCell(0, 0, 0, "sep=;"))
        assertTrue(state.setCell(0, 1, 0, "Line 1\nLine 2"))
        assertTrue(state.setCell(0, 1, 1, "true"))
        assertEquals(SaveResult.Saved, state.saveTo(f))

        val reopened = (OfficeReader.read(f) as Workbook).sheets[0]
        assertEquals("sep=;", reopened.cell(0, 0)?.text)
        assertEquals("Line 1\nLine 2", reopened.cell(1, 0)?.text)
        assertTrue(reopened.cell(1, 0)!!.style.wrap)
        assertEquals(CellKind.BOOLEAN, reopened.cell(1, 1)?.kind)
        assertEquals("TRUE", reopened.cell(1, 1)?.text)
    }
}
