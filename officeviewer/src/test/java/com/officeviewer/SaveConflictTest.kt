package com.officeviewer

import com.officeviewer.internal.edit.FileStamp
import com.officeviewer.internal.edit.FileVersion
import com.officeviewer.ui.OfficeEditState
import com.officeviewer.ui.SaveResult
import kotlinx.coroutines.runBlocking
import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertTrue
import org.junit.Rule
import org.junit.Test
import org.junit.rules.TemporaryFolder
import java.io.File
import java.io.IOException

class SaveConflictTest {
    @get:Rule
    val tmp = TemporaryFolder()

    private fun digest(text: String) = FileVersion.digest(text.byteInputStream())

    private fun open(file: File): OfficeEditState {
        val opened = OfficeReader.readEditable(file, workDir = tmp.newFolder())
        return OfficeEditState().apply {
            attach(opened.session, file, null, file.name, true, tmp.root, version = opened.version)
        }
    }

    @Test
    fun sameTimeAndSizeIsTheSameFile() {
        val v = FileVersion(FileStamp(1000, 3), digest("abc"))
        assertFalse(v.isReplaced(FileStamp(1000, 3)) { error("not to be read") })
    }

    @Test
    fun newTimeCountsOnlyWithNewContent() {
        val v = FileVersion(FileStamp(1000, 3), digest("abc"))
        assertTrue(v.isReplaced(FileStamp(2000, 3)) { "abd".byteInputStream() })
        assertFalse(v.isReplaced(FileStamp(2000, 3)) { "abc".byteInputStream() })
        assertTrue(v.isReplaced(FileStamp(1000, 4)) { "abcd".byteInputStream() })
    }

    @Test
    fun withoutATimeTheContentDecides() {
        val v = FileVersion(FileStamp(null, 3), digest("abc"))
        assertTrue(v.isReplaced(FileStamp(null, 3)) { "xyz".byteInputStream() })
        assertFalse(v.isReplaced(FileStamp(null, 3)) { "abc".byteInputStream() })
        // Nor does a provider that says nothing hide a change.
        assertTrue(v.isReplaced(null) { "xyz".byteInputStream() })
        assertFalse(v.isReplaced(null) { "abc".byteInputStream() })
        assertTrue(FileVersion(null, digest("abc")).isReplaced(null) { "xyz".byteInputStream() })
        // Nothing says it changed, and it cannot be looked at.
        assertFalse(v.isReplaced(FileStamp(null, 3)) { throw IOException() })
    }

    @Test
    fun unreadableFileWithANewTimeIsReplaced() {
        assertTrue(FileVersion(FileStamp(1000, 3), digest("abc")).isReplaced(FileStamp(2000, 3)) { throw IOException() })
        assertTrue(FileVersion(FileStamp(1000, 3), null).isReplaced(FileStamp(2000, 3)) { null })
        assertFalse(FileVersion(FileStamp(1000, 3), digest("abc")).isReplaced(null) { null })
    }

    @Test
    fun savingOverAChangedFileIsAConflict() = runBlocking {
        val f = tmp.newFile("a.csv").apply { writeText("a,b\n") }
        val s = open(f)
        s.setCell(0, 0, 0, "x")
        f.writeText("người khác\n")
        f.setLastModified(f.lastModified() + 5000)
        assertEquals(SaveResult.Conflict, s.saveTo(f, tmp.root))
        assertEquals("người khác\n", f.readText())
        assertTrue(s.isDirty)
        assertEquals(1, tmp.root.listFiles()!!.count { it.isFile })

        // A copy goes elsewhere without asking, and is what is saved to from then on.
        val copy = File(tmp.root, "b.csv")
        assertEquals(SaveResult.Saved, s.saveTo(copy, tmp.root))
        assertEquals("người khác\n", f.readText())
        assertTrue(copy.readText().startsWith("x,b"))
        s.setCell(0, 0, 0, "y")
        assertEquals(SaveResult.Saved, s.saveTo(copy, tmp.root))
    }

    @Test
    fun overwritingAfterAConflict() = runBlocking {
        val f = tmp.newFile("a.csv").apply { writeText("a,b\n") }
        val s = open(f)
        s.setCell(0, 0, 0, "x")
        f.writeText("khác hẳn\n")
        assertEquals(SaveResult.Conflict, s.saveTo(f, tmp.root))
        assertEquals(SaveResult.Saved, s.saveTo(f, tmp.root, overwrite = true))
        assertFalse(s.isDirty)
        // Its own saves are no conflict.
        s.setCell(0, 0, 0, "y")
        assertEquals(SaveResult.Saved, s.saveTo(f, tmp.root))
        assertTrue(f.readText().startsWith("y,b"))
        // Someone else's after that one is.
        f.writeText("lần nữa, dài hơn\n")
        s.setCell(0, 0, 0, "z")
        assertEquals(SaveResult.Conflict, s.saveTo(f, tmp.root))
    }
}
