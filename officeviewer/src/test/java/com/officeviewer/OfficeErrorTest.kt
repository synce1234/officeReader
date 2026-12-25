package com.officeviewer

import com.officeviewer.OfficeReadException.Reason
import com.officeviewer.ui.OfficeErrorText
import com.officeviewer.ui.VietnameseOfficeStrings
import org.junit.Assert.assertEquals
import org.junit.Assert.assertTrue
import org.junit.Assert.fail
import org.junit.Rule
import org.junit.Test
import org.junit.rules.TemporaryFolder
import java.io.File
import java.io.FileNotFoundException
import java.util.zip.ZipEntry
import java.util.zip.ZipOutputStream

class OfficeErrorTest {
    @get:Rule
    val tmp = TemporaryFolder()

    private fun resource(name: String): File = File(javaClass.classLoader!!.getResource(name)!!.toURI())

    private fun file(name: String, bytes: ByteArray): File = tmp.newFile(name).apply { writeBytes(bytes) }

    private fun zip(name: String, vararg entries: Pair<String, String>): File {
        val f = tmp.newFile(name)
        ZipOutputStream(f.outputStream()).use { z ->
            for ((path, text) in entries) {
                z.putNextEntry(ZipEntry(path))
                z.write(text.toByteArray())
                z.closeEntry()
            }
        }
        return f
    }

    private fun readError(f: File): OfficeReadException {
        try {
            OfficeReader.read(f)
        } catch (e: OfficeReadException) {
            return e
        }
        fail("Expected OfficeReadException for ${f.name}")
        throw AssertionError()
    }

    private val vietnamese = VietnameseOfficeStrings()

    @Test
    fun passwordProtected() {
        val e = readError(resource("password_protected.docx"))
        assertEquals(Reason.PASSWORD_PROTECTED, e.reason)
        assertEquals("Tệp có mật khẩu", OfficeErrorText.describe(e, vietnamese).title)
    }

    @Test
    fun pdfWithDocxExtension() {
        val e = readError(file("report.docx", "%PDF-1.7\n1 0 obj\n<<>>\nendobj\n".toByteArray()))
        assertEquals(Reason.NOT_OFFICE, e.reason)
        assertEquals("PDF", e.actualFormat)
        val text = OfficeErrorText.describe(e, vietnamese)
        assertEquals("Không phải tệp Office", text.title)
        assertTrue(text.detail, "PDF" in text.detail)
    }

    @Test
    fun otherFormatsAreNamed() {
        assertEquals("RTF", readError(file("a.doc", "{\\rtf1\\ansi hello}".toByteArray())).actualFormat)
        assertEquals("TXT", readError(file("b.doc", "Xin chào, đây là văn bản.".toByteArray())).actualFormat)
        val png = byteArrayOf(0x89.toByte(), 'P'.code.toByte(), 'N'.code.toByte(), 'G'.code.toByte(), 13, 10, 26, 10, 0, 0)
        assertEquals("PNG", readError(file("c.xls", png)).actualFormat)
        val odt = zip("d.docx", "mimetype" to "application/vnd.oasis.opendocument.text", "content.xml" to "<x/>")
        readError(odt).let {
            assertEquals(Reason.NOT_OFFICE, it.reason)
            assertEquals("ODT", it.actualFormat)
        }
        assertEquals("ZIP", readError(zip("e.xlsx", "hello.txt" to "hi")).actualFormat)
    }

    @Test
    fun damagedPackage() {
        val bytes = "PK\u0003\u0004".toByteArray() + ByteArray(200) { (it * 7).toByte() }
        val e = readError(file("broken.docx", bytes))
        assertEquals(Reason.DAMAGED, e.reason)
        assertEquals("Tệp bị hỏng", OfficeErrorText.describe(e, vietnamese).title)
    }

    @Test
    fun emptyFile() {
        val e = readError(file("empty.docx", ByteArray(0)))
        assertEquals(Reason.EMPTY, e.reason)
    }

    @Test
    fun missingFile() {
        val e = readError(File(tmp.root, "missing.docx"))
        assertEquals(Reason.CANNOT_OPEN, e.reason)
    }

    @Test
    fun everyReasonHasVietnameseText() {
        for (r in Reason.entries) {
            val text = OfficeErrorText.describe(OfficeReadException("x", reason = r), vietnamese)
            assertTrue(r.name, text.title.isNotBlank() && text.detail.isNotBlank())
            assertTrue(r.name, "The " !in text.detail && "file" !in text.detail)
        }
        val other = OfficeErrorText.describe(FileNotFoundException("/x"), vietnamese)
        assertEquals("Không đọc được tệp", other.title)
        assertEquals("Không mở được tệp", OfficeErrorText.describe(IllegalStateException("boom"), vietnamese).title)
    }
}
