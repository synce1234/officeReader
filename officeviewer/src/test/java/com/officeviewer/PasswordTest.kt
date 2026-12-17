package com.officeviewer

import com.officeviewer.OfficeReadException.Reason
import com.officeviewer.model.Presentation
import com.officeviewer.model.Workbook
import com.officeviewer.model.WordDocument
import com.officeviewer.ui.OfficeErrorText
import org.junit.Assert.assertEquals
import org.junit.Assert.assertTrue
import org.junit.Assert.fail
import org.junit.Test
import java.io.File

/** The password test files use Agile encryption (AES-256, SHA-512), the Office 2010+ default. */
class PasswordTest {
    private val password = "Test@1234"

    private fun resource(name: String): File = File(javaClass.classLoader!!.getResource(name)!!.toURI())

    private fun readError(f: File, password: String?): OfficeReadException {
        try {
            OfficeReader.read(f, password)
        } catch (e: OfficeReadException) {
            return e
        }
        fail("Expected OfficeReadException for ${f.name}")
        throw AssertionError()
    }

    @Test
    fun opensDocxWithPassword() {
        val doc = OfficeReader.read(resource("password_protected.docx"), password)
        assertTrue(doc is WordDocument)
        assertTrue((doc as WordDocument).blocks.isNotEmpty())
    }

    @Test
    fun opensXlsxWithPassword() {
        val doc = OfficeReader.read(resource("password_protected.xlsx"), password)
        assertTrue(doc is Workbook)
        assertTrue((doc as Workbook).sheets.isNotEmpty())
    }

    @Test
    fun opensPptxWithPassword() {
        val doc = OfficeReader.read(resource("password_protected.pptx"), password)
        assertTrue(doc is Presentation)
        assertTrue((doc as Presentation).slides.isNotEmpty())
    }

    @Test
    fun wrongPassword() {
        val e = readError(resource("password_protected.docx"), "sai-mat-khau")
        assertEquals(Reason.WRONG_PASSWORD, e.reason)
        assertEquals("Sai mật khẩu", OfficeErrorText.describe(e).title)
    }

    @Test
    fun noPasswordAsksForOne() {
        assertEquals(Reason.PASSWORD_PROTECTED, readError(resource("password_protected.xlsx"), null).reason)
        assertEquals(Reason.PASSWORD_PROTECTED, readError(resource("password_protected.pptx"), "").reason)
    }

    @Test
    fun passwordIsIgnoredForNormalFiles() {
        assertTrue(OfficeReader.read(resource("mau_word.docx"), "anything") is WordDocument)
    }
}
