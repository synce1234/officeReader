package com.officeviewer

import com.officeviewer.OfficeReadException.Reason
import com.officeviewer.model.PictureElement
import com.officeviewer.model.Presentation
import com.officeviewer.model.ShapeElement
import com.officeviewer.model.Workbook
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.ui.OfficeErrorText
import com.officeviewer.ui.VietnameseOfficeStrings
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
        assertEquals("Sai mật khẩu", OfficeErrorText.describe(e, VietnameseOfficeStrings()).title)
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

    @Test
    fun opensLegacyDocWithPassword() {
        assertEquals(Reason.PASSWORD_PROTECTED, readError(resource("password_protected.doc"), null).reason)
        assertEquals(Reason.WRONG_PASSWORD, readError(resource("password_protected.doc"), "sai").reason)
        val doc = OfficeReader.read(resource("password_protected.doc"), password) as WordDocument
        val text = doc.blocks.filterIsInstance<WordParagraph>()
            .flatMap { it.inlines.filterIsInstance<WordInline.Text>() }
            .joinToString("") { it.text }
        assertEquals("Tài liệu Word 97 có mật khẩu.", text)
    }

    @Test
    fun opensLegacyXlsWithPassword() {
        assertEquals(Reason.PASSWORD_PROTECTED, readError(resource("password_protected.xls"), null).reason)
        assertEquals(Reason.WRONG_PASSWORD, readError(resource("password_protected.xls"), "sai").reason)
        val wb = OfficeReader.read(resource("password_protected.xls"), password) as Workbook
        assertEquals("BaoCao", wb.sheets.single().name)
        assertEquals("Doanh thu", wb.sheets.single().cell(0, 0)?.text)
        assertEquals("9900", wb.sheets.single().cell(0, 1)?.text)
    }

    @Test
    fun opensLegacyPptWithPassword() {
        assertEquals(Reason.PASSWORD_PROTECTED, readError(resource("password_protected.ppt"), "").reason)
        assertEquals(Reason.WRONG_PASSWORD, readError(resource("password_protected.ppt"), "sai").reason)
        val pres = OfficeReader.read(resource("password_protected.ppt"), password) as Presentation
        assertEquals(1, pres.slides.size)
        val text = pres.slides.single().elements.filterIsInstance<ShapeElement>()
            .mapNotNull { it.text }
            .flatMap { it.paragraphs }
            .flatMap { it.runs }
            .joinToString("") { it.text }
        assertTrue(text, "Slide có mật khẩu" in text)
        val pic = pres.slides.single().elements.filterIsInstance<PictureElement>().single()
        assertEquals("png", pic.image.format)
        assertEquals(0x89.toByte(), pic.image.bytes[0])
        assertEquals('P'.code.toByte(), pic.image.bytes[1])
        assertEquals('N'.code.toByte(), pic.image.bytes[2])
        assertEquals('G'.code.toByte(), pic.image.bytes[3])
    }
}
