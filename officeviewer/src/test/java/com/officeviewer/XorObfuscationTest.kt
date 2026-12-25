package com.officeviewer

import com.officeviewer.OfficeReadException.Reason
import com.officeviewer.internal.crypto.XorObfuscation
import com.officeviewer.model.Workbook
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import org.junit.Assert.assertEquals
import org.junit.Assert.assertNull
import org.junit.Assert.assertTrue
import org.junit.Assert.fail
import org.junit.Rule
import org.junit.Test
import org.junit.rules.TemporaryFolder
import java.io.File

/** DOC and XLS files locked with the XOR method of Office 95, made with Apache POI (see THIRD_PARTY.md). */
class XorObfuscationTest {
    @get:Rule
    val tmp = TemporaryFolder()

    private fun resource(name: String): File = File(javaClass.classLoader!!.getResource(name)!!.toURI())

    private fun reasonOf(block: () -> Unit): Reason {
        try {
            block()
        } catch (e: OfficeReadException) {
            return e.reason
        }
        fail("Expected OfficeReadException")
        throw AssertionError()
    }

    private fun textOf(name: String, password: String? = null) =
        (OfficeReader.read(resource(name), password) as WordDocument).blocks.filterIsInstance<WordParagraph>()
            .joinToString("\n") { p -> p.inlines.filterIsInstance<WordInline.Text>().joinToString("") { it.text } }

    private fun column(book: Workbook) = (0..2).map { book.sheets[0].cell(it, 0)?.text }

    @Test
    fun opensDoc() {
        val text = textOf("mau_word97.doc")
        assertTrue(text.length > 50)
        assertEquals(text, textOf("xor_word97.doc", "myhovercraftisf"))
        assertEquals("only 15 characters count", text, textOf("xor_word97.doc", "myhovercraftisfullofeels"))
    }

    /** Word may have turned the password into the code page of Windows; worked out by hand from the tables of MS-OFFCRYPTO. */
    @Test
    fun passwordInACodePage() {
        XorObfuscation.open(key = 0x6E50, verifier = 0xCF0C, "đơn")
        assertEquals(Reason.WRONG_PASSWORD, reasonOf { XorObfuscation.open(key = 0x6E50, verifier = 0xCF0C, "đon") })
        assertEquals(Reason.WRONG_PASSWORD, reasonOf { XorObfuscation.open(key = 0x6E50, verifier = 0xCF0C, "密码") })
    }

    @Test
    fun opensXls() {
        assertEquals(listOf("1", "2", "3"), column(OfficeReader.read(resource("xor_abc.xls"), "abc") as Workbook))
    }

    @Test
    fun wrongOrMissingPassword() {
        for (name in listOf("xor_word97.doc", "xor_abc.xls")) {
            assertEquals(Reason.PASSWORD_PROTECTED, reasonOf { OfficeReader.read(resource(name)) })
            assertEquals(Reason.PASSWORD_PROTECTED, reasonOf { OfficeReader.read(resource(name), "") })
            assertEquals(Reason.WRONG_PASSWORD, reasonOf { OfficeReader.read(resource(name), "abd") })
        }
        // An XLS file with RC4 and a password of its own still asks for it.
        assertEquals(Reason.PASSWORD_PROTECTED, reasonOf { OfficeReader.read(resource("password_protected.xls")) })
    }

    /** Excel opens files with its default password without asking for one. */
    @Test
    fun defaultPasswordIsNotAskedFor() {
        assertEquals(listOf("1", "2", "3"), column(OfficeReader.read(resource("xor_default_password.xls")) as Workbook))
        assertEquals("RC4", column(OfficeReader.read(resource("rc4_default_password.xls")) as Workbook)[0])
        val opened = OfficeReader.convertEditable(resource("xor_default_password.xls"), null, tmp.root)
        assertNull(opened.password)
        opened.session?.close()
    }

    @Test
    fun convertsToTheNewFormats() {
        val doc = OfficeReader.convertEditable(resource("xor_word97.doc"), "myhovercraftisf", tmp.root)
        val paragraphs = (doc.document as WordDocument).blocks.filterIsInstance<WordParagraph>()
        assertEquals(
            textOf("mau_word97.doc"),
            paragraphs.joinToString("\n") { p -> p.inlines.filterIsInstance<WordInline.Text>().joinToString("") { it.text } },
        )
        assertEquals("myhovercraftisf", doc.password)
        val xls = OfficeReader.convertEditable(resource("xor_abc.xls"), "abc", tmp.root)
        assertEquals(listOf("1", "2", "3"), column(xls.document as Workbook))
        for (o in listOf(doc, xls)) {
            assertTrue(o.session != null)
            o.session!!.close()
        }
    }

    /** What Word 2003 stores for this password. */
    @Test
    fun knownVerifiers() {
        XorObfuscation.open(key = 0xCABE, verifier = 0xF705, "myhovercraftisfullofeels")
        assertEquals(Reason.WRONG_PASSWORD, reasonOf { XorObfuscation.open(key = 0xCABE, verifier = 0xF704, "myhovercraftisf") })
        assertEquals(Reason.WRONG_PASSWORD, reasonOf { XorObfuscation.open(key = 0xCABF, verifier = 0xF705, "myhovercraftisf") })
    }
}
