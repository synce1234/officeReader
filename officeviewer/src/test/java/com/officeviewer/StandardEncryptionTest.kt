package com.officeviewer

import com.officeviewer.OfficeReadException.Reason
import com.officeviewer.internal.crypto.StandardDecryptor
import com.officeviewer.internal.ole.CompoundFile
import com.officeviewer.model.Presentation
import com.officeviewer.model.Workbook
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.ui.OfficeEditState
import com.officeviewer.ui.SaveResult
import kotlinx.coroutines.runBlocking
import org.junit.Assert.assertArrayEquals
import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertTrue
import org.junit.Assert.fail
import org.junit.Rule
import org.junit.Test
import org.junit.rules.TemporaryFolder
import java.io.File

/** Files locked the way Office 2007 does it, made by LibreOffice and Apache POI (see THIRD_PARTY.md). */
class StandardEncryptionTest {
    @get:Rule
    val tmp = TemporaryFolder()

    private val docx = "standard_libreoffice.docx" to "Password1234_"
    private val xlsx = "standard_aes192.xlsx" to "Mật khẩu 🔑"
    private val pptx = "standard_aes256.pptx" to "Test@1234"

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

    private fun textOf(doc: WordDocument) =
        doc.blocks.filterIsInstance<WordParagraph>().flatMap { it.inlines }.filterIsInstance<WordInline.Text>().joinToString("") { it.text }

    @Test
    fun opensWithPassword() {
        assertEquals("lorem ipsum", textOf(OfficeReader.read(resource(docx.first), docx.second) as WordDocument))
        assertEquals("Month", (OfficeReader.read(resource(xlsx.first), xlsx.second) as Workbook).sheets[0].cell(0, 0)?.text)
        assertEquals(3, (OfficeReader.read(resource(pptx.first), pptx.second) as Presentation).slides.size)
    }

    @Test
    fun decryptsEveryByte() {
        for ((locked, plain) in listOf(xlsx to "chart_column.xlsx", pptx to "notes.pptx")) {
            val cf = CompoundFile(resource(locked.first).readBytes())
            val zip = StandardDecryptor.decrypt(cf.stream("EncryptionInfo")!!, cf.stream("EncryptedPackage")!!, locked.second)
            assertArrayEquals(resource(plain).readBytes(), zip)
        }
    }

    @Test
    fun wrongOrMissingPassword() {
        for ((name, password) in listOf(docx, xlsx, pptx)) {
            assertEquals(Reason.PASSWORD_PROTECTED, reasonOf { OfficeReader.read(resource(name)) })
            assertEquals(Reason.PASSWORD_PROTECTED, reasonOf { OfficeReader.read(resource(name), "") })
            assertEquals(Reason.WRONG_PASSWORD, reasonOf { OfficeReader.read(resource(name), password + "x") })
        }
    }

    /** Excel opens files with its default password without asking for one. */
    @Test
    fun defaultPasswordIsNotAskedFor() {
        val file = resource("standard_default_password.xlsx")
        assertEquals("Month", (OfficeReader.read(file) as Workbook).sheets[0].cell(0, 0)?.text)
        val opened = OfficeReader.readEditable(file, null, workDir = tmp.root)
        assertEquals(null, opened.password)
        opened.session?.close()
    }

    @Test
    fun editedFilesAreSavedWithAgileEncryption() {
        for ((name, password) in listOf(docx, xlsx, pptx)) {
            val opened = OfficeReader.readEditable(resource(name), password, workDir = tmp.root)
            val state = OfficeEditState(enabled = true)
            state.attach(opened.session, null, null, name, true, tmp.root, password = opened.password)
            assertTrue(state.isEditable && state.hasPassword)
            when (val doc = state.document) {
                is WordDocument -> state.setParagraphText(doc.blocks.filterIsInstance<WordParagraph>().first().source!!, "Đã sửa")
                is Workbook -> state.setCell(0, 0, 0, "Đã sửa")
                else -> state.setSlideNotes(0, "Đã sửa")
            }
            assertTrue(name, state.isDirty)
            val saved = File(tmp.newFolder(), name)
            assertEquals(SaveResult.Saved, runBlocking { state.saveTo(saved) })
            state.detach()

            assertFalse(StandardDecryptor.handles(CompoundFile(saved.readBytes()).stream("EncryptionInfo")!!))
            assertEquals(Reason.WRONG_PASSWORD, reasonOf { OfficeReader.read(saved, "khác") })
            val text = when (val doc = OfficeReader.read(saved, password)) {
                is WordDocument -> textOf(doc)
                is Workbook -> doc.sheets[0].cell(0, 0)?.text
                is Presentation -> doc.slides[0].notes!!.paragraphs.joinToString("") { p -> p.runs.joinToString("") { it.text } }
            }
            assertEquals(name, "Đã sửa", text)
        }
    }

    @Test
    fun otherKindsAndDamage() {
        val cf = CompoundFile(resource(docx.first).readBytes())
        val info = cf.stream("EncryptionInfo")!!
        val pkg = cf.stream("EncryptedPackage")!!
        fun reason(info: ByteArray, pkg: ByteArray) = reasonOf { StandardDecryptor.decrypt(info, pkg, docx.second) }
        fun changed(at: Int, vararg v: Int) = info.copyOf().also { for (i in v.indices) it[at + i] = v[i].toByte() }

        assertEquals("RC4", Reason.ENCRYPTION_UNSUPPORTED, reason(changed(20, 0x01, 0x68), pkg))
        assertEquals("another hash", Reason.ENCRYPTION_UNSUPPORTED, reason(changed(24, 0x0C, 0x80), pkg))
        assertEquals("an external provider", Reason.ENCRYPTION_UNSUPPORTED, reason(changed(12, 0x30), pkg))
        assertEquals("key size", Reason.DAMAGED, reason(changed(28, 0x07), pkg))
        assertEquals("header size", Reason.DAMAGED, reason(changed(8, 0xFF, 0xFF, 0xFF, 0x7F), pkg))
        assertEquals("size of the package", Reason.DAMAGED, reason(info, pkg.copyOf(pkg.size - 32)))
        for (n in listOf(8, 12, 40, 60, info.size - 1)) assertEquals("cut at $n", Reason.DAMAGED, reason(info.copyOf(n), pkg))
        for (n in listOf(0, 7, 8, 100)) assertEquals("package cut at $n", Reason.DAMAGED, reason(info, pkg.copyOf(n)))

        // Some programs pad to other than whole blocks.
        val zip = StandardDecryptor.decrypt(info, pkg, docx.second)
        assertArrayEquals(zip, StandardDecryptor.decrypt(info, pkg + ByteArray(8), docx.second))
    }
}
