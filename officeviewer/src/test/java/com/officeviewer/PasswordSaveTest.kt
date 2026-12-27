package com.officeviewer

import com.officeviewer.OfficeReadException.Reason
import com.officeviewer.internal.crypto.AgileDecryptor
import com.officeviewer.internal.crypto.AgileEncryptor
import com.officeviewer.internal.crypto.Base64
import com.officeviewer.internal.edit.WordEditSession
import com.officeviewer.internal.ole.CompoundFile
import com.officeviewer.internal.ole.CompoundFileWriter
import com.officeviewer.internal.ole.CompoundFileWriter.Storage
import com.officeviewer.internal.ole.CompoundFileWriter.Stream
import com.officeviewer.model.OfficeDocument
import com.officeviewer.model.Presentation
import com.officeviewer.model.ShapeElement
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
import org.junit.Assert.assertNotEquals
import org.junit.Assert.assertNotNull
import org.junit.Assert.assertNull
import org.junit.Assert.assertTrue
import org.junit.Assert.fail
import org.junit.Rule
import org.junit.Test
import org.junit.rules.TemporaryFolder
import java.io.File
import kotlin.random.Random

/** Saving DOCX, XLSX and PPTX files with a password. The files made are kept in build/password-save. */
class PasswordSaveTest {
    @get:Rule
    val tmp = TemporaryFolder()

    private val out = File("build/password-save").apply { mkdirs() }
    private val password = "Test@1234"

    private fun resource(name: String): File = File(javaClass.classLoader!!.getResource(name)!!.toURI())

    private fun reasonOf(action: () -> Unit): Reason {
        try {
            action()
        } catch (e: OfficeReadException) {
            return e.reason
        }
        fail("Expected OfficeReadException")
        throw AssertionError()
    }

    private fun open(file: File, password: String?): OfficeEditState {
        val opened = OfficeReader.readEditable(file, password, workDir = tmp.root)
        return OfficeEditState().apply {
            attach(opened.session, file, null, file.name, true, tmp.root, password = opened.password)
        }
    }

    private fun edit(state: OfficeEditState, text: String) {
        val done = when (val doc = state.document) {
            is WordDocument -> state.setParagraphText(doc.blocks.filterIsInstance<WordParagraph>().first { it.source != null }.source!!, text) != null
            is Workbook -> state.setCell(0, 0, 0, text)
            is Presentation -> state.setSlideText(0, doc.slides[0].elements.filterIsInstance<ShapeElement>().first { it.text != null }.source!!, -1, -1, text)
            else -> false
        }
        assertTrue(done)
    }

    private fun textOf(doc: OfficeDocument): String = when (doc) {
        is WordDocument -> doc.blocks.filterIsInstance<WordParagraph>().flatMap { it.inlines }.filterIsInstance<WordInline.Text>().joinToString("") { it.text }
        is Workbook -> doc.sheets[0].cell(0, 0)?.text.orEmpty()
        is Presentation -> doc.slides[0].elements.filterIsInstance<ShapeElement>().flatMap { it.text?.paragraphs.orEmpty() }.flatMap { it.runs }.joinToString("") { it.text }
    }

    private fun save(state: OfficeEditState, name: String): File = runBlocking {
        val file = File(out, name)
        assertEquals(SaveResult.Saved, state.saveTo(file))
        file
    }

    // ------------------------------------------------------------------ documents

    @Test
    fun protectedFilesStayProtected() {
        for (ext in listOf("docx", "xlsx", "pptx")) {
            val state = open(resource("password_protected.$ext"), password)
            assertTrue(state.isEditable && state.hasPassword && state.canSetPassword && !state.isDirty)
            edit(state, "Đã sửa")
            val saved = save(state, "kept.$ext")
            assertFalse(state.isDirty)
            assertTrue(CompoundFile(saved.readBytes()).has("EncryptedPackage"))
            assertEquals(Reason.PASSWORD_PROTECTED, reasonOf { OfficeReader.read(saved) })
            assertEquals(Reason.WRONG_PASSWORD, reasonOf { OfficeReader.read(saved, "test@1234") })
            assertTrue("Đã sửa" in textOf(OfficeReader.read(saved, password)))

            // A second save, and opening what was saved to edit it again.
            edit(state, "Lần hai")
            save(state, "kept.$ext")
            state.detach()
            val again = open(saved, password)
            assertTrue(again.hasPassword && "Lần hai" in textOf(again.document!!))
            again.detach()
            assertEquals("no readable copies are left behind", emptyList<String>(), tmp.root.list()!!.toList())
        }
    }

    @Test
    fun passwordCanBeChangedRemovedAndSet() {
        val state = open(resource("password_protected.xlsx"), password)
        assertTrue(state.setPassword("Mật khẩu mới 🔑"))
        assertTrue(state.isDirty)
        val changed = save(state, "changed.xlsx")
        assertFalse(state.isDirty)
        assertEquals(Reason.WRONG_PASSWORD, reasonOf { OfficeReader.read(changed, password) })
        assertNotNull(OfficeReader.read(changed, "Mật khẩu mới 🔑"))

        // Back to the saved one is no change.
        state.setPassword("khác")
        state.setPassword("Mật khẩu mới 🔑")
        assertFalse(state.isDirty)

        assertTrue(state.setPassword(null))
        assertTrue(state.isDirty && !state.hasPassword)
        val removed = save(state, "removed.xlsx")
        assertEquals('P'.code.toByte(), removed.readBytes()[0])
        assertNotNull(OfficeReader.read(removed))
        state.detach()

        val plain = open(resource("mau_word.docx"), null)
        assertFalse(plain.hasPassword)
        assertTrue(plain.setPassword("abc"))
        val set = save(plain, "set.docx")
        assertEquals(Reason.PASSWORD_PROTECTED, reasonOf { OfficeReader.read(set) })
        assertEquals(textOf(OfficeReader.read(resource("mau_word.docx"))), textOf(OfficeReader.read(set, "abc")))
        assertFalse(plain.setPassword("x".repeat(256)))
        assertTrue(plain.setPassword("x".repeat(255)))
        plain.detach()
        assertFalse(plain.hasPassword)
    }

    @Test
    fun csvHasNoPassword() {
        val csv = tmp.newFile("a.csv").apply { writeText("a,b\n1,2\n") }
        val state = open(csv, null)
        assertFalse(state.canSetPassword)
        assertFalse(state.setPassword("abc"))
        assertFalse(state.isDirty)
        state.detach()
    }

    @Test
    fun copyOfAnOldFileKeepsItsPassword() {
        val opened = OfficeReader.convertEditable(resource("password_protected.doc"), password, tmp.root)
        assertEquals(password, opened.password)
        val state = OfficeEditState().apply { attach(opened.session, null, null, opened.fileName, false, tmp.root, password = opened.password) }
        val saved = save(state, "from-doc.docx")
        state.detach()
        assertEquals(Reason.PASSWORD_PROTECTED, reasonOf { OfficeReader.read(saved) })
        assertTrue("Tài liệu Word 97" in textOf(OfficeReader.read(saved, password)))
        val plain = OfficeReader.convertEditable(resource("mau_word97.doc"), null, tmp.root)
        assertEquals(null, plain.password)
        (plain.session as WordEditSession).close()
    }

    // ------------------------------------------------------------------ encryption

    private fun encrypted(data: ByteArray, password: String = "p"): CompoundFile {
        val zip = tmp.newFile().apply { writeBytes(data) }
        val target = tmp.newFile()
        AgileEncryptor.encrypt(zip, target, password, tmp.root)
        assertEquals(0L, target.length() % 512)
        return CompoundFile(target.readBytes())
    }

    private fun decrypt(cf: CompoundFile, password: String = "p", pkg: ByteArray = cf.stream("EncryptedPackage")!!, info: ByteArray = cf.stream("EncryptionInfo")!!) =
        AgileDecryptor.decrypt(info, pkg, password)

    @Test
    fun allSizesComeBack() {
        // Around a block, a segment, the mini stream limit, and over 109 FAT sectors (about 7 MB).
        for (n in listOf(0, 1, 15, 16, 17, 4079, 4080, 4087, 4088, 4095, 4096, 4097, 8192, 70_000, 9_000_001)) {
            val data = Random(n).nextBytes(n)
            val cf = encrypted(data)
            assertEquals(8 + (n + 15) / 16 * 16, cf.stream("EncryptedPackage")!!.size)
            assertArrayEquals("$n bytes", data, decrypt(cf))
        }
    }

    @Test
    fun changesToTheFileAreNoticed() {
        val cf = encrypted(Random(1).nextBytes(10_000))
        val pkg = cf.stream("EncryptedPackage")!!
        for (at in listOf(8, 5000, pkg.size - 1)) {
            val bad = pkg.copyOf().also { it[at] = (it[at].toInt() xor 1).toByte() }
            assertEquals(Reason.DAMAGED, reasonOf { decrypt(cf, pkg = bad) })
        }
        // The size, and segments left out.
        assertEquals(Reason.DAMAGED, reasonOf { decrypt(cf, pkg = pkg.copyOf().also { it[0] = 1 }) })
        assertEquals(Reason.DAMAGED, reasonOf { decrypt(cf, pkg = pkg.copyOf(pkg.size - 16)) })
        assertEquals(Reason.WRONG_PASSWORD, reasonOf { decrypt(cf, "P") })
    }

    @Test
    fun nothingIsReusedBetweenSaves() {
        val data = ByteArray(5000)
        val a = encrypted(data)
        val b = encrypted(data)
        val salts = listOf(a, b).flatMap { cf -> Regex("""saltValue="([^"]+)"""").findAll(cf.stream("EncryptionInfo")!!.decodeToString()).map { it.groupValues[1] } }
        assertEquals(4, salts.toSet().size)
        assertNotEquals(a.stream("EncryptedPackage")!!.toList(), b.stream("EncryptedPackage")!!.toList())
        // Equal segments do not look equal.
        val pkg = encrypted(ByteArray(8192)).stream("EncryptedPackage")!!
        assertNotEquals(pkg.copyOfRange(8, 4104).toList(), pkg.copyOfRange(4104, 8200).toList())
    }

    @Test
    fun base64() {
        for ((plain, text) in listOf("" to "", "f" to "Zg==", "fo" to "Zm8=", "foo" to "Zm9v", "foob" to "Zm9vYg==")) {
            assertEquals(text, Base64.encode(plain.toByteArray()))
        }
        val all = ByteArray(256) { it.toByte() }
        assertArrayEquals(all, Base64.decode(Base64.encode(all)))
    }

    // ------------------------------------------------------------------ compound files

    @Test
    fun compoundFilesHoldStreamsOfAllSizes() {
        val sizes = listOf(0, 1, 63, 64, 65, 511, 512, 513, 4095, 4096, 4097, 20_000, 9_000_000)
        val data = sizes.associate { "s$it" to Random(it).nextBytes(it) }
        val file = File(out, "streams.ole")
        CompoundFileWriter.write(file, listOf(Storage("inner", data.map { (n, b) -> Stream("in$n", b) })) + data.map { (n, b) -> Stream(n, b) })
        val cf = CompoundFile(file.readBytes())
        for ((n, b) in data) {
            assertArrayEquals(n, b, cf.stream(n))
            assertArrayEquals(n, b, cf.root!!.storage("inner")!!.stream("in$n"))
            assertNull(n, cf.stream("in$n"))
        }
        try {
            CompoundFileWriter.write(tmp.newFile(), listOf(Stream("a", ByteArray(1)), Stream("A", ByteArray(1))))
            fail()
        } catch (_: IllegalArgumentException) {
        }
    }
}
