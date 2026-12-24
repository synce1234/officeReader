package com.officeviewer

import androidx.compose.ui.text.AnnotatedString
import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.docx.DocxEditSession
import com.officeviewer.internal.docx.DocxParser
import com.officeviewer.internal.edit.XmlDom
import com.officeviewer.model.ChangeKind
import com.officeviewer.model.WordBlock
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.WordTable
import com.officeviewer.ui.OfficeEditState
import com.officeviewer.ui.SaveResult
import com.officeviewer.ui.word.WordEditor
import com.officeviewer.ui.word.markChange
import kotlinx.coroutines.runBlocking
import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertNotNull
import org.junit.Assert.assertNull
import org.junit.Assert.assertTrue
import org.junit.Rule
import org.junit.Test
import org.junit.rules.TemporaryFolder
import java.io.File
import java.util.zip.ZipEntry
import java.util.zip.ZipFile
import java.util.zip.ZipOutputStream
import kotlin.random.Random

class DocxTrackChangesTest {
    @get:Rule
    val tmp = TemporaryFolder()

    /** A minimal DOCX whose body is [body]. */
    private fun docx(body: String): File {
        val out = File.createTempFile("made_", ".docx", tmp.root)
        ZipOutputStream(out.outputStream()).use { z ->
            fun put(name: String, text: String) {
                z.putNextEntry(ZipEntry(name))
                z.write(text.toByteArray())
                z.closeEntry()
            }
            put(
                "[Content_Types].xml",
                """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>""",
            )
            put(
                "_rels/.rels",
                """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>""",
            )
            put(
                "word/document.xml",
                """<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>$body</w:body></w:document>""",
            )
        }
        return out
    }

    private fun openState(file: File): OfficeEditState {
        val baseline = File.createTempFile("docx_base_", ".docx", tmp.root)
        file.copyTo(baseline, overwrite = true)
        return OfficeEditState(enabled = true).apply {
            attach(DocxEditSession(baseline), file = file, uri = null, fileName = file.name, overwriteAllowed = true, appCacheDir = tmp.root)
        }
    }

    private fun save(state: OfficeEditState): File {
        val out = File.createTempFile("out_", ".docx", tmp.root)
        assertEquals(SaveResult.Saved, runBlocking { state.saveTo(out, tmp.root) })
        return out
    }

    private fun parts(file: File): Map<String, ByteArray> = ZipFile(file).use { z ->
        z.entries().asSequence().filter { !it.isDirectory }.associate { it.name to z.getInputStream(it).readBytes() }
    }

    /** The body's XML in the state's present form, without namespace declarations. */
    private fun body(state: OfficeEditState): String = parts(save(state))["word/document.xml"]!!.toString(Charsets.UTF_8)
        .substringAfter("<w:body>").substringBefore("</w:body>")

    private fun reopen(file: File): WordDocument = OpcPackage(file).use { pkg -> DocxParser(pkg, pkg.mainPart()!!).parse() }

    private fun paragraphs(blocks: List<WordBlock>): List<WordParagraph> = blocks.flatMap { b ->
        when (b) {
            is WordParagraph -> listOf(b)
            is WordTable -> b.rows.flatMap { r -> r.cells.flatMap { paragraphs(it.blocks) } }
        }
    }

    private val OfficeEditState.doc get() = document as WordDocument
    private fun OfficeEditState.ids(): List<Int> = paragraphs(doc.blocks).mapNotNull { it.source }.distinct()
    private fun OfficeEditState.texts(): List<String?> = ids().map { paragraphText(it) }
    private fun WordParagraph.plain() = inlines.filterIsInstance<WordInline.Text>().joinToString("") { it.text }
    private fun OfficeEditState.find(text: String): Int = paragraphs(doc.blocks).first { text in it.plain() }.source!!

    private fun run(text: String, rPr: String = "") =
        "<w:r>${if (rPr.isEmpty()) "" else "<w:rPr>$rPr</w:rPr>"}<w:t xml:space=\"preserve\">$text</w:t></w:r>"

    private fun p(vararg runs: String) = "<w:p>${runs.joinToString("")}</w:p>"

    private fun ins(id: Int, by: String, content: String) = """<w:ins w:id="$id" w:author="$by" w:date="2026-01-02T03:04:05Z">$content</w:ins>"""

    private fun del(id: Int, by: String, text: String) =
        """<w:del w:id="$id" w:author="$by" w:date="2026-01-02T03:04:05Z"><w:r><w:delText xml:space="preserve">$text</w:delText></w:r></w:del>"""

    private fun tracked(body: String, author: String = "An") = openState(docx(body)).apply {
        commentAuthor = author
        trackChanges = true
    }

    /** [xml] with ids and dates left out, to compare. */
    private fun plainXml(xml: String) = xml.replace(Regex(" w:(id|date)=\"[^\"]*\""), "")

    private fun changeIds(xml: String) = Regex("<w:(?:ins|del) [^>]*w:id=\"(\\d+)\"|<w:(?:ins|del) w:id=\"(\\d+)\"").findAll(xml).map { it.groupValues[1] + it.groupValues[2] }.toList()

    @Test
    fun typedTextIsAnInsertion() {
        val s = tracked(p(run("Xin bạn", "<w:b/>")))
        s.setParagraphText(s.ids()[0], "Xin chào bạn")
        val xml = body(s)
        assertEquals(
            """<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Xin </w:t></w:r><w:ins w:author="An"><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">chào </w:t></w:r></w:ins><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">bạn</w:t></w:r></w:p>""",
            plainXml(xml),
        )
        assertTrue(xml, Regex("w:date=\"\\d{4}-\\d\\d-\\d\\dT\\d\\d:\\d\\d:\\d\\dZ\"").containsMatchIn(xml))
        val c = s.changes.single()
        assertEquals(ChangeKind.INSERTED, c.kind)
        assertEquals("An", c.author)
        assertEquals("chào ", c.text)
    }

    @Test
    fun deletedTextStaysAsDelText() {
        val s = tracked(p(run("Một hai ba")))
        s.setParagraphText(s.ids()[0], "Một ba")
        assertEquals(
            """<w:p><w:r><w:t xml:space="preserve">Một </w:t></w:r><w:del w:author="An"><w:r><w:delText xml:space="preserve">hai </w:delText></w:r></w:del><w:r><w:t xml:space="preserve">ba</w:t></w:r></w:p>""",
            plainXml(body(s)),
        )
        assertEquals("Một ba", s.paragraphText(s.ids()[0]))
        assertEquals("Một hai ba", paragraphs(s.doc.blocks)[0].plain())
        assertEquals("hai ", s.changes.single { it.kind == ChangeKind.DELETED }.text)
    }

    @Test
    fun ownInsertionIsJustRemovedAndOthersIsMarked() {
        val body = p(run("a "), ins(1, "An", run("của An ")), ins(2, "Bình", run("của Bình ")), run("z"))
        val s = tracked(body)
        s.setParagraphText(s.ids()[0], "a z")
        assertEquals(
            """<w:p><w:r><w:t xml:space="preserve">a </w:t></w:r><w:ins w:author="Bình"><w:del w:author="An"><w:r><w:delText xml:space="preserve">của Bình </w:delText></w:r></w:del></w:ins><w:r><w:t xml:space="preserve">z</w:t></w:r></w:p>""",
            plainXml(body(s)),
        )
    }

    @Test
    fun typingWithinAnothersInsertionSplitsIt() {
        val s = tracked(p(ins(7, "Bình", run("đầu cuối"))))
        s.setParagraphText(s.ids()[0], "đầu giữa cuối")
        val xml = body(s)
        assertEquals(listOf("Bình", "An", "Bình"), s.changes.map { it.author })
        assertEquals(changeIds(xml).size, changeIds(xml).toSet().size)
        assertEquals(3, changeIds(xml).size)
    }

    @Test
    fun typingOnGrowsOneInsertion() {
        val s = tracked(p(run("a")))
        for (t in listOf("ab", "abc", "abcd")) s.setParagraphText(s.ids()[0], t)
        assertEquals("bcd", s.changes.single().text)
        s.setParagraphText(s.ids()[0], "a")
        assertEquals(emptyList<Any>(), s.changes)
    }

    @Test
    fun idsAreUniqueInAllOfTheDocument() {
        val s = tracked("""<w:p><w:bookmarkStart w:id="41" w:name="A"/>${run("một")}<w:bookmarkEnd w:id="41"/></w:p>""" + p(run("hai"), del(40, "Bình", "x")))
        for (id in s.ids()) s.setParagraphText(id, s.paragraphText(id) + " thêm")
        val ids = changeIds(body(s))
        assertEquals(3, ids.size)
        assertEquals(3, (ids + "41").toSet().size - 1)
    }

    @Test
    fun enterMarksTheLineEndAsAdded() {
        val s = tracked(p(run("Trước sau")))
        s.setParagraphText(s.ids()[0], "Trước\n sau")
        assertEquals(listOf("Trước", " sau"), s.texts())
        val c = s.changes.single()
        assertTrue(c.isLineEnd)
        assertTrue(body(s).startsWith("<w:p><w:pPr><w:rPr><w:ins "))
        assertTrue(s.resolveChanges(listOf(c), accept = false))
        assertEquals(listOf<String?>("Trước sau"), s.texts())
        assertFalse("w:ins" in body(s))
        s.undo()
        assertTrue(s.resolveChanges(s.changes, accept = true))
        assertEquals(listOf<String?>("Trước", " sau"), s.texts())
        assertFalse("w:ins" in body(s))
    }

    @Test
    fun joiningParagraphsMarksTheLineEndAsDeleted() {
        val s = tracked(p(run("một")) + p(run("hai")))
        assertNotNull(s.mergeWithPrevious(s.ids()[1]))
        assertEquals(listOf<String?>("một", "hai"), s.texts())
        assertEquals(ChangeKind.DELETED, s.changes.single().kind)
        s.resolveChanges(s.changes, accept = true)
        assertEquals(listOf<String?>("mộthai"), s.texts())
        s.undo()
        s.resolveChanges(s.changes, accept = false)
        assertEquals(listOf<String?>("một", "hai"), s.texts())
        assertFalse("w:del" in body(s))
    }

    @Test
    fun deletedParagraphGoesOnlyWhenAccepted() {
        val s = tracked(p(run("một")) + p(run("hai")) + p(run("ba")))
        assertNotNull(s.deleteParagraph(s.ids()[1]))
        assertEquals(listOf<String?>("một", "", "ba"), s.texts())
        s.resolveChanges(s.changes, accept = true)
        assertEquals(listOf<String?>("một", "ba"), s.texts())
        s.undo()
        s.resolveChanges(s.changes, accept = false)
        assertEquals(listOf<String?>("một", "hai", "ba"), s.texts())
    }

    @Test
    fun acceptAndRejectOneByOneWithUndo() {
        val s = openState(docx(p(run("a "), ins(1, "Bình", run("mới ")), del(2, "Bình", "cũ "), run("z"))))
        assertEquals(listOf("mới ", "cũ "), s.changes.map { it.text })
        val before = body(s)
        assertTrue(s.resolveChanges(listOf(s.changes[0]), accept = false))
        assertEquals("a z", s.texts()[0])
        assertEquals("cũ ", s.changes.single().text)
        assertTrue(s.resolveChanges(s.changes, accept = false))
        assertEquals("a cũ z", s.texts()[0])
        assertFalse("delText" in body(s))
        assertTrue(s.undo())
        assertTrue(s.undo())
        assertEquals(before, body(s))
        assertTrue(s.redo())
        assertEquals("a z", s.texts()[0])
        assertFalse(s.resolveChanges(emptyList(), accept = true))
    }

    @Test
    fun readsChangesOfAFile() {
        val doc = reopen(docx(p(run("a"), ins(1, "Bình", run("b")), del(2, "Chi", "c"))))
        assertEquals(listOf(ChangeKind.INSERTED to "b", ChangeKind.DELETED to "c"), doc.changes.map { it.kind to it.text })
        assertEquals(listOf(null, ChangeKind.INSERTED, ChangeKind.DELETED), paragraphs(doc.blocks)[0].inlines.map { (it as WordInline.Text).props.change?.kind })
        assertEquals("2026-01-02T03:04:05Z", doc.changes[0].date)
    }

    @Test
    fun withoutTrackingNothingIsMarked() {
        val s = openState(docx(p(run("một hai"))))
        assertFalse(s.trackChanges)
        s.setParagraphText(s.ids()[0], "một ba")
        assertFalse(Regex("<w:(ins|del) ").containsMatchIn(body(s)))
    }

    @Test
    fun caretSkipsDeletedText() {
        val doc = reopen(docx(p(run("ab"), del(2, "Chi", "xyz"), run("cd"))))
        val shown = AnnotatedString.Builder().apply {
            for (i in paragraphs(doc.blocks)[0].inlines) {
                val t = i as WordInline.Text
                val at = length
                append(t.text)
                t.props.change?.let { markChange(at, it) }
            }
        }.toAnnotatedString()
        assertEquals("abxyzcd", shown.text)
        assertEquals("abcd" to 3, WordEditor.kept(shown, 6))
        assertEquals("abcd" to 2, WordEditor.kept(shown, 4))
    }

    /** Whatever is typed: accepting all gives the text as typed, rejecting all the text there was. */
    @Test
    fun randomEditsCanBeAcceptedOrRejected() {
        val words = listOf("một", "hai ", " ba", "bốn", "n", " ", "\n", "ă")
        repeat(300) { seed ->
            val r = Random(seed)
            val body = (1..3).joinToString("") { n -> p(run("đoạn $n "), run("đậm", "<w:b/>"), run(" hết câu")) }
            val s = tracked(body)
            val original = s.texts()
            repeat(1 + r.nextInt(6)) {
                s.commentAuthor = "An"
                val ids = s.ids()
                val id = ids[r.nextInt(ids.size)]
                val t = s.paragraphText(id)!!
                when (r.nextInt(8)) {
                    0 -> s.mergeWithPrevious(id)
                    1 -> s.deleteParagraph(id)
                    else -> {
                        val from = r.nextInt(t.length + 1)
                        val to = (from + r.nextInt(6)).coerceAtMost(t.length)
                        val now = t.substring(0, from) + (if (r.nextInt(3) > 0) words[r.nextInt(words.size)] else "") + t.substring(to)
                        val done = s.setParagraphText(id, now)
                        if (done != null) assertEquals("seed $seed", now, done.paragraphs.joinToString("\n") { s.paragraphText(it)!! })
                    }
                }
            }
            val xml = body(s)
            XmlDom.parse("""<x xmlns:w="w">$xml</x>""".toByteArray())
            assertEquals("seed $seed", changeIds(xml).size, changeIds(xml).toSet().size)
            if (s.changes.isEmpty()) return@repeat
            assertTrue("seed $seed", s.resolveChanges(s.changes, accept = false))
            assertEquals("seed $seed", original, s.texts())
            assertFalse("seed $seed", Regex("<w:(ins|del) |delText").containsMatchIn(body(s)))
            s.undo()
            assertEquals("seed $seed", xml, body(s))
            // What is left is the text as typed, joined where a line end was deleted.
            val joined = s.changes.filter { it.isLineEnd && it.kind == ChangeKind.DELETED }.map { it.paragraph }.toSet()
            val ids = s.ids()
            val typed = ids.withIndex().joinToString("") { (i, id) -> s.paragraphText(id)!! + if (id in joined || i == ids.size - 1) "" else "\n" }
            assertTrue("seed $seed", s.resolveChanges(s.changes, accept = true))
            assertFalse("seed $seed", Regex("<w:(ins|del) |delText").containsMatchIn(body(s)))
            assertEquals("seed $seed", emptyList<Any>(), s.changes)
            assertEquals("seed $seed", typed, s.texts().joinToString("\n"))
        }
    }
}
