package com.officeviewer

import androidx.compose.ui.text.AnnotatedString
import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.docx.DocxEditSession
import com.officeviewer.internal.docx.DocxParser
import com.officeviewer.internal.docx.DocxTextPatcher
import com.officeviewer.internal.edit.WordFormat
import com.officeviewer.internal.edit.WordList
import com.officeviewer.internal.edit.XmlDom
import com.officeviewer.model.ChangeKind
import com.officeviewer.model.WordBlock
import com.officeviewer.model.WordChange
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.WordTable
import com.officeviewer.ui.OfficeEditState
import com.officeviewer.ui.SaveResult
import com.officeviewer.ui.VietnameseOfficeStrings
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

    @Test
    fun acceptsAnInsertionAnotherAuthorDeleted() {
        val s = openState(docx(p(run("a"), ins(1, "Bình", """<w:del w:id="2" w:author="An"><w:r><w:delText>b</w:delText></w:r></w:del>"""))))
        assertEquals(2, s.changes.size)
        assertTrue(s.resolveChanges(s.changes, accept = true))
        assertEquals(p(run("a")), body(s))
    }

    @Test
    fun lineEndAddedByOneAndDeletedByAnotherKeepsBothChanges() {
        val s = tracked(p(run("một hai")))
        s.setParagraphText(s.ids()[0], "một\n hai")
        s.commentAuthor = "Bình"
        assertNotNull(s.mergeWithPrevious(s.ids()[1]))
        assertEquals(listOf("An" to ChangeKind.INSERTED, "Bình" to ChangeKind.DELETED), s.changes.map { it.author to it.kind })
        for (accept in listOf(true, false)) {
            s.resolveChanges(s.changes, accept)
            assertEquals(listOf<String?>("một hai"), s.texts())
            s.undo()
        }
    }

    @Test
    fun secondEnterKeepsTheFirstOnesMark() {
        val s = tracked(p(run("một hai", "<w:b/>")))
        s.setParagraphText(s.ids()[0], "một\n hai")
        s.setParagraphText(s.ids()[0], "một\n")
        assertEquals(2, s.changes.count { it.isLineEnd && it.kind == ChangeKind.INSERTED })
        s.resolveChanges(s.changes, accept = false)
        assertEquals(listOf<String?>("một hai"), s.texts())
    }

    // ------------------------------------------------------------------ formatting

    private fun rChange(id: Int, by: String, old: String) = """<w:rPrChange w:id="$id" w:author="$by" w:date="2026-01-02T03:04:05Z"><w:rPr>$old</w:rPr></w:rPrChange>"""

    private fun described(c: WordChange) = c.formats.joinToString(", ") { VietnameseOfficeStrings().formatDetail(it) }

    /** Each paragraph's properties, and its text by how it is formatted, however it is cut into runs. */
    private fun looks(state: OfficeEditState): String {
        val root = XmlDom.parse("""<x xmlns:w="${DocxTextPatcher.W_NS}">${body(state)}</x>""".toByteArray()).documentElement
        fun xml(e: org.w3c.dom.Element?): String = e?.let { x ->
            val attrs = (0 until x.attributes.length).map { x.attributes.item(it) }.filter { "xmlns" !in it.nodeName }.joinToString("") { " ${it.nodeName}=${it.nodeValue}" }
            "<${x.nodeName}$attrs>" + XmlDom.childElements(x).joinToString("") { xml(it) } + "</>"
        }.orEmpty()
        return XmlDom.childElements(root).joinToString("\n") { p ->
            val out = ArrayList<Pair<String, String>>()
            for (r in XmlDom.childElements(p, "r")) {
                val look = xml(XmlDom.firstChild(r, "rPr"))
                if (out.lastOrNull()?.first == look) out[out.size - 1] = look to out.last().second + r.textContent else out.add(look to r.textContent)
            }
            xml(XmlDom.firstChild(p, "pPr")) + out
        }
    }

    @Test
    fun formattingKeepsTheFirstLook() {
        val s = tracked(p(run("Một hai ba", "<w:i/>")))
        val id = s.ids()[0]
        s.formatText(id, 4, 7, WordFormat(bold = true))
        s.formatText(id, 4, 7, WordFormat(sizePt = 14f))
        assertEquals(
            """<w:p><w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">Một </w:t></w:r><w:r><w:rPr><w:b/><w:bCs/><w:i/><w:sz w:val="28"/><w:szCs w:val="28"/><w:rPrChange w:author="An"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t xml:space="preserve">hai</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve"> ba</w:t></w:r></w:p>""",
            plainXml(body(s)),
        )
        val c = s.changes.single()
        assertEquals(ChangeKind.FORMATTED, c.kind)
        assertEquals("An", c.author)
        assertNotNull(c.date)
        assertEquals("hai", c.text)
        assertEquals("đậm, cỡ 14", described(c))
        val before = body(s)
        s.resolveChanges(listOf(c), accept = false)
        assertFalse("PrChange" in body(s))
        assertEquals("[(<w:rPr><w:i></></>, Một hai ba)]", looks(s))
        s.undo()
        assertEquals(before, body(s))
        s.redo()
        assertEquals(emptyList<Any>(), s.changes)
        s.undo()
        s.resolveChanges(s.changes, accept = true)
        assertFalse("PrChange" in body(s))
        assertTrue("<w:b/><w:bCs/><w:i/><w:sz w:val=\"28\"/>" in body(s))
    }

    @Test
    fun goingBackToTheFirstLookLeavesNoChange() {
        val s = tracked(p(run("một hai", "<w:b/>")))
        val id = s.ids()[0]
        s.formatText(id, 0, 7, WordFormat(bold = false))
        assertEquals("bỏ đậm", described(s.changes.single()))
        s.formatText(id, 0, 7, WordFormat(bold = true))
        assertEquals(emptyList<Any>(), s.changes)
        assertEquals(p(run("một hai", "<w:b/>")), body(s))
    }

    @Test
    fun ownNewTextHasNoFormattingChange() {
        val s = tracked(p(run("a"), ins(7, "Bình", run("bb"))))
        val id = s.ids()[0]
        s.setParagraphText(id, "abb mới")
        s.formatText(id, 0, 7, WordFormat(bold = true))
        assertEquals(listOf("a", "bb"), s.changes.filter { it.kind == ChangeKind.FORMATTED }.map { it.text }.flatMap { if (it == "abb") listOf("a", "bb") else listOf(it) })
        // Typed after text with a change, it takes the look and not the change.
        val t = tracked(p(run("cũ")))
        t.formatText(t.ids()[0], 0, 2, WordFormat(italic = true))
        t.setParagraphText(t.ids()[0], "cũ thêm")
        assertEquals(1, Regex("<w:rPrChange ").findAll(body(t)).count())
        assertEquals("cũ", t.changes.first { it.kind == ChangeKind.FORMATTED }.text)
    }

    @Test
    fun anotherAuthorTakesTheChangeOverWithItsFirstLook() {
        val s = tracked(p(run("chữ", "<w:b/>" + rChange(3, "Bình", ""))))
        s.formatText(s.ids()[0], 0, 3, WordFormat(italic = true))
        assertEquals("An", s.changes.single().author)
        assertEquals("đậm, nghiêng", described(s.changes.single()))
        s.resolveChanges(s.changes, accept = false)
        assertEquals(p(run("chữ")), body(s))
    }

    @Test
    fun headingsAndListsAreTracked() {
        val body = """<w:p><w:pPr><w:jc w:val="center"/></w:pPr>${run("Tên", "<w:b/><w:sz w:val=\"40\"/>")}</w:p>""" + p(run("mục"))
        val s = tracked(body)
        val first = looks(s)
        s.setHeading(s.ids()[0], 1)
        val heading = s.changes.first()
        assertEquals("tiêu đề 1", described(heading))
        assertEquals("Tên", heading.text)
        assertTrue(body(s), Regex("""<w:pPr><w:pStyle [^>]*/><w:jc w:val="center"/><w:pPrChange [^>]*><w:pPr><w:jc w:val="center"/></w:pPr></w:pPrChange></w:pPr>""").containsMatchIn(body(s)))
        s.setList(s.ids()[1], WordList.BULLET)
        assertEquals("danh sách dấu đầu dòng", described(s.changes.last()))
        s.moveListLevel(s.ids()[1], 1)
        s.setList(s.ids()[1], WordList.NUMBER)
        assertEquals("danh sách đánh số", described(s.changes.last()))
        // One by one: the other one stays.
        s.resolveChanges(listOf(s.changes.last()), accept = false)
        assertNull(s.structure(s.ids()[1])!!.list)
        assertEquals(1, s.structure(s.ids()[0])!!.heading)
        s.resolveChanges(s.changes, accept = false)
        assertEquals(first, looks(s))
        s.undo()
        s.resolveChanges(s.changes, accept = true)
        assertEquals(1, s.structure(s.ids()[0])!!.heading)
        assertFalse("PrChange" in body(s))
    }

    @Test
    fun readsFormattingChangesOfAFile() {
        val bold = "<w:b/><w:sz w:val=\"28\"/>" + rChange(1, "Bình", "")
        val body = """<w:p><w:pPr><w:rPr>$bold</w:rPr></w:pPr>${run("một ", bold.replace("\"1\"", "\"2\""))}${run("hai", bold.replace("\"1\"", "\"3\""))}</w:p>""" +
            """<w:p><w:pPr><w:jc w:val="center"/><w:pPrChange w:id="4" w:author="Chi" w:date="2026-01-02T03:04:05Z"><w:pPr/></w:pPrChange></w:pPr>${run("giữa ")}${del(5, "Chi", "xoá")}</w:p>""" +
            p(run("đỏ", "<w:color w:val=\"FF0000\"/><w:lang w:val=\"vi-VN\"/>" + rChange(6, "Chi", ""))) + p(run("khác", "<w:lang w:val=\"vi-VN\"/>" + rChange(7, "Chi", "")))
        val doc = reopen(docx(body))
        assertEquals(listOf("đậm, cỡ 14", "căn giữa", "", "màu chữ", "định dạng khác"), doc.changes.map(::described))
        assertEquals(listOf("một hai", "giữa ", "xoá", "đỏ", "khác"), doc.changes.map { it.text })
        assertEquals(0xFFFF0000.toInt(), doc.changes[3].formats[0].color)
        assertEquals(listOf(ChangeKind.FORMATTED), paragraphs(doc.blocks)[0].inlines.flatMap { (it as WordInline.Text).props.formatChanges }.map { it.kind })

        // One change is all of its pieces, the mark's too.
        val s = openState(docx(body))
        s.resolveChanges(listOf(s.changes[0]), accept = false)
        assertTrue(body(s), body(s).startsWith(p(run("một "), run("hai"))))
        assertEquals(4, s.changes.size)
        s.resolveChanges(s.changes, accept = true)
        assertEquals(emptyList<Any>(), s.changes)
        assertFalse("Change" in body(s))
    }

    @Test
    fun formattingWithoutTrackingIsJustMade() {
        val s = openState(docx(p(run("một"))))
        s.formatText(s.ids()[0], 0, 3, WordFormat(bold = true))
        s.setHeading(s.ids()[0], 2)
        assertFalse("Change" in body(s))
    }

    /** Whatever is formatted, typed, split and joined: rejecting all gives back the formatting there was. */
    @Test
    fun randomFormattingCanBeRejected() {
        val starts = listOf(
            p(run("đoạn thường "), run("đậm", "<w:b/>"), run(" hết", "<w:i/><w:sz w:val=\"30\"/>")),
            """<w:p><w:pPr><w:pageBreakBefore/><w:jc w:val="right"/><w:rPr><w:i/></w:rPr></w:pPr>${run("toàn đậm", "<w:b/><w:bCs/><w:color w:val=\"00AA00\"/>")}</w:p>""",
            """<w:p><w:pPr><w:ind w:left="720"/></w:pPr></w:p>""",
            p(run("cỡ to", "<w:sz w:val=\"40\"/><w:szCs w:val=\"40\"/>")),
        )
        val formats = listOf(
            WordFormat(bold = true), WordFormat(bold = false), WordFormat(italic = true), WordFormat(underline = true), WordFormat(underline = false),
            WordFormat(color = 0xFFCC0000.toInt()), WordFormat(color = WordFormat.CLEAR_COLOR), WordFormat(sizePt = 14f), WordFormat(sizePt = 20f),
        )
        repeat(400) { seed ->
            val r = Random(seed)
            val s = tracked((0..r.nextInt(3)).joinToString("") { starts[r.nextInt(starts.size)] })
            val original = looks(s)
            val log = ArrayList<String>()
            repeat(1 + r.nextInt(10)) {
                s.commentAuthor = if (r.nextInt(5) == 0) "Bình" else "An"
                val id = s.ids().let { it[r.nextInt(it.size)] }
                val t = s.paragraphText(id)!!
                val from = r.nextInt(t.length + 1)
                val to = (from + r.nextInt(8)).coerceAtMost(t.length)
                val op = r.nextInt(14)
                log.add("$op $id $from $to")
                when (op) {
                    0 -> s.mergeWithPrevious(id)
                    1 -> s.deleteParagraph(id)
                    2, 3 -> s.setHeading(id, r.nextInt(4))
                    4 -> s.setList(id, listOf(WordList.BULLET, WordList.NUMBER, null)[r.nextInt(3)])
                    5 -> s.moveListLevel(id, if (r.nextBoolean()) 1 else -1)
                    6 -> s.setParagraphText(id, t.substring(0, from) + "\n" + t.substring(from))
                    7, 8 -> s.setParagraphText(id, t.substring(0, from) + listOf("mới", "", "x")[r.nextInt(3)] + t.substring(to))
                    else -> s.formatText(id, from, to, formats[r.nextInt(formats.size)])
                }
            }
            val xml = body(s)
            val ids = Regex("<w:(?:ins|del|rPrChange|pPrChange) [^>]*?w:id=\"(\\d+)\"").findAll(xml).map { it.groupValues[1] }.toList()
            assertEquals("seed $seed $log", ids.size, ids.toSet().size)
            assertFalse("seed $seed", Regex("<w:rPrChange [^>]*>(?:(?!</w:rPrChange>).)*<w:rPrChange ").containsMatchIn(xml))
            if (s.changes.isEmpty()) return@repeat assertEquals("seed $seed $log", original, looks(s))
            s.resolveChanges(s.changes, accept = false)
            assertEquals("seed $seed $log\n$xml\n", original, looks(s))
            assertFalse("seed $seed", "Change" in body(s))
            s.undo()
            assertEquals("seed $seed", xml, body(s))
            s.resolveChanges(s.changes, accept = true)
            assertEquals("seed $seed", emptyList<Any>(), s.changes)
            assertFalse("seed $seed", Regex("Change|<w:(ins|del) ").containsMatchIn(body(s)))
        }
    }
}
