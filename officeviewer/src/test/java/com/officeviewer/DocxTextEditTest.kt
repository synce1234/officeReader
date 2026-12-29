package com.officeviewer

import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.docx.DocxEditSession
import com.officeviewer.internal.docx.DocxParser
import com.officeviewer.internal.edit.XmlDom
import com.officeviewer.model.WordBlock
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.WordTable
import com.officeviewer.ui.OfficeEditState
import com.officeviewer.ui.SaveResult
import com.officeviewer.ui.word.WordEditor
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
import java.util.zip.ZipEntry
import java.util.zip.ZipFile
import java.util.zip.ZipOutputStream
import kotlin.random.Random

class DocxTextEditTest {
    @get:Rule
    val tmp = TemporaryFolder()

    private fun resource(name: String): File {
        val url = javaClass.classLoader!!.getResource(name) ?: error("Missing test resource $name")
        val out = File(tmp.root, "src_$name")
        url.openStream().use { input -> out.outputStream().use { input.copyTo(it) } }
        return out
    }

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

    private fun edit(before: String, text: String): String {
        val state = openState(docx(before))
        assertNotNull(state.setParagraphText(state.ids()[0], text))
        return body(state)
    }

    // ------------------------------------------------------------------ text of runs

    @Test
    fun editsOneRunAndKeepsTheOthersAndEveryOtherPart() {
        val src = resource("mau_word.docx")
        val state = openState(src)
        val id = state.find("chữ đậm")
        val old = state.paragraphText(id)!!
        assertNotNull(state.setParagraphText(id, old.replace("chữ đậm", "chữ rất đậm nét")))
        assertTrue(state.isDirty)
        val shown = paragraphs(state.doc.blocks).first { it.source == id }
        assertTrue(shown.inlines.filterIsInstance<WordInline.Text>().first { "rất" in it.text }.let { it.text == "chữ rất đậm nét" && it.props.bold })

        val out = save(state)
        assertFalse(state.isDirty)
        val a = parts(src)
        val b = parts(out)
        assertEquals(a.keys, b.keys)
        for ((name, bytes) in a) if (name != "word/document.xml") assertArrayEquals(name, bytes, b[name])
        val xml = b["word/document.xml"]!!.toString(Charsets.UTF_8)
        assertTrue(xml, """<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">chữ rất đậm nét</w:t></w:r><w:r><w:t xml:space="preserve">, </w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>chữ nghiêng</w:t></w:r>""" in xml)
        // Only this text differs from the file as it was.
        val was = a["word/document.xml"]!!.toString(Charsets.UTF_8)
        val expected = was.replace("<w:t>chữ đậm</w:t>", """<w:t xml:space="preserve">chữ rất đậm nét</w:t>""")
        assertTrue(XmlDom.parse(expected.toByteArray()).documentElement.isEqualNode(XmlDom.parse(b["word/document.xml"]!!).documentElement))

        val again = reopen(out)
        val first = reopen(src)
        assertEquals(first.page, again.page)
        assertEquals(first.header.size, again.header.size)
        assertEquals(first.footer.size, again.footer.size)
        assertEquals(first.blocks.size, again.blocks.size)
    }

    @Test
    fun typedTextTakesTheFormattingOfWhatItReplacesOrFollows() {
        val p = "<w:p>${run("Xin ", "<w:b/>")}${run("chào", "<w:i/>")}</w:p>"
        assertEquals("<w:p>${run("Xin ", "<w:b/>")}${run("bạn", "<w:i/>")}</w:p>", edit(p, "Xin bạn"))
        assertEquals("<w:p>${run("Xin ", "<w:b/>")}${run("chào bạn", "<w:i/>")}</w:p>", edit(p, "Xin chào bạn"))
        assertEquals("<w:p>${run("À, Xin ", "<w:b/>")}${run("chào", "<w:i/>")}</w:p>", edit(p, "À, Xin chào"))
        assertEquals("<w:p>${run("chào", "<w:i/>")}</w:p>", edit(p, "chào"))
        assertEquals("<w:p/>", edit(p, ""))
        // An empty paragraph's text looks like its mark.
        assertEquals(
            "<w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr>${run("Mới", "<w:b/>")}</w:p>",
            edit("<w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr></w:p>", "Mới"),
        )
        // XML's own characters and characters outside the basic plane.
        assertEquals("<w:p>${run("a &lt; b &amp; c")}</w:p>", edit("<w:p>${run("a")}</w:p>", "a < b & c\u0001"))
        val state = openState(docx("<w:p>${run("a")}</w:p>"))
        state.setParagraphText(state.ids()[0], "a 😀 tiếng Việt")
        // Read back with the DOM: kxml2, which stands in for Android's reader here, cuts off references past U+FFFF.
        val saved = XmlDom.parse(parts(save(state))["word/document.xml"]!!)
        assertEquals("a 😀 tiếng Việt", saved.documentElement.textContent)
    }

    @Test
    fun keepsTabsBreaksPicturesAndNoteMarksInPlace() {
        val drawing = "<w:r><w:drawing><w:x/></w:drawing></w:r>"
        val note = """<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="2"/></w:r>"""
        val p = "<w:p><w:r><w:t>Một</w:t><w:tab/><w:t>hai</w:t><w:br/><w:t>ba</w:t></w:r>$drawing${run("bốn")}$note${run(".")}</w:p>"
        val state = openState(docx(p))
        val id = state.ids()[0]
        assertEquals("Một\thai\nba\uFFFCbốn\uFFFC.", state.paragraphText(id))
        state.setParagraphText(id, "Một\thai mươi\nba\uFFFCbốn năm\uFFFC!.")
        val t = """<w:t xml:space="preserve">"""
        assertEquals(
            "<w:p><w:r>${t}Một</w:t><w:tab/>${t}hai mươi</w:t><w:br/>${t}ba</w:t></w:r>$drawing${run("bốn năm")}$note${run("!.")}</w:p>",
            body(state),
        )
        // Text gone with its objects: the objects stay, in their order.
        state.setParagraphText(id, "X")
        val xml = body(state)
        assertTrue(xml, xml.indexOf("<w:drawing>") in 0 until xml.indexOf("<w:footnoteReference"))
        assertEquals("X\uFFFC\uFFFC", state.paragraphText(id))
        // A typed tab is a tab element.
        assertEquals("<w:p><w:r>${t}a</w:t><w:tab/>${t}b</w:t></w:r></w:p>", edit("<w:p>${run("ab")}</w:p>", "a\tb"))
        // After a note's mark, typing is not superscript.
        assertEquals("<w:p>${run("a")}$note${run(" b")}</w:p>", edit("<w:p>${run("a")}$note</w:p>", "a\uFFFC b"))
    }

    @Test
    fun keepsLinksBookmarksCommentsAndRevisions() {
        val link = """<w:hyperlink r:id="rId9">${run("trang web", "<w:u/>")}</w:hyperlink>"""
        val p = """<w:p><w:bookmarkStart w:id="0" w:name="A"/>${run("Xem ")}$link<w:bookmarkEnd w:id="0"/><w:del w:id="5"><w:r><w:delText>cũ</w:delText></w:r></w:del></w:p>"""
        assertEquals(p.replace("Xem ", "Hãy xem "), edit(p, "Hãy xem trang web"))
        // Inside a link the link grows; after its end the text is plain again.
        assertEquals(p.replace("trang web", "trang chủ web"), edit(p, "Xem trang chủ web"))
        assertEquals(p.replace("</w:hyperlink>", "</w:hyperlink>${run(" nhé")}"), edit(p, "Xem trang web nhé"))
        // A link with no text left goes, the marks around it stay.
        assertEquals(p.replace(link, ""), edit(p, "Xem "))
    }

    @Test
    fun fieldsAreKeptWholeAndFieldsAcrossParagraphsLockThem() {
        fun fld(type: String) = """<w:r><w:fldChar w:fldCharType="$type"/></w:r>"""
        val field = fld("begin") + "<w:r><w:instrText> REF x </w:instrText></w:r>" + fld("separate") + run("Hình 1") + fld("end")
        val p = "<w:p>${run("Xem ")}$field</w:p>"
        val state = openState(docx(p))
        assertEquals("Xem \uFFFC", state.paragraphText(state.ids()[0]))
        assertEquals("<w:p>${run("Xem ")}$field${run(" ở trên")}</w:p>", edit(p, "Xem \uFFFC ở trên"))

        val toc = openState(docx("<w:p>${fld("begin")}${fld("separate")}${run("Mục 1")}</w:p><w:p>${run("Mục 2")}</w:p><w:p>${fld("end")}</w:p><w:p>${run("Sau")}</w:p>"))
        assertEquals(listOf(null, null, null, "Sau"), toc.texts())
        assertNull(toc.setParagraphText(toc.ids()[1], "x"))
        assertNull(toc.mergeWithPrevious(toc.ids()[3]))
    }

    @Test
    fun lockedOrBoundContentControlsCannotBeEdited() {
        fun sdt(pr: String) = "<w:sdt><w:sdtPr>$pr</w:sdtPr><w:sdtContent><w:p>${run("trong")}</w:p></w:sdtContent></w:sdt>"
        val state = openState(docx(sdt("""<w:lock w:val="sdtContentLocked"/>""") + sdt("""<w:dataBinding w:xpath="/a"/>""") + sdt("""<w:id w:val="7"/>""")))
        assertEquals(3, paragraphs(state.doc.blocks).size)
        assertEquals(listOf<String?>("trong"), state.texts())
    }

    // ------------------------------------------------------------------ splitting and joining

    @Test
    fun enterSplitsKeepingStyleAndDroppingThePageBreak() {
        val p = """<w:p w14:paraId="11111111"><w:pPr><w:pStyle w:val="Heading1"/><w:pageBreakBefore/><w:jc w:val="center"/></w:pPr>${run("Một ")}${run("hai ba", "<w:b/>")}</w:p>"""
        val state = openState(docx(p))
        val id = state.ids()[0]
        val done = state.setParagraphText(id, "Một hai\n ba")!!
        assertEquals(2, done.paragraphs.size)
        assertEquals(id, done.paragraphs[0])
        assertEquals(listOf("Một hai", " ba"), state.texts())
        assertEquals(
            """<w:p w14:paraId="11111111"><w:pPr><w:pStyle w:val="Heading1"/><w:pageBreakBefore/><w:jc w:val="center"/></w:pPr>${run("Một ")}${run("hai", "<w:b/>")}</w:p>""" +
                """<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:jc w:val="center"/></w:pPr>${run(" ba", "<w:b/>")}</w:p>""",
            body(state),
        )
        // An empty new paragraph remembers the formatting it was typed in.
        val end = openState(docx("<w:p>${run("ab", "<w:b/>")}</w:p>"))
        val made = end.setParagraphText(end.ids()[0], "ab\n")!!.paragraphs[1]
        assertEquals("<w:p>${run("ab", "<w:b/>")}</w:p><w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr></w:p>", body(end))
        end.setParagraphText(made, "c")
        assertTrue(body(end).endsWith("${run("c", "<w:b/>")}</w:p>"))
        // Pasting several lines makes several paragraphs; a line break already there stays one.
        val lines = openState(docx("<w:p><w:r><w:t>a</w:t><w:br/><w:t>b</w:t></w:r></w:p>"))
        assertEquals(3, lines.setParagraphText(lines.ids()[0], "a\nb1\n2\r\n3")!!.paragraphs.size)
        assertEquals(listOf("a\nb1", "2", "3"), lines.texts())
    }

    @Test
    fun splitInsideALinkMakesTwoLinksAndASectionStaysAtItsEnd() {
        val sect = """<w:sectPr><w:pgSz w:h="12240" w:w="15840"/></w:sectPr>"""
        val p = """<w:p><w:pPr><w:rPr><w:i/></w:rPr>$sect</w:pPr><w:hyperlink r:id="rId9">${run("trangweb")}</w:hyperlink>${run("!")}</w:p>"""
        val state = openState(docx("$p<w:p>${run("sau")}</w:p>"))
        val id = state.ids()[0]
        state.setParagraphText(id, "trang\nweb!")
        assertEquals(
            """<w:p><w:pPr><w:rPr><w:i/></w:rPr></w:pPr><w:hyperlink r:id="rId9">${run("trang")}</w:hyperlink></w:p>""" +
                """<w:p><w:pPr><w:rPr><w:i/></w:rPr>$sect</w:pPr><w:hyperlink r:id="rId9">${run("web")}</w:hyperlink>${run("!")}</w:p>""" +
                "<w:p>${run("sau")}</w:p>",
            body(state),
        )
        // Joined again, the section still ends there.
        val joined = state.mergeWithPrevious(state.ids()[1])!!
        assertEquals(id, joined.paragraphs[0])
        assertEquals(5, joined.caret)
        assertEquals("trangweb!", state.paragraphText(id))
        assertEquals(1, Regex("<w:sectPr>").findAll(body(state)).count())
    }

    @Test
    fun backspaceJoinsSafely() {
        val sect = "<w:sectPr/>"
        val table = "<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:p>${run("ô")}</w:p></w:tc></w:tr></w:tbl>"
        val state = openState(
            docx(
                """<w:p><w:pPr><w:jc w:val="center"/></w:pPr>${run("a", "<w:b/>")}</w:p><w:bookmarkStart w:id="1" w:name="B"/><w:p>${run("b")}<w:bookmarkEnd w:id="1"/></w:p>""" +
                    "$table<w:p>${run("c")}</w:p><w:p><w:pPr>$sect</w:pPr>${run("d")}</w:p><w:p>${run("e")}</w:p><w:p/>",
            ),
        )
        val (a, b, cell, c, d) = state.ids()
        val e = state.ids()[5]
        assertNull("first paragraph", state.mergeWithPrevious(a))
        assertNull("only paragraph of a cell", state.mergeWithPrevious(cell))
        assertNull("after a table", state.mergeWithPrevious(c))
        assertNull("would pull text into the section before", state.mergeWithPrevious(e))
        assertFalse(state.canUndo)

        assertEquals(1, state.mergeWithPrevious(b)!!.caret)
        assertTrue(
            body(state).startsWith("""<w:p><w:pPr><w:jc w:val="center"/></w:pPr>${run("a", "<w:b/>")}<w:bookmarkStart w:id="1" w:name="B"/>${run("b")}<w:bookmarkEnd w:id="1"/></w:p>"""),
        )
        // The last paragraph of a section joins the one before and takes the section along.
        assertNotNull(state.mergeWithPrevious(d))
        assertTrue("<w:p><w:pPr>$sect</w:pPr>${run("c")}${run("d")}</w:p>" in body(state))
    }

    @Test
    fun deletingKeepsSectionsCellsAndRangeEnds() {
        val sect = "<w:sectPr/>"
        val cell = "<w:tc><w:p>${run("ô")}</w:p></w:tc>"
        val table = "<w:tbl><w:tblPr/><w:tblGrid/><w:tr>$cell</w:tr></w:tbl>"
        val state = openState(
            docx("<w:p>${run("a")}</w:p><w:p><w:pPr>$sect</w:pPr>${run("b")}</w:p>$table<w:p>${run("giữa")}</w:p>$table<w:p>${run("c")}<w:commentRangeStart w:id=\"3\"/></w:p><w:p>${run("d")}<w:commentRangeEnd w:id=\"3\"/></w:p>"),
        )
        val ids = state.ids()
        assertEquals(ids[0], state.deleteParagraph(ids[1])!!.paragraphs[0])
        assertTrue(body(state), body(state).startsWith("<w:p><w:pPr>$sect</w:pPr>${run("a")}</w:p>$table"))
        assertNotNull(state.deleteParagraph(ids[2]))
        assertTrue("a cell keeps a paragraph", "<w:tc><w:p/></w:tc>" in body(state))
        assertNotNull(state.deleteParagraph(ids[3]))
        assertTrue("tables stay apart", "</w:tbl><w:p/><w:tbl>" in body(state))
        assertNull(state.deleteParagraph(ids[3]))
        assertNotNull(state.deleteParagraph(state.find("c")))
        assertTrue(body(state).endsWith("""<w:commentRangeStart w:id="3"/><w:p>${run("d")}<w:commentRangeEnd w:id="3"/></w:p>"""))
    }

    // ------------------------------------------------------------------ undo, and whole files

    @Test
    fun undoAndRedoGoThroughTextSplitAndJoin() {
        val state = openState(resource("mau_word.docx"))
        val start = body(state)
        val steps = arrayListOf(start)
        val id = state.find("1. Tổng quan")
        state.setParagraphText(id, "1. Tổng quan chung")
        steps.add(body(state))
        val second = state.setParagraphText(id, "1. Tổng\n quan chung")!!.paragraphs[1]
        steps.add(body(state))
        state.mergeWithPrevious(second)
        assertEquals("1. Tổng quan chung", state.paragraphText(id))
        steps.add(body(state))
        state.deleteParagraph(id)
        steps.add(body(state))
        for (i in 3 downTo 0) {
            assertTrue(state.undo())
            assertEquals(steps[i], body(state))
        }
        assertFalse(state.canUndo)
        assertEquals("1. Tổng quan", state.paragraphText(id))
        for (i in 1..4) {
            assertTrue(state.redo())
            assertEquals(steps[i], body(state))
        }
    }

    @Test
    fun sessionShowsWhatTheReaderReadsAndRandomEditsHold() {
        for (name in listOf("mau_word.docx", "footnotes.docx", "links_word.docx", "comments.docx", "chart_word.docx", "smartart_word.docx", "metafiles.docx", "fmt_table_grid.docx")) {
            val src = resource(name)
            val state = openState(src)
            fun shape(d: WordDocument) = paragraphs(d.blocks).map { p -> Triple(p.plain(), p.listLabel, p.inlines.map { it::class.simpleName }) } to
                listOf(d.header.size, d.footer.size, d.footnotes.size, d.endnotes.size, d.comments.size, d.page)
            assertEquals(name, shape(reopen(src)), shape(state.doc))
            // Saved with no change, the file is the same.
            assertArrayEquals(name, parts(src)["word/document.xml"], parts(save(state))["word/document.xml"])

            val start = shape(state.doc)
            val rnd = Random(name.hashCode())
            var steps = 0
            repeat(60) {
                val ids = state.ids().filter { state.paragraphText(it) != null }
                val id = ids[rnd.nextInt(ids.size)]
                val t = state.paragraphText(id)!!
                when (rnd.nextInt(6)) {
                    0 -> if (state.mergeWithPrevious(id) != null) steps++
                    1 -> if (rnd.nextInt(4) == 0 && state.deleteParagraph(id) != null) steps++
                    else -> {
                        val from = rnd.nextInt(t.length + 1)
                        val to = minOf(t.length, from + rnd.nextInt(6))
                        if ('\uFFFC' in t.substring(from, to)) return@repeat
                        val typed = listOf("ế", " từ mới", "\n", "\t", "", "x\ny")[rnd.nextInt(6)]
                        val new = t.replaceRange(from, to, typed)
                        val done = state.setParagraphText(id, new)
                        if (done != null) {
                            steps++
                            assertEquals("$name: $t", new, done.paragraphs.joinToString("\n") { state.paragraphText(it)!! })
                        } else {
                            assertEquals(new, t)
                        }
                    }
                }
            }
            assertEquals(name, shape(state.doc), shape(reopen(save(state))))
            repeat(steps) { assertTrue(state.undo()) }
            assertFalse(state.canUndo)
            assertEquals(name, start, shape(state.doc))
        }
    }

    @Test
    fun readerOpensDocxForEditingAndPlainReadingHasNoSources() {
        val src = resource("mau_word.docx")
        val opened = OfficeReader.readEditable(src, workDir = tmp.newFolder())
        assertTrue(opened.session is DocxEditSession)
        assertTrue(paragraphs((opened.document as WordDocument).blocks).all { it.source != null })
        opened.session!!.close()
        assertTrue(paragraphs(reopen(src).blocks).all { it.source == null })
    }

    @Test
    fun aTapPutsTheCaretWhereTheTextIs() {
        assertEquals(3, WordEditor.caretIn("Mở thêm", "Mở thêm", 3))
        assertEquals(3, WordEditor.caretIn("Mở thêm", "•\uFFFCMở thêm", 5))
        assertEquals(7, WordEditor.caretIn("Mở thêm", "•\uFFFCMở thêm", 9))
        assertEquals(2, WordEditor.caretIn("a\tb", "A\uFFFCB", 2))
        assertEquals("a part of it in the next of linked boxes", 10, WordEditor.caretIn("Khi hộp này đầy", "này đầy", 2))
        assertNull(WordEditor.caretIn("Xem \uFFFC nhé", "Xem Hình 12 nhé", 15))
    }
}
