package com.officeviewer

import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.docx.DocxEditSession
import com.officeviewer.internal.docx.DocxParser
import com.officeviewer.internal.edit.WordFormat
import com.officeviewer.internal.edit.WordSpan
import com.officeviewer.model.RunProps
import com.officeviewer.ui.word.WordEditor
import com.officeviewer.model.WordBlock
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.WordTable
import com.officeviewer.ui.OfficeEditState
import com.officeviewer.ui.SaveResult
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

class DocxFormatCommentTest {
    @get:Rule
    val tmp = TemporaryFolder()

    private fun resource(name: String): File {
        val url = javaClass.classLoader!!.getResource(name) ?: error("Missing test resource $name")
        val out = File(tmp.root, "src_$name")
        url.openStream().use { input -> out.outputStream().use { input.copyTo(it) } }
        return out
    }

    /** A minimal DOCX whose body is [body]. */
    private fun docx(body: String, styles: String? = null): File {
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
            if (styles != null) {
                put(
                    "word/_rels/document.xml.rels",
                    """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>""",
                )
                put("word/styles.xml", """<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">$styles</w:styles>""")
            }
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

    private val styles = """<w:style w:type="paragraph" w:styleId="Dam"><w:name w:val="Dam"/><w:rPr><w:b/><w:u w:val="single"/><w:color w:val="FF0000"/></w:rPr></w:style>""" +
        """<w:style w:type="character" w:styleId="Nghieng"><w:name w:val="Nghieng"/><w:rPr><w:i/></w:rPr></w:style>""" +
        """<w:style w:type="character" w:styleId="ThamChieu"><w:name w:val="annotation reference"/></w:style>""" +
        """<w:style w:type="paragraph" w:styleId="VanBanBL"><w:name w:val="annotation text"/></w:style>"""

    private fun format(before: String, from: Int, to: Int, vararg formats: WordFormat): String {
        val state = openState(docx(before, styles))
        for (f in formats) assertNotNull(state.formatText(state.ids()[0], from, to, f))
        return body(state)
    }

    private fun look(state: OfficeEditState, text: String) =
        paragraphs(state.doc.blocks).flatMap { it.inlines }.filterIsInstance<WordInline.Text>().first { it.text == text }.props

    private fun xml(file: File, part: String) = parts(file)[part]!!.toString(Charsets.UTF_8)

    // ------------------------------------------------------------------ formatting

    @Test
    fun splitsTheRunCutThroughAndKeepsItsProperties() {
        val p = "<w:p>${run("Xin chào bạn", """<w:rFonts w:ascii="Arial"/><w:i/><w:lang w:val="vi-VN"/>""")}</w:p>"
        fun r(t: String, b: String = "") = run(t, """<w:rFonts w:ascii="Arial"/>$b<w:i/><w:lang w:val="vi-VN"/>""")
        assertEquals("<w:p>${r("Xin ")}${r("chào", "<w:b/><w:bCs/>")}${r(" bạn")}</w:p>", format(p, 4, 8, WordFormat(bold = true)))
        // Off again leaves nothing behind.
        assertEquals("<w:p>${r("Xin ")}${r("chào")}${r(" bạn")}</w:p>", format(p, 4, 8, WordFormat(bold = true), WordFormat(bold = false)))
        assertEquals("<w:p>${run("Xin chào bạn", """<w:rFonts w:ascii="Arial"/><w:i/><w:u w:val="single"/><w:lang w:val="vi-VN"/>""")}</w:p>", format(p, 0, 12, WordFormat(underline = true)))
        // Across runs, only the ends are split.
        val two = "<w:p>${run("một hai")}${run("ba bốn", "<w:b/>")}</w:p>"
        assertEquals(
            "<w:p>${run("một ")}${run("hai", "<w:i/><w:iCs/>")}${run("ba", "<w:b/><w:i/><w:iCs/>")}${run(" bốn", "<w:b/>")}</w:p>",
            format(two, 4, 9, WordFormat(italic = true)),
        )
    }

    @Test
    fun turnsOffWhatAStyleTurnsOn() {
        val p = """<w:p><w:pPr><w:pStyle w:val="Dam"/></w:pPr>${run("ab")}${run("cd", """<w:rStyle w:val="Nghieng"/>""")}</w:p>"""
        val state = openState(docx(p, styles))
        val id = state.ids()[0]
        assertNull("bold already", state.formatText(id, 0, 4, WordFormat(bold = true)))
        val off = WordFormat(bold = false, italic = false, underline = false, color = WordFormat.CLEAR_COLOR)
        assertNotNull(state.formatText(id, 0, 4, off))
        assertEquals(
            """<w:p><w:pPr><w:pStyle w:val="Dam"/></w:pPr>${run("ab", """<w:b w:val="0"/><w:bCs w:val="0"/><w:color w:val="auto"/><w:u w:val="none"/>""")}""" +
                """${run("cd", """<w:rStyle w:val="Nghieng"/><w:b w:val="0"/><w:bCs w:val="0"/><w:i w:val="0"/><w:iCs w:val="0"/><w:color w:val="auto"/><w:u w:val="none"/>""")}</w:p>""",
            body(state),
        )
        for (props in state.paragraphSpans(id).map { it.props } + listOf(look(state, "abcd"))) {
            assertFalse(props.bold || props.italic || props.underline)
            assertNull(props.color)
        }
        assertNotNull(state.formatText(id, 0, 4, WordFormat(bold = true)))
        assertTrue(look(state, "abcd").bold)
    }

    @Test
    fun setsSizeForAllScriptsAndColorOverThemeAndFill() {
        val p = """<w:p>${run("chữ", """<w:color w:val="112233" w:themeColor="accent1"/><w:sz w:val="22"/><w:vertAlign w:val="superscript"/>""")}</w:p>"""
        assertEquals(
            """<w:p>${run("chữ", """<w:color w:val="1A73E8"/><w:sz w:val="27"/><w:szCs w:val="27"/><w:vertAlign w:val="superscript"/>""")}</w:p>""",
            format(p, 0, 3, WordFormat(color = 0xFF1A73E8.toInt(), sizePt = 13.5f)),
        )
        val src = resource("mau_word.docx")
        val state = openState(src)
        val id = state.find("chữ đậm")
        val at = state.paragraphText(id)!!.indexOf("minh hoạ")
        state.formatText(id, at, at + 8, WordFormat(bold = true, color = 0xFFD93025.toInt(), sizePt = 18f))
        val out = save(state)
        val props = paragraphs(reopen(out).blocks).flatMap { it.inlines }.filterIsInstance<WordInline.Text>().first { it.text == "minh hoạ" }.props
        assertTrue(props.bold)
        assertEquals(0xFFD93025.toInt(), props.color)
        assertEquals(18f, props.sizePt)
        val a = parts(src)
        val b = parts(out)
        assertEquals(a.keys, b.keys)
        for ((name, bytes) in a) if (name != "word/document.xml") assertArrayEquals(name, bytes, b[name])
        assertTrue(state.undo())
        assertArrayEquals(a["word/document.xml"], parts(save(state))["word/document.xml"])
        assertTrue(state.redo())
        assertTrue(look(state, "minh hoạ").bold)
    }

    @Test
    fun formattingKeepsObjectsFieldsAndText() {
        for (name in listOf("mau_word.docx", "footnotes.docx", "links_word.docx", "comments.docx", "metafiles.docx", "chart_word.docx")) {
            val state = openState(resource(name))
            val before = state.texts()
            val kinds = paragraphs(state.doc.blocks).map { p -> p.inlines.map { it::class }.filter { it != WordInline.Text::class } }
            val comments = state.doc.comments.size
            val rnd = Random(name.hashCode())
            repeat(40) {
                val id = state.ids().random(rnd)
                val n = state.paragraphText(id)?.length?.takeIf { it > 0 } ?: return@repeat
                val from = rnd.nextInt(n)
                val to = rnd.nextInt(from, n) + 1
                state.formatText(id, from, to, listOf(WordFormat(bold = true), WordFormat(italic = true), WordFormat(bold = false), WordFormat(sizePt = 9f), WordFormat(color = 0xFF00FF00.toInt())).random(rnd))
                val spans = state.paragraphSpans(id)
                assertEquals(n, spans.last().end)
                if (it % 10 == 0) state.addWordComment(id, from, to, "x")
            }
            assertEquals(name, before, state.texts())
            assertEquals(name, kinds, paragraphs(reopen(save(state)).blocks).map { p -> p.inlines.map { it::class }.filter { it != WordInline.Text::class } })
            while (state.canUndo) state.undo()
            assertEquals(comments, state.doc.comments.size)
            assertArrayEquals(name, parts(resource(name))["word/document.xml"], parts(save(state))["word/document.xml"])
        }
    }

    // ------------------------------------------------------------------ comments

    @Test
    fun firstCommentMakesThePartsAndGoesWithUndo() {
        val before = """<w:p><w:bookmarkStart w:id="41" w:name="A"/><w:bookmarkEnd w:id="41"/>${run("Doanh thu tăng")}</w:p>"""
        val src = docx(before, styles)
        val state = openState(src)
        state.commentAuthor = "Nguyễn Văn An"
        val id = state.ids()[0]
        assertNull(state.addWordComment(id, 0, 5, "  "))
        assertNotNull(state.addWordComment(id, 6, 9, "Kiểm tra lại\nsố liệu"))
        val out = save(state)
        assertEquals(
            """<w:p><w:bookmarkStart w:id="41" w:name="A"/><w:bookmarkEnd w:id="41"/>${run("Doanh ")}<w:commentRangeStart w:id="42"/>${run("thu")}<w:commentRangeEnd w:id="42"/>""" +
                """<w:r><w:rPr><w:rStyle w:val="ThamChieu"/></w:rPr><w:commentReference w:id="42"/></w:r>${run(" tăng")}</w:p>""",
            body(state),
        )
        val c = reopen(out).comments.single()
        assertEquals("Nguyễn Văn An", c.author)
        assertEquals("Kiểm tra lại\nsố liệu", c.text)
        assertEquals("42", c.id)
        assertNotNull(c.date)
        val comments = xml(out, "word/comments.xml")
        assertTrue(comments, "w:initials=\"NVA\"" in comments && "<w:pStyle w:val=\"VanBanBL\"/>" in comments && "<w:annotationRef/>" in comments)
        assertTrue("the mark comes first", comments.indexOf("<w:annotationRef/>") < comments.indexOf("Kiểm tra"))
        assertTrue("/relationships/comments\"" in xml(out, "word/_rels/document.xml.rels"))
        assertTrue("PartName=\"/word/comments.xml\"" in xml(out, "[Content_Types].xml"))
        val shown = paragraphs(reopen(out).blocks)[0].inlines.filterIsInstance<WordInline.Text>()
        assertEquals(listOf("thu"), shown.filter { it.props.comments == listOf(0) }.map { it.text })

        state.undo()
        val undone = parts(save(state))
        for ((name, bytes) in parts(src)) assertArrayEquals(name, bytes, undone[name])
        assertEquals(parts(src).keys, undone.keys)
        state.redo()
        assertEquals("Kiểm tra lại\nsố liệu", state.wordCommentText("42"))
    }

    @Test
    fun editsResolvesAndDeletesCommentsOfAFile() {
        val src = resource("comments.docx")
        val state = openState(src)
        fun c(id: String) = state.doc.comments.first { it.id == id }
        assertNull(state.setWordComment("0", state.wordCommentText("0")!!))
        assertNull(state.setWordComment("9", "x"))
        assertNotNull(state.setWordComment("0", "Đã kiểm tra số liệu quý 4.\nDòng hai\nDòng ba"))
        assertEquals("Đã kiểm tra số liệu quý 4.\nDòng hai\nDòng ba", c("0").text)
        assertEquals("Nguyễn An", c("0").author)
        assertEquals("2026-12-18T09:30:00Z", c("0").date)
        // Only the comments changed, so the text's part is the file's own.
        assertArrayEquals(parts(src)["word/document.xml"], parts(save(state))["word/document.xml"])

        assertNull(state.resolveWordComment("0", false))
        assertNotNull(state.resolveWordComment("0", true))
        assertTrue(c("0").resolved)
        assertFalse(c("1").resolved)
        val out = save(state)
        assertTrue(reopen(out).comments.first { it.id == "0" }.resolved)
        val link = Regex("w14:paraId=\"([0-9A-F]{8})\"").findAll(xml(out, "word/comments.xml")).single().groupValues[1]
        assertTrue(link.toLong(16) < 0x80000000L)
        val ex = xml(out, "word/commentsExtended.xml")
        assertTrue(ex, "w15:paraId=\"$link\"" in ex && "w15:done=\"1\"" in ex)
        assertTrue("Ignorable=\"w14\"" in xml(out, "word/comments.xml"))
        assertTrue("PartName=\"/word/commentsExtended.xml\"" in xml(out, "[Content_Types].xml"))

        // The link stays with the last paragraph, whatever is done to the text.
        state.setWordComment("0", "Ngắn")
        assertTrue(c("0").resolved)
        state.setWordComment("0", "Ngắn\nhơn")
        assertTrue(c("0").resolved)
        assertNotNull(state.resolveWordComment("0", false))
        assertFalse(c("0").resolved)

        assertNotNull(state.deleteWordComment("0"))
        assertEquals(listOf("1", "2", "3"), state.doc.comments.map { it.id })
        val last = save(state)
        assertFalse("w:id=\"0\"" in xml(last, "word/document.xml"))
        assertFalse("w:id=\"0\"" in xml(last, "word/comments.xml"))
        assertFalse("commentEx " in xml(last, "word/commentsExtended.xml"))
        while (state.canUndo) state.undo()
        assertArrayEquals(parts(src)["word/comments.xml"], parts(save(state))["word/comments.xml"])
    }

    @Test
    fun threadsAreResolvedAndDeletedWhole() {
        val marks = """<w:commentRangeStart w:id="1"/><w:commentRangeStart w:id="2"/>"""
        val ends = """<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r><w:commentRangeEnd w:id="2"/><w:r><w:commentReference w:id="2"/></w:r>"""
        val state = openState(docx("$marks<w:p>${run("a")}</w:p><w:p>${run("b")}$ends</w:p>"))
        // Build the thread as Word does: comment 2 replies to 1.
        val id = state.ids()[0]
        state.addWordComment(id, 0, 1, "gốc")
        val first = state.doc.comments.single().id!!
        state.addWordComment(id, 0, 1, "trả lời")
        val reply = state.doc.comments.last { it.id != first }.id!!
        state.resolveWordComment(first, true)
        state.resolveWordComment(reply, true)
        val file = save(state)
        val ids = Regex("w14:paraId=\"([0-9A-F]{8})\"").findAll(xml(file, "word/comments.xml")).map { it.groupValues[1] }.toList()
        val threaded = File(tmp.root, "thread.docx")
        com.officeviewer.internal.edit.OpcPatcher.patch(
            file, threaded,
            modifiedParts = mapOf("word/commentsExtended.xml" to """<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:commentEx w15:paraId="${ids[0]}" w15:done="0"/><w15:commentEx w15:paraId="${ids[1]}" w15:paraIdParent="${ids[0]}" w15:done="0"/></w15:commentsEx>""".toByteArray()),
        )
        val t = openState(threaded)
        assertTrue(t.doc.comments.none { it.resolved })
        t.resolveWordComment(reply, true)
        assertTrue(t.doc.comments.all { it.resolved })
        t.deleteWordComment(reply)
        assertEquals(listOf(first), t.doc.comments.map { it.id })
        t.undo()
        t.deleteWordComment(first)
        assertTrue(t.doc.comments.isEmpty())
        t.undo()
        assertEquals(2, t.doc.comments.size)
    }

    @Test
    fun deletesMarksBetweenAndAcrossParagraphs() {
        val state = openState(resource("comments.docx"))
        val id = state.ids()[0]
        state.addWordComment(id, 0, 3, "mới")
        val new = state.doc.comments.first { it.text == "mới" }.id!!
        assertEquals("4", new)
        // Splitting the commented text leaves its two marks in two paragraphs.
        state.setParagraphText(id, state.paragraphText(id)!!.replaceRange(1, 1, "\n"))
        val split = body(state)
        assertTrue(paragraphs(state.doc.blocks).take(2).all { p -> p.inlines.filterIsInstance<WordInline.Text>().any { it.props.comments.isNotEmpty() } })
        // The editor sees the comment in both, up to where it ends.
        val at = state.doc.comments.indexOfFirst { it.id == new }
        fun marked(p: Int) = state.paragraphSpans(state.ids()[p]).filter { at in it.props.comments }.map { it.start to it.end }
        assertEquals(1, marked(0).first().second)
        assertEquals(0, marked(1).first().first)
        assertEquals(2, marked(1).last().second)
        assertNotNull(state.deleteWordComment(new))
        assertFalse("w:id=\"4\"" in body(state))
        assertEquals(4, state.doc.comments.size)
        state.undo()
        assertEquals(split, body(state))
        // An empty paragraph takes a comment on a point.
        val empty = openState(docx("<w:p/>"))
        empty.addWordComment(empty.ids()[0], 0, 0, "ở đây")
        assertEquals("ở đây", reopen(save(empty)).comments.single().text)
    }

    // ------------------------------------------------------------------ the editor

    @Test
    fun theCaretsWordAndMovedSpans() {
        assertEquals(4 until 8, WordEditor.wordAt("Xin chào bạn", 6, touching = false))
        assertNull(WordEditor.wordAt("Xin chào bạn", 8, touching = false))
        assertEquals(4 until 8, WordEditor.wordAt("Xin chào bạn", 8, touching = true))
        assertNull(WordEditor.wordAt("a , b", 2, touching = true))

        fun moved(new: String) = WordEditor.moved(listOf(WordSpan(0, 3, RunProps()), WordSpan(3, 6, RunProps(bold = true))), "abcdef", new).map { it.start to it.end }
        assertEquals(listOf(0 to 5, 5 to 8), moved("abcXYdef"))
        assertEquals(listOf(0 to 3, 3 to 8), moved("abcdefXY"))
        assertEquals(listOf(0 to 5, 5 to 8), moved("XYabcdef"))
        assertEquals(listOf(0 to 3), moved("abc"))
        assertEquals(listOf(0 to 3, 3 to 4), moved("abcf"))
    }
}
