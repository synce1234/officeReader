package com.officeviewer

import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.docx.DocxEditSession
import com.officeviewer.internal.docx.DocxParser
import com.officeviewer.internal.edit.WordList
import com.officeviewer.internal.edit.WordStructure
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

class DocxStructureTest {
    @get:Rule
    val tmp = TemporaryFolder()

    private fun resource(name: String): File {
        val url = javaClass.classLoader!!.getResource(name) ?: error("Missing test resource $name")
        val out = File(tmp.root, "src_$name")
        url.openStream().use { input -> out.outputStream().use { input.copyTo(it) } }
        return out
    }

    /** A minimal DOCX whose body is [body]. */
    private fun docx(body: String, styles: String? = null, numbering: String? = null): File {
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
                    """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>${if (numbering == null) "" else """<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>"""}</Relationships>""",
                )
                if (numbering != null) put("word/numbering.xml", """<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">$numbering</w:numbering>""")
                put("word/styles.xml", """<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">$styles</w:styles>""")
            }
            put(
                "word/document.xml",
                """<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>$body</w:body></w:document>""",
            )
        }
        return out
    }

    /** The file last opened. */
    private var source: File? = null

    private fun openState(file: File): OfficeEditState {
        source = file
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

    private val styles = """<w:style w:type="paragraph" w:default="1" w:styleId="ThngThng"><w:name w:val="Normal"/></w:style>""" +
        """<w:style w:type="paragraph" w:styleId="oancuaDanhsach"><w:name w:val="List Paragraph"/><w:pPr><w:ind w:left="720"/></w:pPr></w:style>""" +
        """<w:style w:type="paragraph" w:styleId="u1"><w:name w:val="heading 1"/><w:next w:val="ThngThng"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:sz w:val="40"/></w:rPr></w:style>""" +
        """<w:style w:type="paragraph" w:styleId="DS"><w:name w:val="List Number"/><w:pPr><w:numPr><w:numId w:val="7"/></w:numPr></w:pPr></w:style>"""

    private fun p(text: String, pPr: String = "") = "<w:p>" + (if (pPr.isEmpty()) "" else "<w:pPr>$pPr</w:pPr>") + run(text) + "</w:p>"

    private fun num(id: Int, level: Int = 0) = """<w:numPr><w:ilvl w:val="$level"/><w:numId w:val="$id"/></w:numPr>"""

    private fun xml(file: File, part: String) = parts(file)[part]!!.toString(Charsets.UTF_8)

    private fun labels(doc: WordDocument) = paragraphs(doc.blocks).map { it.listLabel?.trim() }

    // ------------------------------------------------------------------ headings

    @Test
    fun usesTheFilesOwnHeadingWhateverItsId() {
        val state = openState(docx(p("Mở đầu", """<w:outlineLvl w:val="4"/>"""), styles))
        val id = state.ids()[0]
        assertEquals(WordStructure(), state.structure(id))
        assertNull(state.setHeading(id, 0))
        assertNotNull(state.setHeading(id, 1))
        assertEquals(p("Mở đầu", """<w:pStyle w:val="u1"/>"""), body(state))
        assertEquals(1, state.structure(id)!!.heading)
        assertEquals(setOf("word/document.xml"), changedParts(state))
        assertNotNull(state.setHeading(id, 0))
        assertEquals(p("Mở đầu"), body(state))
    }

    /** Names of the parts that saving would change or add. */
    private fun changedParts(state: OfficeEditState): Set<String> {
        val before = parts(source!!)
        return parts(save(state)).filter { (n, b) -> before[n]?.contentEquals(b) != true }.keys
    }

    @Test
    fun addsTheHeadingStylesAFileLacks() {
        for (withStyles in listOf(true, false)) {
            val src = docx(p("a") + p("b"), if (withStyles) styles else null)
            val state = openState(src)
            val (a, b) = state.ids()
            state.setHeading(a, 2)
            state.setHeading(b, 1)
            val out = save(state)
            val made = xml(out, "word/styles.xml")
            assertTrue(made, """w:styleId="Heading2" w:type="paragraph"><w:name w:val="heading 2"/>""" in made)
            assertEquals(!withStyles, "PartName=\"/word/styles.xml\"" in xml(out, "[Content_Types].xml"))
            val again = openState(out)
            assertEquals(listOf(2, 1), again.ids().map { again.structure(it)!!.heading })
            val look = paragraphs(again.doc.blocks)[0].inlines.filterIsInstance<WordInline.Text>().single().props
            assertEquals(13f, look.sizePt)
            assertTrue(look.bold)
            assertEquals(if (withStyles) 20f else 16f, (paragraphs(again.doc.blocks)[1].inlines[0] as WordInline.Text).props.sizePt)
            state.undo()
            state.undo()
            assertEquals(parts(src).keys, parts(save(state)).keys)
            for ((name, bytes) in parts(src)) assertArrayEquals(name, bytes, parts(save(state))[name])
            state.redo()
            assertEquals(2, state.structure(a)!!.heading)
        }
    }

    @Test
    fun aHeadingLooksLikeItsStyleButKeepsEmphasis() {
        val before = "<w:p>${run("Tổng ", """<w:sz w:val="22"/>""")}${run("quan", """<w:b/><w:i/><w:sz w:val="22"/>""")}</w:p>"
        val state = openState(docx(before, styles))
        state.setHeading(state.ids()[0], 1)
        assertEquals("""<w:p><w:pPr><w:pStyle w:val="u1"/></w:pPr>${run("Tổng ")}${run("quan", "<w:b/><w:i/>")}</w:p>""", body(state))
    }

    @Test
    fun enterAfterAHeadingGivesPlainText() {
        val state = openState(docx(p("Mở đầu", """<w:pStyle w:val="u1"/>"""), styles))
        val id = state.ids()[0]
        val done = state.setParagraphText(id, "Mở đầu\n")!!
        assertEquals(listOf(1, 0), done.paragraphs.map { state.structure(it)!!.heading })
        state.undo()
        // In its middle, both halves stay headings.
        assertEquals(listOf(1, 1), state.setParagraphText(id, "Mở\n đầu")!!.paragraphs.map { state.structure(it)!!.heading })
    }

    // ------------------------------------------------------------------ lists

    @Test
    fun makesAListInAFileWithoutNumbering() {
        val src = docx(p("một") + p("hai", """<w:jc w:val="both"/>""") + p("ba"), styles)
        val state = openState(src)
        val (a, b, c) = state.ids()
        for (id in listOf(a, b, c)) assertNotNull(state.setList(id, WordList.NUMBER))
        assertNull(state.setList(a, WordList.NUMBER))
        assertEquals(listOf("1.", "2.", "3."), labels(state.doc))
        state.moveListLevel(b, 1)
        assertEquals(listOf("1.", "a.", "2."), labels(state.doc))
        assertNull(state.moveListLevel(a, -1))
        val out = save(state)
        assertEquals(listOf("1.", "a.", "2."), labels(reopen(out)))
        assertEquals("""<w:pPr><w:pStyle w:val="oancuaDanhsach"/>${num(1, 1)}<w:jc w:val="both"/></w:pPr>""", Regex("<w:pPr>.*?</w:pPr>").findAll(body(state)).toList()[1].value)
        assertTrue("/relationships/numbering\"" in xml(out, "word/_rels/document.xml.rels"))
        assertTrue("PartName=\"/word/numbering.xml\"" in xml(out, "[Content_Types].xml"))
        assertEquals(36f + 36f, paragraphs(reopen(out).blocks)[1].props.indentLeftPt)

        // The first changed to bullets: the others are numbered from 1 again.
        state.setList(a, WordList.BULLET)
        assertEquals(listOf("•", "a.", "1."), labels(state.doc))
        state.setList(a, null)
        assertEquals(p("một"), body(state).substringBefore("</w:p>") + "</w:p>")
        while (state.canUndo) state.undo()
        assertEquals(parts(src).keys, parts(save(state)).keys)
        assertArrayEquals(parts(src)["word/document.xml"], parts(save(state))["word/document.xml"])
        while (state.canRedo) state.redo()
        assertEquals(listOf(null, "a.", "1."), labels(state.doc))
    }

    @Test
    fun separateNumberedListsStartFromOneAndBulletsShareOne() {
        val state = openState(docx(p("a") + p("giữa") + p("b") + p("giữa") + p("c"), styles))
        val ids = state.ids()
        state.setList(ids[0], WordList.NUMBER)
        state.setList(ids[2], WordList.NUMBER)
        assertEquals(listOf("1.", null, "1.", null, null), labels(state.doc))
        state.setList(ids[0], WordList.BULLET)
        state.setList(ids[4], WordList.BULLET)
        val made = xml(save(state), "word/numbering.xml")
        assertEquals("one kind of each", 2, Regex("<w:abstractNum ").findAll(made).count())
        assertEquals("two of numbers, one of bullets", 3, Regex("<w:num ").findAll(made).count())
        assertTrue("abstracts come first", made.lastIndexOf("<w:abstractNum ") < made.indexOf("<w:num "))
    }

    @Test
    fun leavesAListThatComesFromTheStyle() {
        val numbering = """<w:abstractNum w:abstractNumId="3"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="Điều %1"/></w:lvl></w:abstractNum><w:num w:numId="7"><w:abstractNumId w:val="3"/></w:num>"""
        val state = openState(docx(p("a", """<w:pStyle w:val="DS"/>""") + p("b"), styles, numbering))
        val (a, b) = state.ids()
        assertEquals(WordStructure(null, WordList.NUMBER, 0), state.structure(a))
        // The list of a style is not joined, and one with a single level cannot go deeper.
        assertNull(state.moveListLevel(a, 1))
        state.setList(b, WordList.NUMBER)
        assertEquals(listOf("Điều 1", "1."), labels(state.doc))
        state.setList(a, null)
        assertEquals(listOf(null, "1."), labels(state.doc))
        assertTrue(body(state).startsWith("""<w:p><w:pPr><w:pStyle w:val="DS"/><w:numPr><w:numId w:val="0"/></w:numPr><w:ind w:firstLine="0" w:left="0"/></w:pPr>"""))
    }

    @Test
    fun structureOfRealFilesSurvivesSaving() {
        for (name in listOf("mau_word.docx", "links_word.docx", "comments.docx", "footnotes.docx", "chart_word.docx")) {
            val src = resource(name)
            val state = openState(src)
            val rnd = Random(7)
            val texts = state.texts()
            repeat(40) {
                val id = state.ids().random(rnd)
                when (rnd.nextInt(4)) {
                    0 -> state.setHeading(id, rnd.nextInt(4))
                    1 -> state.moveListLevel(id, rnd.nextInt(-1, 2))
                    else -> state.setList(id, listOf(null, WordList.BULLET, WordList.NUMBER).random(rnd))
                }
            }
            assertEquals(name, texts, state.texts())
            val again = openState(save(state))
            assertEquals(name, state.ids().map { state.structure(it) }, again.ids().map { again.structure(it) })
            assertEquals(name, labels(state.doc), labels(again.doc))
            while (state.canUndo) state.undo()
            for ((part, bytes) in parts(src)) assertArrayEquals("$name $part", bytes, parts(save(state))[part])
        }
    }
}
