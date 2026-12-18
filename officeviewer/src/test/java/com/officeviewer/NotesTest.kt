package com.officeviewer

import com.officeviewer.model.LinkTarget
import com.officeviewer.model.VertAlign
import com.officeviewer.model.WordBlock
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.WordTable
import org.junit.Assert.assertEquals
import org.junit.Assert.assertTrue
import org.junit.Test
import java.io.File

class NotesTest {
    private fun resource(name: String): File = File(javaClass.classLoader!!.getResource(name)!!.toURI())

    private fun paragraphs(blocks: List<WordBlock>): List<WordParagraph> = blocks.flatMap { b ->
        when (b) {
            is WordParagraph -> listOf(b)
            is WordTable -> b.rows.flatMap { r -> r.cells.flatMap { paragraphs(it.blocks) } }
        }
    }

    private fun refs(blocks: List<WordBlock>) = paragraphs(blocks).flatMap { it.inlines.filterIsInstance<WordInline.NoteRef>() }

    private fun text(blocks: List<WordBlock>) =
        paragraphs(blocks).joinToString("\n") { p -> p.inlines.filterIsInstance<WordInline.Text>().joinToString("") { it.text } }

    @Test
    fun docxFootnotesAndEndnotes() {
        val doc = OfficeReader.read(resource("footnotes.docx")) as WordDocument
        val refs = refs(doc.blocks)
        // Numbered in reference order; the custom mark takes no number, endnotes count i, ii.
        assertEquals(listOf("1", "2", "", "i", "3", "4", "ii"), refs.map { it.text })
        assertEquals(listOf(0, 1, 2, null, 3, 4, null), refs.map { it.footnote })
        assertTrue(refs.all { it.props.vertAlign == VertAlign.SUPERSCRIPT })
        assertEquals(5, doc.footnotes.size)
        assertEquals(2, doc.endnotes.size)

        // A note starts with its own mark, and mark and note link to each other.
        val first = doc.footnotes[0].blocks.first() as WordParagraph
        val mark = first.inlines.first() as WordInline.Text
        assertEquals("1", mark.text)
        assertEquals(VertAlign.SUPERSCRIPT, mark.props.vertAlign)
        assertEquals(10f, mark.props.sizePt)
        assertEquals(LinkTarget.Bookmark("_NoteRefFtn0"), mark.props.link)
        assertTrue("_NoteFtn0" in first.bookmarks)
        assertEquals(LinkTarget.Bookmark("_NoteFtn0"), refs[0].props.link)
        assertTrue(paragraphs(doc.blocks).any { "_NoteRefFtn0" in it.bookmarks })
        assertEquals("1 Nguồn: Tổng cục Thống kê, 2025.", text(doc.footnotes[0].blocks))

        // The author's mark stays as typed text, in the body and in the note.
        assertEquals("† Dấu tùy chọn thay cho số.", text(doc.footnotes[2].blocks))
        assertTrue(text(doc.blocks).contains("dấu do tác giả gõ† thay cho số."))
        // A reference in a table cell.
        val table = doc.blocks.filterIsInstance<WordTable>().single()
        assertEquals(listOf("4"), refs(listOf(table)).map { it.text })
        assertEquals("ii Tài liệu tham khảo chính.", text(doc.endnotes[1].blocks))
    }

    @Test
    fun docFootnotesAndEndnotes() {
        val doc = OfficeReader.read(resource("footnotes97.doc")) as WordDocument
        val refs = refs(doc.blocks)
        assertEquals(listOf("1", "", "2", "i"), refs.map { it.text })
        assertEquals(listOf(0, 1, 2, null), refs.map { it.footnote })
        assertEquals(3, doc.footnotes.size)
        assertEquals(1, doc.endnotes.size)
        assertEquals("1 Chú thích cho đoạn văn.", text(doc.footnotes[0].blocks))
        assertEquals("* Chú thích có dấu riêng.", text(doc.footnotes[1].blocks))
        assertEquals("2 Chú thích trong bảng.", text(doc.footnotes[2].blocks))
        assertEquals("i Chú thích cuối tài liệu.", text(doc.endnotes[0].blocks))
        // The body keeps its text; the custom mark is ordinary text after its reference.
        val body = text(doc.blocks)
        assertTrue(body, body.contains("Mục một*"))
        assertTrue(body, body.startsWith("Tài liệu Word 97\nĐoạn văn đậm"))
        assertEquals(LinkTarget.Bookmark("_NoteEdn0"), refs[3].props.link)
        assertTrue("_NoteEdn0" in (doc.endnotes[0].blocks.first() as WordParagraph).bookmarks)
        // Marks take the superscript of the "footnote reference" character style (sprmCIstd).
        assertTrue(refs.all { it.props.vertAlign == VertAlign.SUPERSCRIPT })
        val noteMark = (doc.footnotes[0].blocks.first() as WordParagraph).inlines.first() as WordInline.Text
        assertEquals("1", noteMark.text)
        assertEquals(VertAlign.SUPERSCRIPT, noteMark.props.vertAlign)
        assertEquals(VertAlign.BASELINE, (doc.footnotes[0].blocks.first() as WordParagraph).inlines[1].let { (it as WordInline.Text).props.vertAlign })
    }

    @Test
    fun documentsWithoutNotes() {
        for (name in listOf("mau_word.docx", "mau_word97.doc")) {
            val doc = OfficeReader.read(resource(name)) as WordDocument
            assertTrue(name, doc.footnotes.isEmpty() && doc.endnotes.isEmpty() && refs(doc.blocks).isEmpty())
        }
    }
}
