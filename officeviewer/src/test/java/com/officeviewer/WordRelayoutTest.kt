package com.officeviewer

import com.officeviewer.model.FieldType
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.PageSetup
import com.officeviewer.model.ParagraphProps
import com.officeviewer.model.RunProps
import com.officeviewer.model.WordBlock
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordNote
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.WordTable
import com.officeviewer.model.WordTableCell
import com.officeviewer.model.WordTableRow
import com.officeviewer.ui.word.Page
import com.officeviewer.ui.word.Para
import com.officeviewer.ui.word.ParagraphMeasurer
import com.officeviewer.ui.word.RectOp
import com.officeviewer.ui.word.WordLayoutEngine
import org.junit.Assert.assertEquals
import org.junit.Assert.assertSame
import org.junit.Assert.assertTrue
import org.junit.Test
import kotlin.random.Random

/** Laying out an edited document from the layout before must give what laying it out anew does. */
class WordRelayoutTest {
    /** Ten characters a line, twelve points high; fields show the page they are measured on. A box stands for the lines. */
    private val measurer = ParagraphMeasurer { p, width, _, page, pages ->
        val notes = ArrayList<Pair<Int, Int>>()
        val text = StringBuilder(p.listLabel.orEmpty())
        val perLine = (width / 45f).toInt().coerceAtLeast(1)
        for (i in p.inlines) when (i) {
            is WordInline.Text -> text.append(i.text)
            is WordInline.Field -> text.append(if (i.type == FieldType.PAGE) "[$page]" else "[$page/$pages]")
            is WordInline.NoteRef -> {
                i.footnote?.let { notes.add(text.length / perLine to it) }
                text.append(i.text)
            }
            else -> Unit
        }
        val shown = text.toString()
        object : Para(p.props, emptyList(), notes) {
            override val lineCount = shown.length / perLine + 1
            override fun lineTop(i: Int) = i * 12f
            override fun lineBottom(i: Int) = (i + 1) * 12f
            override fun op(x: Float, y: Float, fromLine: Int, toLine: Int) =
                RectOp(x, y, fromLine.toFloat(), toLine.toFloat(), shown.hashCode())
        }
    }

    private fun text(s: String) = WordInline.Text(s, RunProps())

    private fun para(id: Int, s: String, vararg more: WordInline, props: ParagraphProps = ParagraphProps(spaceBeforePt = 3f, spaceAfterPt = 6f)) =
        WordParagraph(listOf(text(s)) + more, props, source = id)

    private val small = PageSetup(widthPt = 594f, heightPt = 400f)

    private fun doc(
        blocks: List<WordBlock>,
        header: List<WordBlock> = emptyList(),
        footer: List<WordBlock> = emptyList(),
        footnotes: List<WordNote> = emptyList(),
        endnotes: List<WordNote> = emptyList(),
    ) = WordDocument(OfficeFormat.DOCX, small, blocks, header, footer, footnotes = footnotes, endnotes = endnotes)

    private fun shown(pages: List<Page>) = pages.map { it.behind to it.ops }

    private fun fresh(d: WordDocument) = shown(WordLayoutEngine(measurer).layout(d))

    @Test
    fun typingInALineTouchesOnePageAndMeasuresOneParagraph() {
        val blocks = List(2000) { para(it, "đoạn số $it") }
        val engine = WordLayoutEngine(measurer)
        val before = engine.layout(doc(blocks))
        assertEquals(2000, engine.measured)
        assertTrue(before.size > 100)
        // Every paragraph is a new object, as after reading the document again.
        val now = List(2000) { para(it, if (it == 1000) "đoạn số 1OOO" else "đoạn số $it") }
        val after = engine.layout(doc(now))
        assertEquals(1, engine.measured)
        assertEquals(1, before.indices.count { before[it] !== after[it] })
        assertEquals(fresh(doc(now)), shown(after))
    }

    @Test
    fun aLongerParagraphMovesOnlyWhatFollows() {
        val engine = WordLayoutEngine(measurer)
        val before = engine.layout(doc(List(600) { para(it, "đoạn $it") }))
        val now = List(600) { para(it, "đoạn $it".let { s -> if (it == 300) s.repeat(9) else s }) }
        val after = engine.layout(doc(now))
        assertEquals(1, engine.measured)
        val first = before.indices.first { before[it] !== after[it] }
        assertTrue("page $first of ${before.size}", first >= before.size / 2 - 1)
        assertEquals(fresh(doc(now)), shown(after))
    }

    @Test
    fun stopsAtAPageBreakThatFallsAsBefore() {
        fun version(extra: String) = List(400) {
            para(it, if (it == 10) "đoạn$extra" else "đoạn $it", props = ParagraphProps(pageBreakBefore = it % 36 == 0))
        }
        val engine = WordLayoutEngine(measurer)
        val before = engine.layout(doc(version("")))
        val after = engine.layout(doc(version(" dài hơn nhiều dòng một chút")))
        assertEquals(before.size, after.size)
        assertSame(before.last(), after.last())
        assertTrue(before.indices.count { before[it] !== after[it] } <= 3)
        assertEquals(fresh(doc(version(" dài hơn nhiều dòng một chút"))), shown(after))
    }

    @Test
    fun manyEditsGiveWhatANewLayoutDoes() {
        for (seed in 1..60) {
            val rnd = Random(seed)
            var nextId = 0
            fun words() = "chữ ".repeat(rnd.nextInt(0, 60))
            fun block(): WordBlock = when (rnd.nextInt(14)) {
                0 -> WordTable(
                    List(rnd.nextInt(1, 6)) { WordTableRow(List(2) { WordTableCell(listOf(para(nextId++, words()))) }) },
                    listOf(225f, 225f),
                )
                1 -> para(nextId++, words(), props = ParagraphProps(pageBreakBefore = true, spaceBeforePt = 9f))
                2 -> if (seed % 3 == 0) para(nextId++, words(), WordInline.Field(FieldType.PAGE, RunProps())) else para(nextId++, words())
                3 -> para(nextId++, words(), WordInline.NoteRef("*", RunProps(), -1))
                else -> para(nextId++, words())
            }

            /** Numbers notes in the order the text refers to them, as reading the file does. */
            fun version(blocks: List<WordBlock>): WordDocument {
                val notes = ArrayList<WordNote>()
                val out = blocks.map { b ->
                    if (b !is WordParagraph) return@map b
                    WordParagraph(
                        b.inlines.map { i ->
                            if (i !is WordInline.NoteRef) i
                            else WordInline.NoteRef("*", i.props, notes.size).also { notes.add(WordNote(listOf(WordParagraph(listOf(text("ghi chú ${b.source}")), ParagraphProps())))) }
                        },
                        b.props, source = b.source,
                    )
                }
                return doc(
                    out,
                    header = if (seed % 2 == 0) listOf(para(-5, "Đầu trang")) else emptyList(),
                    footer = when (seed % 4) {
                        0 -> listOf(para(-6, "", WordInline.Field(FieldType.PAGE, RunProps())))
                        1 -> listOf(para(-6, "", WordInline.Field(FieldType.NUM_PAGES, RunProps())))
                        else -> emptyList()
                    },
                    footnotes = notes,
                    endnotes = if (seed % 5 == 0) listOf(WordNote(listOf(para(-7, "cuối bài")))) else emptyList(),
                )
            }
            val blocks = MutableList(rnd.nextInt(1, 90)) { block() }
            val engine = WordLayoutEngine(measurer)
            engine.layout(version(blocks))
            val earlier = ArrayList<List<WordBlock>>()
            repeat(40) { step ->
                earlier.add(blocks.toList())
                repeat(rnd.nextInt(1, 3)) {
                    val at = if (blocks.isEmpty()) 0 else rnd.nextInt(blocks.size)
                    when (rnd.nextInt(5)) {
                        0 -> blocks.add(at, block())
                        1 -> if (blocks.size > 1) blocks.removeAt(at)
                        2 -> if (earlier.size > 3) {
                            val back = earlier[rnd.nextInt(earlier.size)]
                            blocks.clear()
                            blocks.addAll(back)
                        }
                        else -> if (blocks.isNotEmpty()) blocks[at] = block()
                    }
                }
                val d = version(blocks)
                assertEquals("seed $seed step $step", fresh(d), shown(engine.layout(d)))
            }
        }
    }
}
