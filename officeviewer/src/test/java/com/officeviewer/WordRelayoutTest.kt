package com.officeviewer

import com.officeviewer.model.Diagram
import com.officeviewer.model.FieldType
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.PageSetup
import com.officeviewer.model.ParagraphProps
import com.officeviewer.model.RunProps
import com.officeviewer.model.TextWrap
import com.officeviewer.model.VAlign
import com.officeviewer.model.WordBlock
import com.officeviewer.model.WordChain
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordDrawing
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordLink
import com.officeviewer.model.WordNote
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.WordShapes
import com.officeviewer.model.WordTable
import com.officeviewer.model.WordTableCell
import com.officeviewer.model.WordTableRow
import com.officeviewer.model.WordTextBox
import com.officeviewer.model.WrapPoint
import com.officeviewer.ui.word.ImageOp
import com.officeviewer.ui.word.LineRoom
import com.officeviewer.ui.word.Page
import com.officeviewer.ui.word.Para
import com.officeviewer.ui.word.ParagraphMeasurer
import com.officeviewer.ui.word.RectOp
import com.officeviewer.ui.word.Span
import com.officeviewer.ui.word.Stance
import com.officeviewer.ui.word.Turn
import com.officeviewer.ui.word.WordLayoutEngine
import org.junit.Assert.assertEquals
import org.junit.Assert.assertSame
import org.junit.Assert.assertTrue
import org.junit.Test
import kotlin.random.Random

/** Laying out an edited document from the layout before must give what laying it out anew does. */
class WordRelayoutTest {
    /** A character is 45 points wide and a line 12 high; fields show the page they are measured on. A box stands for the lines. */
    private val measurer = object : ParagraphMeasurer {
        override fun measure(p: WordParagraph, width: Float, defaultTabPt: Float, pageNumber: Int, numPages: Int) = lines(p, width, pageNumber, numPages, null)
        override fun wrap(p: WordParagraph, width: Float, defaultTabPt: Float, pageNumber: Int, numPages: Int, room: LineRoom) = lines(p, width, pageNumber, numPages, room)
    }

    private fun lines(p: WordParagraph, width: Float, page: Int, pages: Int, room: LineRoom?): Para {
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
        val rows = ArrayList<List<Span>>()
        var at = 0
        while (at <= shown.length) {
            val spans = room?.spans(rows.size, 12f) ?: listOf(Span(0f, perLine * 45f))
            rows.add(spans)
            at += spans.sumOf { (it.width / 45f).toInt() }.coerceAtLeast(1)
        }
        val count = if (room == null) shown.length / perLine + 1 else rows.size
        return object : Para(p.props, p.inlines.filterIsInstance<WordInline.Floating>(), notes) {
            override val lineCount = count
            override fun lineTop(i: Int) = i * 12f
            override fun lineBottom(i: Int) = (i + 1) * 12f
            override fun op(x: Float, y: Float, fromLine: Int, toLine: Int) =
                RectOp(x, y, fromLine.toFloat(), toLine.toFloat(), shown.hashCode() + if (room == null) 0 else rows.subList(fromLine, toLine).hashCode())
        }
    }

    private fun text(s: String) = WordInline.Text(s, RunProps())

    private fun para(id: Int, s: String, vararg more: WordInline, props: ParagraphProps = ParagraphProps(spaceBeforePt = 3f, spaceAfterPt = 6f)) =
        WordParagraph(listOf(text(s)) + more, props, source = id)

    /** A picture somewhere on the page, that text goes around in one way or another. */
    private fun picture(rnd: Random) = WordInline.Floating(
        null, rnd.nextInt(20, 400).toFloat(), rnd.nextInt(10, 390).toFloat(), rnd.nextInt(-50, 400).toFloat(), rnd.nextInt(-80, 200).toFloat(),
        listOf("page", "margin", "column").random(rnd), listOf("page", "margin", "paragraph", "paragraph").random(rnd),
        listOf(null, "left", "center", "right").random(rnd), listOf(null, null, "top", "bottom").random(rnd), rnd.nextBoolean(), inCell = rnd.nextInt(4) > 0,
        wrap = if (rnd.nextInt(6) == 0) null else TextWrap(TextWrap.Kind.entries.random(rnd), TextWrap.Sides.entries.random(rnd), 9f, 0f, 9f, rnd.nextInt(9).toFloat(), outline = if (rnd.nextBoolean()) null else List(rnd.nextInt(3, 9)) { WrapPoint(rnd.nextFloat(), rnd.nextFloat() * 1.2f) }),
    )

    /** Text in a box somewhere on the page, turned or not. */
    private fun textBox(rnd: Random): WordInline.Floating {
        val p = picture(rnd)
        val box = WordTextBox(0f, 0f, p.widthPt, p.heightPt, listOf(0f, 90f).random(rnd), anchor = VAlign.entries.random(rnd))
        val drawing = WordDrawing(listOf(WordShapes(0f, 0f, Diagram(p.widthPt * 12700, p.heightPt * 12700, emptyList()), box, listOf(para(-9, "hộp ".repeat(rnd.nextInt(9)))))))
        return WordInline.Floating(null, p.widthPt, p.heightPt, p.xPt, p.yPt, p.hRelative, p.vRelative, p.hAlign, p.vAlign, p.behindText, wrap = p.wrap, drawing = drawing, order = rnd.nextInt(3).toLong())
    }

    /** The text of the page starts at 72; the table has columns of 100 and 200 points, with 10 to the left and 20 to the right of text. */
    @Test
    fun objectsOfACellAreWhereTheyAreInIt() {
        fun at(h: String, v: String, hAlign: String? = null, vAlign: String? = null, inCell: Boolean = true, wide: Boolean = false, nested: Boolean = false): Pair<Float, Float> {
            val f = WordInline.Floating(null, 30f, 20f, 5f, 7f, h, v, hAlign, vAlign, false, inCell = inCell)
            val plain = ParagraphProps()
            fun cell(vararg b: WordBlock, span: Int = 1) = WordTableCell(b.toList(), gridSpan = span, shading = 0xFFFF0000.toInt(), marginLeftPt = 10f, marginRightPt = 20f)
            val holder = para(2, "b", f, props = plain)
            val inside: WordBlock = if (nested) WordTable(listOf(WordTableRow(listOf(cell(para(3, "c", props = plain)), cell(holder)))), listOf(40f, 80f)) else holder
            val row = WordTableRow(if (wide) listOf(cell(para(1, "a", props = plain), inside, span = 2)) else listOf(cell(para(0, "x", props = plain)), cell(para(1, "a", props = plain), inside)))
            val table = WordTable(listOf(WordTableRow(listOf(cell(para(5, "y", props = plain), span = 2))), row), listOf(100f, 200f))
            val page = WordLayoutEngine(measurer).layout(doc(listOf(table))).single()
            assertTrue("over the cell", page.ops.last() is ImageOp)
            return page.ops.filterIsInstance<ImageOp>().single().let { it.x - 72f to it.y - 72f }
        }
        // The second row is at 12, and the paragraph with the object at 24.
        assertEquals("the text of the cell", 115f to 31f, at("column", "paragraph"))
        assertEquals("the cell", 105f to 19f, at("page", "page"))
        assertEquals("margins are those of the cell", 115f to 19f, at("margin", "margin"))
        assertEquals("aligned in it, but at its top", 250f to 12f, at("column", "margin", "right", "bottom"))
        assertEquals("middle of all of it", 185f to 24f, at("page", "paragraph", "center", "center"))
        assertEquals("of joined cells", 250f to 31f, at("column", "paragraph", "right", wide = true))
        assertEquals("of the inner table", 165f to 31f, at("column", "paragraph", nested = true))
        assertEquals("by the page when the file says so", 5f to 31f, at("column", "paragraph", inCell = false))
        assertEquals(5f - 72f to 7f - 72f, at("page", "page", inCell = false))
    }

    @Test
    fun objectsOfACellGoWithItsRowToTheNextPageAndIntoTheHeader() {
        val f = WordInline.Floating(null, 30f, 20f, 5f, 7f, "column", "paragraph", null, null, false)
        val plain = ParagraphProps()
        fun cell(b: WordBlock) = WordTableCell(listOf(b), marginLeftPt = 10f, marginRightPt = 0f)
        fun table(rows: Int) = WordTable(List(rows) { r -> WordTableRow(listOf(cell(para(r, "x", props = plain)), cell(if (r == rows - 1) para(r + 100, "a", f, props = plain) else para(r + 100, "a", props = plain)))) }, listOf(100f, 200f))
        val rows = (small.contentHeightPt / 12f).toInt() + 3
        val pages = WordLayoutEngine(measurer).layout(doc(listOf(table(rows))))
        assertEquals(listOf(0, 1), pages.map { p -> p.ops.count { it is ImageOp } })
        val image = pages[1].ops.filterIsInstance<ImageOp>().single()
        assertEquals(small.marginLeftPt + 115f, image.x, 0.01f)
        assertEquals("in the third row there", small.marginTopPt + 24f + 7f, image.y, 0.01f)

        val header = WordLayoutEngine(measurer).layout(doc(listOf(para(1, "b")), header = listOf(table(1)))).single().ops.filterIsInstance<ImageOp>().single()
        assertEquals(small.marginLeftPt + 115f, header.x, 0.01f)
        assertEquals(small.headerDistancePt + 7f, header.y, 0.01f)
    }

    /** The column is 450 points wide, from 72 on; the object keeps text 9 points away at its sides. */
    @Test
    fun aTableIsBesideAnObjectWhereItFits() {
        val plain = ParagraphProps()
        val red = 0xFFFF0000.toInt()
        /** Where each row is, by page: from the left and top of the text. */
        fun rows(x: Float, width: Float, rows: Int = 3, high: Float = 60f, kind: TextWrap.Kind = TextWrap.Kind.SQUARE): List<List<Pair<Float, Float>>> {
            val f = WordInline.Floating(null, 100f, high, x, 0f, "column", "paragraph", null, null, false, wrap = TextWrap(kind, TextWrap.Sides.BOTH, 9f, 0f, 9f, 0f))
            val table = WordTable(List(rows) { WordTableRow(listOf(WordTableCell(listOf(para(it + 10, "x", props = plain)), shading = red))) }, listOf(width))
            return WordLayoutEngine(measurer).layout(doc(listOf(para(1, "a", f, props = plain), table))).map { p ->
                p.ops.filterIsInstance<RectOp>().filter { it.color == red }.map { it.x - 72f to it.y - 72f }
            }
        }
        assertEquals("right of it", listOf(listOf(109f to 12f, 109f to 24f, 109f to 36f)), rows(0f, 200f))
        assertEquals("all rows alike, also those below it", List(6) { 109f to 12f + it * 12f }, rows(0f, 200f, rows = 6).single())
        assertEquals("where it is already", listOf(0f to 12f, 0f to 24f, 0f to 36f), rows(350f, 200f).single())
        assertEquals("closer than text may be", listOf(250f to 12f, 250f to 24f, 250f to 36f), rows(150f, 200f).single())
        assertEquals("below when too wide", listOf(0f to 60f, 0f to 72f, 0f to 84f), rows(0f, 400f).single())
        assertEquals("below when nothing may be beside", listOf(0f to 72f, 0f to 84f, 0f to 96f), rows(0f, 200f, kind = TextWrap.Kind.TOP_AND_BOTTOM).single())
        val long = rows(0f, 200f, rows = 30)
        assertEquals("each row once", 30, long.sumOf { it.size })
        assertEquals("in its place on the next page", listOf(109f, 0f), long.map { page -> page.map { it.first }.distinct().single() })
    }

    @Test
    fun textOfABoxIsInsideItAndTurnsWithIt() {
        fun ops(rotation: Float, anchor: VAlign): Page {
            val box = WordTextBox(0f, 0f, 200f, 60f, rotation, 10f, 5f, 10f, 5f, anchor)
            val drawing = WordDrawing(listOf(WordShapes(0f, 0f, Diagram(200f * 12700, 60f * 12700, emptyList()), box, listOf(para(-1, "hộp", props = ParagraphProps())))))
            val f = WordInline.Floating(null, 200f, 60f, 100f, 50f, "page", "page", null, null, false, drawing = drawing)
            return WordLayoutEngine(measurer).layout(doc(listOf(para(1, "a", f)))).single()
        }
        fun text(p: Page) = p.ops.filterIsInstance<RectOp>().last()
        assertEquals(110f to 55f, text(ops(0f, VAlign.TOP)).let { it.x to it.y })
        assertEquals("in the middle", 74f, text(ops(0f, VAlign.CENTER)).y, 0.01f)
        assertEquals("at the bottom", 93f, text(ops(0f, VAlign.BOTTOM)).y, 0.01f)
        assertEquals(Stance(0, Turn(90f, 200f, 80f)), text(ops(90f, VAlign.TOP)).stance)
    }

    /** Edit sessions give the same shapes for each version of a document. */
    private val diagrams = HashMap<Pair<Float, Float>, Diagram>()

    /** Boxes with room for lines of 4 or 2 characters, that [blocks] run through, each in a paragraph of its own. */
    private fun linked(blocks: List<WordBlock>, vararg sizes: Pair<Float, Float>): List<WordBlock> {
        val boxes = sizes.map { (w, h) -> WordTextBox(0f, 0f, w, h, 0f, 10f, 5f, 10f, 5f) }
        val chain = WordChain(blocks, boxes)
        return boxes.mapIndexed { i, box ->
            val shapes = WordShapes(0f, 0f, diagrams.getOrPut(box.widthPt to box.heightPt) { Diagram(box.widthPt * 12700, box.heightPt * 12700, emptyList()) }, box, if (i == 0) blocks else emptyList())
            shapes.link = WordLink(chain, i)
            val f = WordInline.Floating(null, box.widthPt, box.heightPt, 100f, 50f, "page", "page", null, null, false, drawing = WordDrawing(listOf(shapes)))
            para(100 + i, "a", f, props = ParagraphProps(pageBreakBefore = i > 0))
        }
    }

    @Test
    fun textRunsThroughLinkedBoxes() {
        fun inside(blocks: List<WordBlock>) = WordLayoutEngine(measurer).layout(doc(blocks)).map { p -> p.ops.filterIsInstance<RectOp>().drop(1) }
        val plain = ParagraphProps()
        // 11 lines: 4, 4 and the rest, each part from the top of its box.
        val same = inside(linked(listOf(para(1, "x".repeat(40), props = plain)), 200f to 60f, 200f to 60f, 200f to 60f))
        assertEquals(listOf(listOf(0f to 4f), listOf(4f to 8f), listOf(8f to 11f)), same.map { ops -> ops.map { it.w to it.h } })
        assertEquals(listOf(55f, 55f, 55f), same.map { it.single().y })
        // In a narrower box what is left is broken into lines anew: 32 of 40 characters, 2 on a line.
        val narrow = inside(linked(listOf(para(1, "x".repeat(40), props = plain)), 200f to 40f, 110f to 60f))
        assertEquals(listOf(0f to 2f, 2f to 19f), narrow.map { it.single().let { o -> o.w to o.h } })
        // The number of the page a box is on, also where all pages have the same boxes.
        val field = WordParagraph(listOf(WordInline.Field(FieldType.PAGE, RunProps())), plain)
        val pages = WordLayoutEngine(measurer).layout(doc(listOf(para(1, "a"), para(2, "b", props = ParagraphProps(pageBreakBefore = true))), header = linked(listOf(field), 200f to 60f, 200f to 60f)))
        assertEquals(listOf("[1]", "[2]"), pages.map { p -> listOf("[1]", "[2]").single { n -> p.ops.any { it is RectOp && it.color == n.hashCode() } } })
        // A single line is not left behind, and rows of tables stay whole.
        val few = inside(linked(listOf(para(1, "x".repeat(8), props = plain), para(2, "y".repeat(8), props = plain)), 200f to 60f, 200f to 60f))
        assertEquals(listOf(listOf("x".repeat(8)), listOf("y".repeat(8))).map { l -> l.map { it.hashCode() } }, few.map { ops -> ops.map { it.color } })
        val table = WordTable(List(3) { r -> WordTableRow(listOf(WordTableCell(listOf(para(r, "xxxx", props = plain)), marginLeftPt = 0f, marginRightPt = 0f)), 24f) }, listOf(180f))
        assertEquals(listOf(2, 1), inside(linked(listOf(table), 200f to 60f, 200f to 60f)).map { it.size })
        // Boxes that hold nothing more are empty.
        assertEquals(listOf(1, 0), inside(linked(listOf(para(1, "x", props = plain)), 200f to 60f, 200f to 60f)).map { it.size })
    }

    @Test
    fun editingTextOfLinkedBoxesLaysOutAllOfThem() {
        val engine = WordLayoutEngine(measurer)
        fun version(n: Int) = doc(linked(listOf(para(1, "x".repeat(n))), 200f to 60f, 200f to 60f))
        engine.layout(version(20))
        for (n in listOf(24, 10, 30)) assertEquals(fresh(version(n)), shown(engine.layout(version(n))))
    }

    @Test
    fun objectsAreDrawnInTheirOrder() {
        fun f(x: Float, order: Long) = WordInline.Floating(null, 50f, 50f, x, 0f, "page", "page", null, null, false, order = order)
        val page = WordLayoutEngine(measurer).layout(doc(listOf(para(1, "a", f(1f, 9), f(2f, 3)), para(2, "b", f(3f, 5))))).single()
        assertEquals(listOf(2f, 3f, 1f), page.ops.filterIsInstance<ImageOp>().map { it.x })
    }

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

    /** Lines above and below the paragraph a picture is anchored in go around it, on the page it is on. */
    @Test
    fun linesBesideAPictureAreShorter() {
        fun page(picture: WordInline.Floating?) = WordLayoutEngine(measurer).layout(
            doc(List(12) { i -> WordParagraph(listOf(text("chữ ".repeat(9))) + listOfNotNull(picture.takeIf { i == 3 }), ParagraphProps(), source = i) }),
        )
        fun tops(pages: List<Page>) = pages[0].ops.filterIsInstance<RectOp>().map { it.y }
        fun square(y: Float, kind: TextWrap.Kind) = WordInline.Floating(null, 225f, 100f, 0f, y, "column", "margin", null, null, false, wrap = TextWrap(kind))
        val plain = tops(page(null))
        assertEquals(listOf(0f, 48f, 96f), plain.take(3).map { it - plain[0] })
        // One line of ten characters, then lines of five beside the picture: seven for 36 of them.
        val around = tops(page(square(60f, TextWrap.Kind.SQUARE)))
        assertEquals(plain.take(2), around.take(2))
        assertEquals(listOf(0f, 48f, 132f), around.take(3).map { it - around[0] })
        // The second paragraph has its first line above the picture, and the others below it.
        val below = tops(page(square(60f, TextWrap.Kind.TOP_AND_BOTTOM)))
        assertEquals(listOf(0f, 48f, 160f, 196f), below.take(4).map { it - below[0] })
    }

    /** Where the second paragraph starts, after one of 36 characters beside an object of 360 by 96 points. */
    private fun second(wrap: TextWrap): Float {
        val f = WordInline.Floating(null, 360f, 96f, 0f, 0f, "column", "margin", null, null, false, wrap = wrap)
        val pages = WordLayoutEngine(measurer).layout(doc(List(2) { i -> WordParagraph(listOf(text("chữ ".repeat(9))) + listOfNotNull(f.takeIf { i == 0 }), ParagraphProps(), source = i) }))
        return pages[0].ops.filterIsInstance<RectOp>().let { it[1].y - it[0].y }
    }

    @Test
    fun linesFollowTheOutlineOfAnObject() {
        fun points(vararg p: Float) = p.toList().chunked(2) { (x, y) -> WrapPoint(x, y) }
        // Beside the frame there is room for two characters in each of eight lines.
        assertEquals(132f, second(TextWrap(TextWrap.Kind.TIGHT)))
        // An L leaves room for six beside its upper half.
        val l = points(0f, 0f, 0.5f, 0f, 0.5f, 0.5f, 1f, 0.5f, 1f, 1f, 0f, 1f)
        assertEquals(108f, second(TextWrap(TextWrap.Kind.TIGHT, outline = l)))
        // A U has room for four in it, that only text going through it uses.
        val u = points(0f, 0f, 0.25f, 0f, 0.25f, 0.5f, 0.75f, 0.5f, 0.75f, 0f, 1f, 0f, 1f, 1f, 0f, 1f)
        assertEquals(132f, second(TextWrap(TextWrap.Kind.TIGHT, outline = u)))
        assertEquals(108f, second(TextWrap(TextWrap.Kind.THROUGH, outline = u)))
        // A band at the foot, that sticks out of the frame: six lines above it, of which four are used.
        assertEquals(48f, second(TextWrap(TextWrap.Kind.TIGHT, outline = points(0f, 0.75f, 1.5f, 0.75f, 1.5f, 1f, 0f, 1f))))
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
                4, 5 -> if (seed % 2 == 0) para(nextId++, words(), if (rnd.nextInt(3) == 0) textBox(rnd) else picture(rnd)) else para(nextId++, words())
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
