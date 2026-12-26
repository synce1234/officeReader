package com.officeviewer.ui.word

import androidx.compose.ui.geometry.Rect
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.graphics.toArgb
import androidx.compose.ui.text.AnnotatedString
import androidx.compose.ui.text.Placeholder
import androidx.compose.ui.text.PlaceholderVerticalAlign
import androidx.compose.ui.text.SpanStyle
import androidx.compose.ui.text.TextLayoutResult
import androidx.compose.ui.text.TextMeasurer
import androidx.compose.ui.text.TextStyle
import androidx.compose.ui.text.font.FontStyle
import androidx.compose.ui.text.font.FontWeight
import androidx.compose.ui.text.style.BaselineShift
import androidx.compose.ui.text.style.LineHeightStyle
import androidx.compose.ui.text.style.TextAlign
import androidx.compose.ui.text.style.TextDecoration
import androidx.compose.ui.text.style.TextGeometricTransform
import androidx.compose.ui.text.style.TextIndent
import androidx.compose.ui.unit.Constraints
import androidx.compose.ui.unit.TextUnit
import androidx.compose.ui.unit.sp
import com.officeviewer.OfficeFonts
import com.officeviewer.model.ChangeKind
import com.officeviewer.model.LinkTarget
import com.officeviewer.model.BorderLine
import com.officeviewer.model.Chart
import com.officeviewer.model.Diagram
import com.officeviewer.model.FieldType
import com.officeviewer.model.HAlign
import com.officeviewer.model.ImageData
import com.officeviewer.model.LineRule
import com.officeviewer.model.ParagraphProps
import com.officeviewer.model.RunProps
import com.officeviewer.model.TabAlign
import com.officeviewer.model.TabStop
import com.officeviewer.model.VAlign
import com.officeviewer.model.VMerge
import com.officeviewer.model.VertAlign
import com.officeviewer.model.WordBlock
import com.officeviewer.model.WordChange
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.WordTable
import com.officeviewer.model.WordTableCell
import com.officeviewer.model.PageSetup
import java.util.IdentityHashMap
import kotlin.math.ceil
import kotlin.math.max
import kotlin.math.min
import kotlin.math.roundToInt

/** Text is measured with 1pt = [U] pixels so that font metrics are not rounded at tiny sizes. */
internal const val U = 4f

/** Something drawn on a page. Coordinates are in points from the page's top-left corner. */
internal sealed interface PageOp {
    fun moved(dx: Float, dy: Float): PageOp
}

internal data class RectOp(
    val x: Float,
    val y: Float,
    val w: Float,
    val h: Float,
    val color: Int,
    /** Ids of the tracked changes of the table cell it is behind. */
    val changes: List<Int> = emptyList(),
) : PageOp {
    override fun moved(dx: Float, dy: Float) = copy(x = x + dx, y = y + dy)
}

internal data class LineOp(
    val x1: Float,
    val y1: Float,
    val x2: Float,
    val y2: Float,
    val width: Float,
    val color: Int,
    val dashed: Boolean,
) : PageOp {
    override fun moved(dx: Float, dy: Float) = copy(x1 = x1 + dx, y1 = y1 + dy, x2 = x2 + dx, y2 = y2 + dy)
}

/** A picture, or a [chart] / [diagram] when [image] is null. */
internal data class ImageOp(
    val x: Float,
    val y: Float,
    val w: Float,
    val h: Float,
    val image: ImageData?,
    val chart: Chart? = null,
    val diagram: Diagram? = null,
) : PageOp {
    override fun moved(dx: Float, dy: Float) = copy(x = x + dx, y = y + dy)
}

/** A tab leader drawn inside [rect] (layout units). */
internal class Leader(val rect: Rect, val char: Char)

/**
 * Lines of a measured paragraph. The layout's top-left sits at ([x], [y]); only the band
 * [clipTop]..[clipBottom] (points, relative to the layout top) is visible on this page.
 */
internal data class TextOp(
    val layout: TextLayoutResult,
    val x: Float,
    val y: Float,
    val clipTop: Float,
    val clipBottom: Float,
    val images: List<Pair<Rect, ImageData>>,
    val leaders: List<Leader>,
    /** Charts in the text flow, placed like [images]. */
    val charts: List<Pair<Rect, Chart>> = emptyList(),
    /** SmartArt diagrams in the text flow, placed like [images]. */
    val diagrams: List<Pair<Rect, Diagram>> = emptyList(),
    /** Hyperlinks: character ranges of [layout] and where they go. */
    val links: List<Pair<IntRange, LinkTarget>> = emptyList(),
    /** Comments: character ranges of [layout] and the indices into [WordDocument.comments]. */
    val comments: List<Pair<IntRange, List<Int>>> = emptyList(),
    /** Bookmarks that start at the top of this op. */
    val bookmarks: List<String> = emptyList(),
    /** Offsets of [layout] where a tab is; like pictures, it is an object character in the text. */
    val tabs: Set<Int> = emptySet(),
    /** Part of a header or footer, which every page repeats. */
    val repeated: Boolean = false,
    /** The paragraph of the file these lines are of; see [WordParagraph.source]. */
    val source: Int? = null,
) : PageOp {
    override fun moved(dx: Float, dy: Float) = copy(x = x + dx, y = y + dy)
}

internal class Page(
    val widthPt: Float,
    val heightPt: Float,
    /** Drawn before the text: pictures placed behind text. */
    val behind: List<PageOp>,
    val ops: List<PageOp>,
) {
    val images: List<ImageData> = (behind + ops).flatMap { op ->
        when (op) {
            is ImageOp -> listOfNotNull(op.image) + op.diagram?.images().orEmpty()
            is TextOp -> op.images.map { it.second } + op.diagrams.flatMap { it.second.images() }
            else -> emptyList()
        }
    }.distinct()
}

/**
 * Lays a [WordDocument] out into pages, as Word's print layout does.
 *
 * An engine remembers the last document it laid out. Given the next version of it, it measures only
 * the blocks that changed, keeps the pages before the first of them, and stops as soon as the rest
 * falls where it did before. The result is the same as that of a new engine; pages that did not
 * change are the very same objects.
 */
internal class WordLayoutEngine(private val measurer: ParagraphMeasurer) {
    private lateinit var doc: WordDocument
    private var pg = PageSetup()
    private var contentWidth = 0f

    private var pageNumber = 1
    private var numPages = 1

    private class Floating(val f: WordInline.Floating, val paraTop: Float)

    /** Laid-out blocks; [notes] are the footnotes they refer to. */
    private class Stack(val ops: List<PageOp>, val floats: List<Floating>, val height: Float, val notes: List<Int> = emptyList())

    // ------------------------------------------------------------------ what is remembered

    /** Measurements used for one block, for as long as it does not change. */
    private class Memo {
        val paras = HashMap<ParaKey, Para>(2)
        var rows: List<RowBox>? = null
    }

    private class ParaKey(val p: WordParagraph, val width: Float) {
        private val hash = p.contentHash() * 31 + width.hashCode()
        override fun hashCode() = hash
        override fun equals(other: Any?) = other is ParaKey && hash == other.hash && width == other.width && p.sameAs(other.p)
    }

    /** What a page was filled with, headers and footers left out. */
    private class RawPage(val behind: List<PageOp>, val ops: List<PageOp>, val front: List<PageOp>)

    /** How far the pages were filled where a block starts. */
    private class Mark(
        val page: Int,
        val y: Float,
        val hasContent: Boolean,
        val behind: Int,
        val ops: Int,
        val front: Int,
        val notes: List<Int>,
        val notesH: Float,
    ) {
        /** Whether what follows here falls as it did after [o]. */
        fun continuesLike(o: Mark) = y == o.y && hasContent == o.hasContent && (page == 0) == (o.page == 0) &&
            notesH == o.notesH && notes == o.notes
    }

    /** One finished layout. */
    private class Run(
        val doc: WordDocument,
        val bodyTop: Float,
        val bodyBottom: Float,
        /** The blocks of the text; null stands for the rule above the endnotes. */
        val units: List<WordBlock?>,
        val memos: List<Memo>,
        /** Where each unit starts, and at the end where the last one ends. */
        val marks: List<Mark>,
        val raw: List<RawPage>,
        val pages: List<Page>,
    )

    private var last: Run? = null

    /** Measurements of headers, footers and footnotes, which are few and do not change while editing. */
    private var fixed = Memo()

    /** Measurements of the blocks replaced, for those that only moved and for the rest of a changed table. */
    private val pool = HashMap<ParaKey, Para>()

    /** Where [measure] keeps what it measures. */
    private var memo = fixed

    /** Paragraphs measured for the last layout; for tests and benchmarks. */
    var measured = 0
        private set

    private fun measure(p: WordParagraph, width: Float): Para {
        // Page numbers differ from page to page.
        if (p.inlines.any { it is WordInline.Field }) return measureNow(p, width)
        val key = ParaKey(p, width)
        return memo.paras.getOrPut(key) { pool[key] ?: measureNow(p, width) }
    }

    private fun measureNow(p: WordParagraph, width: Float): Para {
        measured++
        return measurer.measure(p, width, doc.defaultTabPt, pageNumber, numPages)
    }

    // ------------------------------------------------------------------ pages

    private val raw = ArrayList<RawPage>()
    private var behind = ArrayList<PageOp>()
    private var ops = ArrayList<PageOp>()
    private var front = ArrayList<PageOp>()
    private var y = 0f
    private var bodyTop = 0f
    private var bodyBottom = 0f
    private var pageHasContent = false

    /** Footnotes on the page being filled, and the height they take with their separator. */
    private var pageNotes = ArrayList<Int>()
    private var notesH = 0f
    private val noteStacks = HashMap<Int, Stack>()

    private fun noteStack(i: Int): Stack = noteStacks.getOrPut(i) {
        val own = memo
        memo = fixed
        stack(doc.footnotes[i].blocks, contentWidth).also { memo = own }
    }

    /** Height that footnotes [notes] add to the page being filled. */
    private fun notesHeight(notes: List<Int>): Float {
        var h = 0f
        var first = pageNotes.isEmpty()
        for (i in notes.distinct()) {
            if (i in pageNotes || i !in doc.footnotes.indices) continue
            if (first) h += SEPARATOR_H
            first = false
            h += noteStack(i).height
        }
        return h
    }

    private fun addNotes(notes: List<Int>) {
        if (notes.isEmpty()) return
        notesH += notesHeight(notes)
        for (i in notes) if (i !in pageNotes && i in doc.footnotes.indices) pageNotes.add(i)
    }

    /** A short rule above notes, as Word's separator, in a band [SEPARATOR_H] high that starts at [top]. */
    private fun separator(top: Float): LineOp {
        val y = top + SEPARATOR_H / 2
        return LineOp(pg.marginLeftPt, y, pg.marginLeftPt + min(144f, contentWidth), y, 0.5f, BLACK, false)
    }

    /** Footnotes at the foot of the page, or right under the text when they could not fit. */
    private fun placeNotes() {
        if (pageNotes.isEmpty()) return
        var yy = max(bodyBottom - notesH, y)
        ops.add(separator(yy))
        yy += SEPARATOR_H
        for (i in pageNotes) {
            val s = noteStack(i)
            s.ops.forEach { ops.add(it.moved(pg.marginLeftPt, yy)) }
            yy += s.height
        }
        pageNotes = ArrayList()
        notesH = 0f
    }

    private fun newPage() {
        placeNotes()
        raw.add(RawPage(behind, ops, front))
        behind = ArrayList()
        ops = ArrayList()
        front = ArrayList()
        y = bodyTop
        pageHasContent = false
        pageNumber = raw.size + 1
    }

    @Synchronized
    fun layout(doc: WordDocument): List<Page> {
        val before = last
        if (before?.doc === doc) return before.pages
        this.doc = doc
        pg = doc.page
        contentWidth = pg.contentWidthPt
        measured = 0
        pageNumber = 1
        numPages = 1
        val sameSetup = before != null && before.doc.page == pg && before.doc.defaultTabPt == doc.defaultTabPt
        if (!sameSetup) fixed = Memo()
        memo = fixed
        val headerH = if (doc.header.isEmpty()) 0f else stack(doc.header, contentWidth).height
        val footerH = if (doc.footer.isEmpty()) 0f else stack(doc.footer, contentWidth).height
        bodyTop = max(pg.marginTopPt, pg.headerDistancePt + headerH)
        bodyBottom = pg.heightPt - max(pg.marginBottomPt, pg.footerDistancePt + footerH)
        if (bodyBottom - bodyTop < 72f) {
            bodyTop = pg.marginTopPt
            bodyBottom = pg.heightPt - pg.marginBottomPt
        }
        val run = try {
            flowAll(before.takeIf { sameSetup })
        } catch (e: Throwable) {
            last = null
            throw e
        } finally {
            pool.clear()
        }
        last = run
        return run.pages
    }

    /** Fills the pages with the text, going by [before], the layout of an earlier version, where that still holds. */
    private fun flowAll(before: Run?): Run {
        val units = ArrayList<WordBlock?>(doc.blocks)
        if (doc.endnotes.isNotEmpty()) {
            units.add(null)
            for (note in doc.endnotes) units.addAll(note.blocks)
        }
        val n = units.size
        val old = before?.units.orEmpty()
        fun same(a: WordBlock?, b: WordBlock?) = if (a == null || b == null) a === b else a.sameAs(b)
        val most = min(n, old.size)
        var head = 0
        while (head < most && same(units[head], old[head])) head++
        var tail = 0
        while (tail < most - head && same(units[n - 1 - tail], old[old.size - 1 - tail])) tail++
        val shift = old.size - n

        for (i in head until old.size - tail) pool.putAll(before!!.memos[i].paras)
        val memos = List(n) { i ->
            when {
                i < head -> before!!.memos[i]
                i >= n - tail -> before!!.memos[i + shift]
                else -> Memo()
            }
        }

        // Pages hold their footnotes, and may only be kept while those are the same.
        val sameNotes = before != null && before.doc.footnotes.zip(doc.footnotes).all { (a, b) -> sameBlocks(a.blocks, b.blocks) }
        if (!sameNotes) noteStacks.clear()
        noteStacks.keys.removeAll { it >= doc.footnotes.size }
        val reuse = before?.takeIf { sameNotes && it.bodyTop == bodyTop && it.bodyBottom == bodyBottom }

        val marks = ArrayList<Mark>(n + 1)
        val start = if (reuse == null) 0 else head
        raw.clear()
        if (reuse != null) {
            marks.addAll(reuse.marks.subList(0, start))
            resume(reuse, reuse.marks[start])
        } else {
            behind = ArrayList()
            ops = ArrayList()
            front = ArrayList()
            pageNotes = ArrayList()
            notesH = 0f
            y = bodyTop
            pageHasContent = false
        }
        pageNumber = raw.size + 1

        // Blocks that show their page number hold only on the page they were on.
        val fieldsFrom = units.indexOfLast { it != null && hasFields(listOf(it)) }
        var joined = false
        for (i in start..n) {
            val mark = Mark(raw.size, y, pageHasContent, behind.size, ops.size, front.size, pageNotes.toList(), notesH)
            if (reuse != null && i >= n - tail) {
                val was = reuse.marks[i + shift]
                if (mark.continuesLike(was) && (mark.page == was.page || i > fieldsFrom)) {
                    join(reuse, i + shift, mark, marks)
                    joined = true
                    break
                }
            }
            marks.add(mark)
            if (i < n) {
                memo = memos[i]
                flow(units[i])
            }
        }
        if (!joined) newPage()
        val pages = ArrayList(raw)
        numPages = pages.size
        memo = fixed
        return Run(doc, bodyTop, bodyBottom, units, memos, marks, pages, finish(pages, reuse))
    }

    /** Takes up the layout [from] where it was at [mark]. */
    private fun resume(from: Run, mark: Mark) {
        raw.addAll(from.raw.subList(0, mark.page))
        val page = from.raw[mark.page]
        behind = ArrayList(page.behind.subList(0, mark.behind))
        ops = ArrayList(page.ops.subList(0, mark.ops))
        front = ArrayList(page.front.subList(0, mark.front))
        pageNotes = ArrayList(mark.notes)
        notesH = mark.notesH
        y = mark.y
        pageHasContent = mark.hasContent
    }

    /** Ends the layout, now at [at], with all that [from] has from its unit [unit] on. */
    private fun join(from: Run, unit: Int, at: Mark, marks: MutableList<Mark>) {
        val was = from.marks[unit]
        val page = from.raw[was.page]
        fun unchanged(now: List<PageOp>, then: List<PageOp>, count: Int) =
            now.size == count && now.indices.all { now[it] === then[it] }
        if (unchanged(behind, page.behind, was.behind) && unchanged(ops, page.ops, was.ops) && unchanged(front, page.front, was.front)) {
            raw.add(page)
        } else {
            raw.add(
                RawPage(
                    behind + page.behind.drop(was.behind),
                    ops + page.ops.drop(was.ops),
                    front + page.front.drop(was.front),
                ),
            )
        }
        raw.addAll(from.raw.subList(was.page + 1, from.raw.size))
        behind = ArrayList()
        ops = ArrayList()
        front = ArrayList()
        pageNotes = ArrayList()
        notesH = 0f
        val pages = at.page - was.page
        for (i in unit until from.marks.size) {
            val m = from.marks[i]
            val here = m.page == was.page
            marks.add(
                if (pages == 0 && (!here || (at.behind == was.behind && at.ops == was.ops && at.front == was.front))) m
                else Mark(
                    m.page + pages, m.y, m.hasContent,
                    if (here) m.behind + at.behind - was.behind else m.behind,
                    if (here) m.ops + at.ops - was.ops else m.ops,
                    if (here) m.front + at.front - was.front else m.front,
                    m.notes, m.notesH,
                ),
            )
        }
    }

    /** The pages of [raw] with headers and footers, taken from [before] where they are the same. */
    private fun finish(raw: List<RawPage>, before: Run?): List<Page> {
        val numbered = hasFields(doc.header) || hasFields(doc.footer)
        val same = before != null && sameBlocks(before.doc.header, doc.header) && sameBlocks(before.doc.footer, doc.footer) &&
            (before.raw.size == raw.size || (!hasFields(doc.header, FieldType.NUM_PAGES) && !hasFields(doc.footer, FieldType.NUM_PAGES)))
        val kept = IdentityHashMap<RawPage, Int>()
        if (same) before!!.raw.forEachIndexed { i, r -> kept[r] = i }

        val fixedHeader = if (hasFields(doc.header)) null else stack(doc.header, contentWidth)
        val fixedFooter = if (hasFields(doc.footer)) null else stack(doc.footer, contentWidth)
        return raw.mapIndexed { i, page ->
            kept[page]?.let { if (it == i || !numbered) return@mapIndexed before!!.pages[it] }
            pageNumber = i + 1
            val extraBehind = ArrayList<PageOp>()
            val headerOps = ArrayList<PageOp>()
            val footerOps = ArrayList<PageOp>()
            var extra = headerOps
            fun place(s: Stack, top: Float) {
                s.ops.forEach { op ->
                    val moved = op.moved(pg.marginLeftPt, top)
                    extra.add(if (moved is TextOp) moved.copy(repeated = true) else moved)
                }
                s.floats.forEach { f ->
                    val op = resolveFloat(f.f, top + f.paraTop)
                    if (f.f.behindText) extraBehind.add(op) else extra.add(op)
                }
            }
            if (doc.header.isNotEmpty()) place(fixedHeader ?: stack(doc.header, contentWidth), pg.headerDistancePt)
            if (doc.footer.isNotEmpty()) {
                extra = footerOps
                val s = fixedFooter ?: stack(doc.footer, contentWidth)
                place(s, pg.heightPt - pg.footerDistancePt - s.height)
            }
            // Ops run in reading order: header, body, footer.
            Page(pg.widthPt, pg.heightPt, extraBehind + page.behind, headerOps + page.ops + page.front + footerOps)
        }
    }

    /** Whether [blocks] show a page number, or a field of [type] when given. */
    private fun hasFields(blocks: List<WordBlock>, type: FieldType? = null): Boolean = blocks.any { b ->
        when (b) {
            is WordParagraph -> b.inlines.any { it is WordInline.Field && (type == null || it.type == type) }
            is WordTable -> b.rows.any { r -> r.cells.any { hasFields(it.blocks, type) } }
        }
    }

    // ------------------------------------------------------------------ flow

    private fun flow(b: WordBlock?) {
        when (b) {
            null -> {
                // Endnotes follow the text after a separator, as Word places them at the end of the document.
                if (pageHasContent && y + SEPARATOR_H > bodyBottom - notesH) newPage()
                ops.add(separator(y))
                y += SEPARATOR_H
                pageHasContent = true
            }
            is WordParagraph -> flowParagraph(b)
            is WordTable -> flowTable(b)
        }
    }

    private fun flowParagraph(p: WordParagraph) {
        if (p.props.pageBreakBefore && pageHasContent) newPage()
        val m = measure(p, contentWidth)
        // Word drops the space before a paragraph that starts a page after a natural break.
        val naturalTop = !pageHasContent && raw.isNotEmpty() && !p.props.pageBreakBefore
        if (!naturalTop) y += p.props.spaceBeforePt
        val lines = m.lineCount
        var line = 0
        var first = true
        while (line < lines) {
            // Lines that refer to footnotes must leave room for them at the foot of the page.
            val avail = bodyBottom - notesH - y
            var k = line
            while (k < lines && m.lineBottom(k) - m.lineTop(line) + notesHeight(m.notesIn(line, k + 1)) <= avail + 0.01f) k++
            if (k < lines) {
                // Widow and orphan control: never leave one line behind or carry one line over.
                if (line == 0 && k == 1 && lines > 1) {
                    k = 0
                } else if (lines - k == 1 && k - line >= 2) {
                    k--
                }
            }
            if (k == line) {
                if (!pageHasContent) {
                    k = line + 1 // taller than a page: place it anyway
                } else {
                    newPage()
                    continue
                }
            }
            placeSlice(m, line, k, first)
            first = false
            line = k
            if (line < lines) newPage()
        }
        y += p.props.spaceAfterPt
    }

    private fun placeSlice(m: Para, from: Int, to: Int, first: Boolean) {
        val h = m.lineBottom(to - 1) - m.lineTop(from)
        m.props.shading?.let {
            ops.add(
                RectOp(
                    pg.marginLeftPt + m.props.indentLeftPt, y,
                    contentWidth - m.props.indentLeftPt - m.props.indentRightPt, h, it,
                ),
            )
        }
        ops.add(m.op(pg.marginLeftPt, y, from, to))
        addNotes(m.notesIn(from, to))
        if (first) {
            for (f in m.floats) {
                val op = resolveFloat(f, y)
                if (f.behindText) behind.add(op) else front.add(op)
            }
        }
        y += h
        pageHasContent = true
    }

    private fun flowTable(t: WordTable) {
        val rows = memo.rows ?: layoutTable(t, contentWidth).also { if (!hasFields(listOf(t))) memo.rows = it }
        for (row in rows) {
            if (y + row.height + notesHeight(row.notes) > bodyBottom - notesH + 0.01f && pageHasContent) newPage()
            row.ops.forEach { ops.add(it.moved(pg.marginLeftPt, y)) }
            addNotes(row.notes)
            row.floats.forEach { f ->
                val op = resolveFloat(f.f, y + f.paraTop)
                if (f.f.behindText) behind.add(op) else front.add(op)
            }
            y += row.height
            pageHasContent = true
        }
    }

    private fun resolveFloat(f: WordInline.Floating, paraTop: Float): ImageOp {
        val (baseX, areaW) = when (f.hRelative) {
            "page" -> 0f to pg.widthPt
            "leftMargin" -> 0f to pg.marginLeftPt
            "rightMargin" -> (pg.widthPt - pg.marginRightPt) to pg.marginRightPt
            else -> pg.marginLeftPt to contentWidth
        }
        val x = when (f.hAlign) {
            "left" -> baseX
            "center" -> baseX + (areaW - f.widthPt) / 2
            "right" -> baseX + areaW - f.widthPt
            else -> baseX + f.xPt
        }
        val (baseY, areaH) = when (f.vRelative) {
            "page" -> 0f to pg.heightPt
            "margin" -> pg.marginTopPt to pg.contentHeightPt
            "topMargin" -> 0f to pg.marginTopPt
            "bottomMargin" -> (pg.heightPt - pg.marginBottomPt) to pg.marginBottomPt
            else -> paraTop to 0f
        }
        val yy = when (f.vAlign) {
            "top" -> baseY
            "center" -> baseY + (areaH - f.heightPt) / 2
            "bottom" -> baseY + areaH - f.heightPt
            else -> baseY + f.yPt
        }
        return ImageOp(x, yy, f.widthPt, f.heightPt, f.image, f.chart, f.diagram)
    }

    // ------------------------------------------------------------------ unpaginated stacks (cells, headers)

    private fun stack(blocks: List<WordBlock>, width: Float): Stack {
        var yy = 0f
        val out = ArrayList<PageOp>()
        val floats = ArrayList<Floating>()
        val notes = ArrayList<Int>()
        for (b in blocks) {
            when (b) {
                is WordParagraph -> {
                    yy += b.props.spaceBeforePt
                    val m = measure(b, width)
                    val h = m.height
                    b.props.shading?.let {
                        out.add(RectOp(b.props.indentLeftPt, yy, width - b.props.indentLeftPt - b.props.indentRightPt, h, it))
                    }
                    if (m.lineCount > 0) out.add(m.op(0f, yy, 0, m.lineCount))
                    m.floats.forEach { floats.add(Floating(it, yy)) }
                    notes.addAll(m.notesIn(0, m.lineCount))
                    yy += h + b.props.spaceAfterPt
                }
                is WordTable -> for (row in layoutTable(b, width)) {
                    row.ops.forEach { out.add(it.moved(0f, yy)) }
                    row.floats.forEach { floats.add(Floating(it.f, yy + it.paraTop)) }
                    notes.addAll(row.notes)
                    yy += row.height
                }
            }
        }
        return Stack(out, floats, yy, notes)
    }

    // ------------------------------------------------------------------ tables

    private class CellBox(val col: Int, val x: Float, val w: Float, val cell: WordTableCell, val content: Stack?)

    private class RowBox(val height: Float, val ops: List<PageOp>, val floats: List<Floating>, val notes: List<Int> = emptyList())

    private class MergeSpan(val lastRow: Int)

    private fun layoutTable(t: WordTable, avail: Float): List<RowBox> {
        val nCols = max(t.gridColumnsPt.size, t.rows.maxOfOrNull { r -> r.cells.sumOf { it.gridSpan.coerceAtLeast(1) } } ?: 1)
            .coerceAtLeast(1)
        val colX = FloatArray(nCols + 1)
        for (i in 0 until nCols) colX[i + 1] = colX[i] + (t.gridColumnsPt.getOrNull(i) ?: (avail / nCols))
        val tableW = colX[nCols]
        val xOff = when (t.alignment) {
            HAlign.CENTER -> (avail - tableW) / 2
            HAlign.RIGHT -> avail - tableW
            else -> t.indentPt
        }

        val boxes = t.rows.map { row ->
            var c = 0
            row.cells.map { cell ->
                val span = cell.gridSpan.coerceAtLeast(1)
                val c0 = c.coerceAtMost(nCols - 1)
                val c1 = (c + span).coerceIn(c0 + 1, nCols)
                c += span
                val x = colX[c0]
                val w = (colX[c1] - x).coerceAtLeast(1f)
                val content = if (cell.vMerge == VMerge.CONTINUE) {
                    null
                } else {
                    stack(cell.blocks, (w - cell.marginLeftPt - cell.marginRightPt).coerceAtLeast(4f))
                }
                CellBox(c0, x, w, cell, content)
            }
        }

        val heights = FloatArray(t.rows.size) { r ->
            val row = t.rows[r]
            val content = boxes[r].filter { it.cell.vMerge == VMerge.NONE }.maxOfOrNull { it.content?.height ?: 0f } ?: 0f
            val minimum = if (boxes[r].isEmpty()) 0f else max(content, 1f)
            val hPt = row.heightPt
            when {
                hPt != null && row.exactHeight -> hPt
                hPt != null -> max(hPt, minimum)
                else -> minimum
            }
        }

        // Vertically merged cells: find each span and make it tall enough for its content.
        val spans = HashMap<CellBox, MergeSpan>()
        val owner = HashMap<CellBox, CellBox>()
        for (r in boxes.indices) {
            for (b in boxes[r]) {
                if (b.cell.vMerge != VMerge.RESTART) continue
                var last = r
                while (last + 1 < boxes.size) {
                    val next = boxes[last + 1].firstOrNull { it.col == b.col && it.cell.vMerge == VMerge.CONTINUE } ?: break
                    owner[next] = b
                    last++
                }
                spans[b] = MergeSpan(last)
                val total = (r..last).sumOf { heights[it].toDouble() }.toFloat()
                val need = b.content?.height ?: 0f
                if (need > total && !t.rows[last].exactHeight) heights[last] += need - total
            }
        }

        return boxes.mapIndexed { r, rowBoxes ->
            val h = heights[r]
            val out = ArrayList<PageOp>()
            val floats = ArrayList<Floating>()
            val borders = ArrayList<PageOp>()
            for (b in rowBoxes) {
                val x = xOff + b.x
                val src = if (b.cell.vMerge == VMerge.CONTINUE) owner[b] ?: b else b
                val span = spans[src]
                val isFirst = src === b
                val isLast = span == null || span.lastRow == r
                src.cell.shading?.let { out.add(RectOp(x, 0f, b.w, h, it)) }
                if (b.cell.changes.isNotEmpty()) {
                    out.add(RectOp(x, 0f, b.w, h, (b.cell.changeTint() ?: Color.Transparent).toArgb(), b.cell.changes.mapNotNull { it.id }))
                }
                val bd = src.cell.borders
                if (isFirst) edge(borders, bd.top, x, 0f, x + b.w, 0f)
                if (isLast) edge(borders, bd.bottom, x, h, x + b.w, h)
                edge(borders, bd.left, x, 0f, x, h)
                edge(borders, bd.right, x + b.w, 0f, x + b.w, h)
                val content = b.content ?: continue
                val cellH = if (span != null) (r..span.lastRow).sumOf { heights[it].toDouble() }.toFloat() else h
                val dy = when (b.cell.vAlign) {
                    VAlign.CENTER -> ((cellH - content.height) / 2).coerceAtLeast(0f)
                    VAlign.BOTTOM -> (cellH - content.height).coerceAtLeast(0f)
                    VAlign.TOP -> 0f
                }
                content.ops.forEach { out.add(it.moved(x + b.cell.marginLeftPt, dy)) }
                content.floats.forEach { floats.add(Floating(it.f, dy + it.paraTop)) }
            }
            RowBox(h, out + borders, floats, rowBoxes.flatMap { it.content?.notes.orEmpty() })
        }
    }

    private fun edge(out: MutableList<PageOp>, line: BorderLine?, x1: Float, y1: Float, x2: Float, y2: Float) {
        if (line == null) return
        out.add(LineOp(x1, y1, x2, y2, max(line.widthPt, 0.25f), line.color, line.dashed))
    }

    companion object {
        const val BLACK = 0xFF000000.toInt()
        /** Word's hyperlink color, for links whose text has no color of its own. */
        const val LINK_BLUE = 0xFF0563C1.toInt()
        const val OBJ = '￼'
        /** Height of the band holding the rule above footnotes and endnotes: one line of 11pt text. */
        const val SEPARATOR_H = 13f
    }
}

/** A measured paragraph, ready to be placed on pages line by line. */
internal abstract class Para(
    val props: ParagraphProps,
    val floats: List<WordInline.Floating>,
    /** Footnotes referred to: the line of each reference and the note's index. */
    private val notes: List<Pair<Int, Int>>,
) {
    abstract val lineCount: Int
    abstract fun lineTop(i: Int): Float
    abstract fun lineBottom(i: Int): Float

    /** Lines [fromLine] until [toLine], with the first of them at ([x], [y]). */
    abstract fun op(x: Float, y: Float, fromLine: Int, toLine: Int): PageOp

    val height get() = if (lineCount == 0) 0f else lineBottom(lineCount - 1)

    /** Footnotes referred to from lines [from] until [to]. */
    fun notesIn(from: Int, to: Int): List<Int> =
        if (notes.isEmpty()) emptyList() else notes.filter { it.first in from until to }.map { it.second }
}

/** Breaks a paragraph into lines [width] points wide; page fields show [pageNumber] and [numPages]. */
internal fun interface ParagraphMeasurer {
    fun measure(p: WordParagraph, width: Float, defaultTabPt: Float, pageNumber: Int, numPages: Int): Para
}

/** Measures paragraphs as they are drawn. */
internal class TextParagraphMeasurer(private val measurer: TextMeasurer) : ParagraphMeasurer {

    private class TextPara(
        val layout: TextLayoutResult,
        val boxLeft: Float,
        val images: List<Pair<Int, ImageData>>,
        val leaders: List<Pair<Int, Char>>,
        floats: List<WordInline.Floating>,
        props: ParagraphProps,
        val charts: List<Pair<Int, Chart>> = emptyList(),
        val diagrams: List<Pair<Int, Diagram>> = emptyList(),
        val links: List<Pair<IntRange, LinkTarget>> = emptyList(),
        val comments: List<Pair<IntRange, List<Int>>> = emptyList(),
        val bookmarks: List<String> = emptyList(),
        val tabs: Set<Int> = emptySet(),
        notes: List<Pair<Int, Int>> = emptyList(),
        val source: Int? = null,
    ) : Para(props, floats, notes) {
        override val lineCount get() = layout.lineCount

        override fun lineTop(i: Int) = layout.getLineTop(i) / U
        override fun lineBottom(i: Int) = layout.getLineBottom(i) / U
        override fun op(x: Float, y: Float, fromLine: Int, toLine: Int): TextOp {
            val rects = layout.placeholderRects
            return TextOp(
                layout = layout,
                x = x + boxLeft,
                y = y - lineTop(fromLine),
                clipTop = lineTop(fromLine),
                clipBottom = lineBottom(toLine - 1),
                images = images.mapNotNull { (i, img) -> rects.getOrNull(i)?.let { it to img } },
                leaders = leaders.mapNotNull { (i, c) -> rects.getOrNull(i)?.let { Leader(it, c) } },
                charts = charts.mapNotNull { (i, c) -> rects.getOrNull(i)?.let { it to c } },
                diagrams = diagrams.mapNotNull { (i, d) -> rects.getOrNull(i)?.let { it to d } },
                links = links,
                comments = comments,
                bookmarks = if (fromLine == 0) bookmarks else emptyList(),
                tabs = tabs,
                source = source,
            )
        }
    }

    private sealed interface Slot {
        val offset: Int
    }

    private class TabSlot(override val offset: Int, val heightPt: Float) : Slot

    /** Room in the line for a picture, or for a [chart] when [image] is null. */
    private class ImageSlot(
        override val offset: Int,
        val image: ImageData?,
        val w: Float,
        val h: Float,
        val chart: Chart? = null,
        val diagram: Diagram? = null,
    ) : Slot

    override fun measure(p: WordParagraph, width: Float, defaultTabPt: Float, pageNumber: Int, numPages: Int): Para {
        val props = p.props
        val b = AnnotatedString.Builder()
        val slots = ArrayList<Slot>()
        val floats = ArrayList<WordInline.Floating>()
        var maxSize = 0f
        var minSize = Float.MAX_VALUE
        var mainFont: String? = null
        var hasImage = false
        val links = ArrayList<Pair<IntRange, LinkTarget>>()
        val comments = ArrayList<Pair<IntRange, List<Int>>>()
        val notes = ArrayList<Pair<Int, Int>>()

        fun append(text: String, rp: RunProps) {
            if (rp.hidden || text.isEmpty()) return
            val begin = b.length
            val t = if (rp.allCaps) text.uppercase() else text
            maxSize = max(maxSize, rp.sizePt)
            minSize = min(minSize, rp.sizePt)
            if (mainFont == null && t.isNotBlank()) mainFont = rp.fontFamily
            b.pushStyle(spanStyle(rp))
            var start = 0
            for (i in t.indices) {
                if (t[i] != '\t') continue
                if (i > start) b.append(t, start, i)
                slots.add(TabSlot(b.length, rp.sizePt * 0.7f))
                b.append(WordLayoutEngine.OBJ)
                start = i + 1
            }
            if (start < t.length) b.append(t, start, t.length)
            b.pop()
            for (c in rp.formatChanges) b.markChange(begin, c)
            rp.change?.let { b.markChange(begin, it) }
            rp.link?.let { link ->
                val last = links.lastOrNull()
                if (last != null && last.second == link && last.first.last + 1 == begin) {
                    links[links.size - 1] = last.first.first until b.length to link
                } else {
                    links.add(begin until b.length to link)
                }
            }
            if (rp.comments.isNotEmpty()) {
                val last = comments.lastOrNull()
                if (last != null && last.second == rp.comments && last.first.last + 1 == begin) {
                    comments[comments.size - 1] = last.first.first until b.length to rp.comments
                } else {
                    comments.add(begin until b.length to rp.comments)
                }
            }
        }

        p.listLabel?.let { append(it, p.listLabelRun ?: props.markRun) }
        for (inl in p.inlines) {
            when (inl) {
                is WordInline.Text -> append(inl.text, inl.props)
                is WordInline.Field -> append(
                    if (inl.type == FieldType.PAGE) pageNumber.toString() else numPages.toString(),
                    inl.props,
                )
                is WordInline.Image -> {
                    hasImage = true
                    slots.add(ImageSlot(b.length, inl.image, inl.widthPt.coerceAtLeast(1f), inl.heightPt.coerceAtLeast(1f)))
                    b.append(WordLayoutEngine.OBJ)
                }
                is WordInline.ChartObject -> {
                    hasImage = true
                    slots.add(ImageSlot(b.length, null, inl.widthPt.coerceAtLeast(1f), inl.heightPt.coerceAtLeast(1f), inl.chart))
                    b.append(WordLayoutEngine.OBJ)
                }
                is WordInline.DiagramObject -> {
                    hasImage = true
                    slots.add(ImageSlot(b.length, null, inl.widthPt.coerceAtLeast(1f), inl.heightPt.coerceAtLeast(1f), diagram = inl.diagram))
                    b.append(WordLayoutEngine.OBJ)
                }
                is WordInline.Floating -> floats.add(inl)
                is WordInline.NoteRef -> {
                    inl.footnote?.let { notes.add(b.length to it) }
                    append(inl.text, inl.props)
                }
            }
        }
        val text = b.toAnnotatedString()

        val mark = props.markRun
        val baseSize = if (maxSize > 0f) maxSize else mark.sizePt
        val natural = baseSize * OfficeFonts.lineFactor(mainFont ?: mark.fontFamily)
        val mixedSizes = maxSize > 0f && maxSize > minSize * 1.25f
        val lineHeight: Float? = when (props.lineRule) {
            LineRule.EXACT -> props.lineSpacing
            LineRule.AT_LEAST -> if (hasImage) null else max(props.lineSpacing, natural)
            LineRule.AUTO -> when {
                hasImage -> null
                mixedSizes && props.lineSpacing <= 1.01f -> null
                else -> natural * props.lineSpacing
            }
        }

        val fl = props.firstLinePt
        val boxLeft = props.indentLeftPt + min(fl, 0f)
        val boxWidth = (width - boxLeft - props.indentRightPt).coerceAtLeast(12f)
        val style = TextStyle(
            color = Color(mark.color ?: WordLayoutEngine.BLACK),
            fontSize = baseSize.sp,
            fontFamily = OfficeFonts.resolve(mark.fontFamily).family,
            textAlign = when (props.alignment) {
                HAlign.CENTER -> TextAlign.Center
                HAlign.RIGHT -> TextAlign.Right
                HAlign.JUSTIFY -> TextAlign.Justify
                HAlign.LEFT -> TextAlign.Left
            },
            textIndent = if (fl >= 0f) TextIndent(fl.sp, 0.sp) else TextIndent(0.sp, (-fl).sp),
            lineHeight = lineHeight?.sp ?: TextUnit.Unspecified,
            lineHeightStyle = LineHeightStyle(LineHeightStyle.Alignment.Bottom, LineHeightStyle.Trim.None),
        )
        val constraints = Constraints.fixedWidth((boxWidth * U).roundToInt().coerceAtLeast(1))
        val tabWidths = FloatArray(slots.size)

        fun run(): TextLayoutResult {
            val placeholders = slots.mapIndexed { i, s ->
                val ph = when (s) {
                    is TabSlot -> Placeholder(max(tabWidths[i], 0.01f).sp, s.heightPt.sp, PlaceholderVerticalAlign.AboveBaseline)
                    is ImageSlot -> Placeholder(s.w.sp, s.h.sp, PlaceholderVerticalAlign.AboveBaseline)
                }
                AnnotatedString.Range(ph, s.offset, s.offset + 1)
            }
            return measurer.measure(text, style, placeholders = placeholders, constraints = constraints)
        }

        var layout = run()
        val tabIdx = slots.indices.filter { slots[it] is TabSlot }
        for ((n, i) in tabIdx.withIndex()) {
            val off = slots[i].offset
            val x = boxLeft + layout.getHorizontalPosition(off, true) / U
            val stop = nextStop(x, props, defaultTabPt)
            // Width of the text after this tab, up to the next tab or the end of its line.
            val segEnd = (
                tabIdx.getOrNull(n + 1)?.let { slots[it].offset }
                    ?: layout.getLineEnd(layout.getLineForOffset(off), visibleEnd = true)
                ).coerceIn(off + 1, text.length)
            fun widthTo(end: Int): Float =
                if (end <= off + 1) 0f
                else (layout.getHorizontalPosition(end, true) - layout.getHorizontalPosition(off + 1, true)) / U
            val segW = widthTo(segEnd)
            // A stop at the right margin would make the line exactly as wide as the box;
            // keep a little slack so rounding does not wrap the text after the tab.
            val slack = if (stop.align == TabAlign.LEFT) 0f else 0.5f
            tabWidths[i] = -slack + when (stop.align) {
                TabAlign.LEFT -> stop.positionPt - x
                TabAlign.RIGHT -> stop.positionPt - x - segW
                TabAlign.CENTER -> stop.positionPt - x - segW / 2
                TabAlign.DECIMAL -> {
                    val dot = text.text.substring(off + 1, segEnd).indexOfFirst { it == '.' || it == ',' }
                    stop.positionPt - x - (if (dot >= 0) widthTo(off + 1 + dot) else segW)
                }
            }.coerceAtLeast(0f)
            layout = run()
        }

        val images = slots.mapIndexedNotNull { i, s -> (s as? ImageSlot)?.image?.let { i to it } }
        val charts = slots.mapIndexedNotNull { i, s -> (s as? ImageSlot)?.chart?.let { i to it } }
        val diagrams = slots.mapIndexedNotNull { i, s -> (s as? ImageSlot)?.diagram?.let { i to it } }
        val leaders = slots.mapIndexedNotNull { i, s ->
            if (s !is TabSlot || tabWidths[i] < 2f) return@mapIndexedNotNull null
            val x = boxLeft + layout.getHorizontalPosition(s.offset, true) / U
            nextStop(x, props, defaultTabPt).leader?.let { i to it }
        }
        val tabs = slots.filterIsInstance<TabSlot>().mapTo(HashSet()) { it.offset }
        val noteLines = notes.map { (off, i) -> layout.getLineForOffset(off.coerceAtMost(text.length)) to i }
        return TextPara(layout, boxLeft, images, leaders, floats, props, charts, diagrams, links, comments, p.bookmarks, tabs, noteLines, p.source)
    }

    /** The first tab stop after [x] (points from the content's left edge). */
    private fun nextStop(x: Float, props: ParagraphProps, defaultTabPt: Float): TabStop {
        val eps = 0.5f
        var best: TabStop? = props.tabs.filter { it.positionPt > x + eps }.minByOrNull { it.positionPt }
        // A hanging indent acts as a tab stop for the first line.
        if (props.firstLinePt < 0f && props.indentLeftPt > x + eps) {
            if (best == null || props.indentLeftPt < best.positionPt) best = TabStop(props.indentLeftPt, TabAlign.LEFT)
        }
        if (best != null) return best
        val step = defaultTabPt.takeIf { it > 1f } ?: 36f
        return TabStop(ceil((x + eps) / step) * step, TabAlign.LEFT)
    }
}

/** Colours of tracked changes: green for what was added, red for what was deleted, purple for another look. */
internal fun changeColor(kind: ChangeKind) = when (kind) {
    ChangeKind.INSERTED -> Color(0xFF137333)
    ChangeKind.DELETED -> Color(0xFFC5221F)
    ChangeKind.FORMATTED -> Color(0xFF7B1FA2)
}

/** What is laid over a cell that was added or deleted; deleting it comes after adding it. */
internal fun WordTableCell.changeTint(): Color? {
    val kinds = changes.map { it.kind }
    val kind = if (ChangeKind.DELETED in kinds) ChangeKind.DELETED else if (ChangeKind.INSERTED in kinds) ChangeKind.INSERTED else return null
    return changeColor(kind).copy(alpha = 0.12f)
}

/** Behind text with a tracked change of formatting, whose own colours have to show. */
private val FORMATTED = Color(0x1F7B1FA2)

/** Annotates text laid out with the id of the tracked change it is in. */
internal const val CHANGE = "change"

/** Annotates text laid out that is not in the paragraph's text: what was deleted, and marks of line ends. */
internal const val GONE = "gone"

/** Annotates the text from [begin] on as part of [change]. */
internal fun AnnotatedString.Builder.markChange(begin: Int, change: WordChange) {
    if (change.kind == ChangeKind.DELETED || change.isLineEnd) addStringAnnotation(GONE, "", begin, length)
    change.id?.let { addStringAnnotation(CHANGE, it.toString(), begin, length) }
}

/** How text with [rp] looks, with sizes in points given as sp. */
internal fun spanStyle(rp: RunProps): SpanStyle {
    val font = OfficeFonts.resolve(rp.fontFamily)
    // Links to hidden bookmarks (a table of contents, cross references) look like the text around them, as in Word.
    val link = rp.link
    val linkLook = link != null && !(link is LinkTarget.Bookmark && link.name.startsWith("_"))
    val scripted = rp.vertAlign != VertAlign.BASELINE
    val decorations = listOfNotNull(
        if (rp.underline || linkLook || rp.change?.kind == ChangeKind.INSERTED) TextDecoration.Underline else null,
        if (rp.strike || rp.change?.kind == ChangeKind.DELETED) TextDecoration.LineThrough else null,
    )
    return SpanStyle(
        color = rp.change?.let { changeColor(it.kind) } ?: Color(rp.color ?: if (linkLook) WordLayoutEngine.LINK_BLUE else WordLayoutEngine.BLACK),
        fontSize = (if (scripted) rp.sizePt * 0.65f else rp.sizePt).sp,
        fontWeight = if (rp.bold) FontWeight.Bold else FontWeight.Normal,
        fontStyle = if (rp.italic) FontStyle.Italic else FontStyle.Normal,
        fontFamily = font.family,
        textDecoration = if (decorations.isEmpty()) null else TextDecoration.combine(decorations),
        background = rp.highlight?.let { Color(it) } ?: if (rp.formatChanges.isEmpty()) Color.Unspecified else FORMATTED,
        baselineShift = when (rp.vertAlign) {
            VertAlign.SUPERSCRIPT -> BaselineShift.Superscript
            VertAlign.SUBSCRIPT -> BaselineShift.Subscript
            VertAlign.BASELINE -> null
        },
        textGeometricTransform = if (font.scaleX != 1f) TextGeometricTransform(scaleX = font.scaleX) else null,
    )
}
