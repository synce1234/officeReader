package com.officeviewer.ui.word

import androidx.compose.ui.geometry.Offset
import androidx.compose.ui.geometry.Rect
import androidx.compose.ui.geometry.Size
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.graphics.toArgb
import androidx.compose.ui.text.AnnotatedString
import androidx.compose.ui.text.ParagraphStyle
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
import com.officeviewer.model.PictureLook
import com.officeviewer.model.TabStop
import com.officeviewer.model.TextEffect
import com.officeviewer.model.VAlign
import com.officeviewer.model.VMerge
import com.officeviewer.model.VertAlign
import com.officeviewer.model.WordArt
import com.officeviewer.model.WordBlock
import com.officeviewer.model.WordChain
import com.officeviewer.model.WordChange
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordDrawing
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.WordTable
import com.officeviewer.model.WordTableCell
import com.officeviewer.model.withTextBoxes
import com.officeviewer.model.PageSetup
import java.util.IdentityHashMap
import kotlin.math.ceil
import kotlin.math.cos
import kotlin.math.abs
import kotlin.math.max
import kotlin.math.min
import kotlin.math.roundToInt
import kotlin.math.sin

/** Text is measured with 1pt = [U] pixels so that font metrics are not rounded at tiny sizes. */
internal const val U = 4f

/** Something drawn on a page. Coordinates are in points from the page's top-left corner. */
internal sealed interface PageOp {
    val stance: Stance

    fun moved(dx: Float, dy: Float): PageOp
    fun with(stance: Stance): PageOp
}

/** A turn of [degrees] clockwise about ([x], [y]), in points on the page. */
internal data class Turn(val degrees: Float, val x: Float, val y: Float) {
    /** Where the point now at [p] is without the turn. */
    fun undo(p: Offset) = turned(p, -degrees)
    fun apply(p: Offset) = turned(p, degrees)

    /** The box around [r] once turned. */
    fun apply(r: Rect): Rect {
        val corners = listOf(r.topLeft, r.topRight, r.bottomLeft, r.bottomRight).map { apply(it) }
        return Rect(corners.minOf { it.x }, corners.minOf { it.y }, corners.maxOf { it.x }, corners.maxOf { it.y })
    }

    private fun turned(p: Offset, by: Float): Offset {
        val a = Math.toRadians(by.toDouble())
        val dx = p.x - x
        val dy = p.y - y
        return Offset(x + (dx * cos(a) - dy * sin(a)).toFloat(), y + (dx * sin(a) + dy * cos(a)).toFloat())
    }
}

/** How something is on the page besides its place: turned, and over what has a lower [order] among floating objects. */
internal data class Stance(val order: Long = 0, val turn: Turn? = null) {
    fun moved(dx: Float, dy: Float) = if (turn == null) this else copy(turn = turn.copy(x = turn.x + dx, y = turn.y + dy))

    companion object {
        val PLAIN = Stance()
    }
}

internal data class RectOp(
    val x: Float,
    val y: Float,
    val w: Float,
    val h: Float,
    val color: Int,
    /** Ids of the tracked changes of the table cell it is behind. */
    val changes: List<Int> = emptyList(),
    override val stance: Stance = Stance.PLAIN,
) : PageOp {
    override fun moved(dx: Float, dy: Float) = copy(x = x + dx, y = y + dy, stance = stance.moved(dx, dy))
    override fun with(stance: Stance) = copy(stance = stance)
}

internal data class LineOp(
    val x1: Float,
    val y1: Float,
    val x2: Float,
    val y2: Float,
    val width: Float,
    val color: Int,
    val dashed: Boolean,
    override val stance: Stance = Stance.PLAIN,
) : PageOp {
    override fun moved(dx: Float, dy: Float) = copy(x1 = x1 + dx, y1 = y1 + dy, x2 = x2 + dx, y2 = y2 + dy, stance = stance.moved(dx, dy))
    override fun with(stance: Stance) = copy(stance = stance)
}

/** A picture in a line of text: its room there, in the units of the layout, and how it is shown. */
internal class InlinePicture(val room: Rect, val image: ImageData, val look: PictureLook)

/** A picture in the room it has, or a [chart] / [diagram] when [image] is null. */
internal data class ImageOp(
    val x: Float,
    val y: Float,
    val w: Float,
    val h: Float,
    val image: ImageData?,
    val chart: Chart? = null,
    val diagram: Diagram? = null,
    /** Shapes and text boxes, which are taken apart when they are placed: no page has them. */
    val drawing: WordDrawing? = null,
    override val stance: Stance = Stance.PLAIN,
    /** How [image] is shown. */
    val look: PictureLook = PictureLook.PLAIN,
) : PageOp {
    override fun moved(dx: Float, dy: Float) = copy(x = x + dx, y = y + dy, stance = stance.moved(dx, dy))
    override fun with(stance: Stance) = copy(stance = stance)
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
    val images: List<InlinePicture>,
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
    /** Empty room of the layout above and below the band, in points, for marks that stick out of its lines. */
    val spareAbove: Float = 0f,
    val spareBelow: Float = 0f,
    override val stance: Stance = Stance.PLAIN,
    /** Letters with more to their look than a color: character ranges of [layout] and what that is. */
    val effects: List<Pair<IntRange, TextEffect>> = emptyList(),
    /** For text of WordArt, which an [ArtOp] draws: how that stretches it. */
    val stretch: Stretch? = null,
) : PageOp {
    /** Where [p] on the page is in the text as it is laid out, that is, before it is stretched and turned. */
    fun local(p: Offset): Offset = (stance.turn?.undo(p) ?: p).let { stretch?.undo(it) ?: it }

    /** The box on the page of [r], a box before the text is stretched and turned. */
    fun onPage(r: Rect): Rect = stretched(r).let { stance.turn?.apply(it) ?: it }

    /** The box of [r] before the text is turned. */
    fun stretched(r: Rect): Rect = stretch?.apply(r) ?: r

    override fun moved(dx: Float, dy: Float) = copy(x = x + dx, y = y + dy, stance = stance.moved(dx, dy), stretch = stretch?.moved(dx, dy))
    override fun with(stance: Stance) = copy(stance = stance)
}

/** Text within [from] shown in [to] instead, both on the page. How WordArt is bent besides is left out. */
internal data class Stretch(val from: Rect, val to: Rect) {
    val scaleX = to.width / from.width
    val scaleY = to.height / from.height

    fun undo(p: Offset) = Offset(from.left + (p.x - to.left) / scaleX, from.top + (p.y - to.top) / scaleY)
    fun apply(r: Rect) = Rect(to.left + (r.left - from.left) * scaleX, to.top + (r.top - from.top) * scaleY, to.left + (r.right - from.left) * scaleX, to.top + (r.bottom - from.top) * scaleY)
    fun moved(dx: Float, dy: Float) = Offset(dx, dy).let { Stretch(from.translate(it), to.translate(it)) }
}

/** WordArt: [texts] as they are laid out, drawn to fill a frame. The same texts are on the page too, to be found and selected, but not drawn. */
internal data class ArtOp(
    val x: Float,
    val y: Float,
    val w: Float,
    val h: Float,
    val texts: List<TextOp>,
    val art: WordArt,
    override val stance: Stance = Stance.PLAIN,
) : PageOp {
    override fun moved(dx: Float, dy: Float) = copy(x = x + dx, y = y + dy, stance = stance.moved(dx, dy))
    override fun with(stance: Stance) = copy(stance = stance)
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
            is TextOp -> op.images.map { it.image } + op.diagrams.flatMap { it.second.images() }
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

    /** An object that text does not go around, of a paragraph at [paraTop]. [placed] is what draws it when its place is known, as that in a cell is. */
    private class Floating(val f: WordInline.Floating, val paraTop: Float, val placed: ImageOp? = null) {
        fun moved(dx: Float, dy: Float) = Floating(f, paraTop + dy, placed?.moved(dx, dy))
    }

    /** Laid-out blocks; [notes] are the footnotes they refer to, and [zones] is what text goes around in them. */
    private class Stack(val ops: List<PageOp>, val floats: List<Floating>, val height: Float, val notes: List<Int> = emptyList(), val zones: List<Zone> = emptyList())

    /**
     * An object that text above its own paragraph goes around, so that it has to be known where its page starts. It is
     * the [number]th one of its block, [unit].
     */
    private data class Reserved(val page: Int, val unit: Int, val number: Int, val op: ImageOp, val zone: Zone, val behind: Boolean)

    /** Page [page] has to be filled again, as an object was found that text before it goes around. */
    private class Again(val page: Int) : RuntimeException(null, null, false, false)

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
        /** What text goes around from here on. */
        val zones: List<Zone>,
    ) {
        /** Whether what follows here falls as it did after [o]. */
        fun continuesLike(o: Mark) = y == o.y && hasContent == o.hasContent && (page == 0) == (o.page == 0) &&
            notesH == o.notesH && notes == o.notes && zones == o.zones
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
        val reserved: List<Reserved>,
        val fixedZones: List<Zone>,
    )

    private var last: Run? = null

    /** What is in the boxes that text runs through, for the document being laid out. */
    private val chains = IdentityHashMap<WordChain, List<Stack>>()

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

    /** What text on the page being filled goes around, and what of that is in the header and footer of each page. */
    private var zones = ArrayList<Zone>()
    private var fixedZones = emptyList<Zone>()
    private var reserved = ArrayList<Reserved>()

    /** The block being placed, and how many objects that text goes around it has had so far. */
    private var unit = 0
    private var objects = 0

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
        startPage()
    }

    private fun startPage() {
        behind = ArrayList()
        ops = ArrayList()
        front = ArrayList()
        y = bodyTop
        pageHasContent = false
        pageNumber = raw.size + 1
        zones = ArrayList(fixedZones)
        for (o in reserved) if (o.page == raw.size) {
            zones.add(o.zone)
            draw(o.op, o.behind)
        }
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
        val header = if (doc.header.isEmpty()) null else headerStack()
        val footer = if (doc.footer.isEmpty()) null else footerStack()
        val headerH = header?.height ?: 0f
        val footerH = footer?.height ?: 0f
        fixedZones = header?.zones.orEmpty().map { it.moved(pg.marginLeftPt, pg.headerDistancePt) } +
            footer?.zones.orEmpty().map { it.moved(pg.marginLeftPt, footerTop(footerH)) }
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
            chains.clear()
        }
        last = run
        return run.pages
    }

    private fun footerTop(height: Float) = pg.heightPt - pg.footerDistancePt - height

    private fun headerStack() = stack(doc.header, contentWidth) { f, paraTop ->
        resolveFloat(f, pg.headerDistancePt + paraTop).moved(-pg.marginLeftPt, -pg.headerDistancePt)
    }

    /** Where the footer starts depends on its height, which what is in it may change once. */
    private fun footerStack(): Stack {
        fun at(height: Float) = stack(doc.footer, contentWidth) { f, paraTop ->
            resolveFloat(f, footerTop(height) + paraTop).moved(-pg.marginLeftPt, -footerTop(height))
        }
        val first = at(0f)
        return if (first.zones.isEmpty()) first else at(first.height)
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
        val reuse = before?.takeIf { sameNotes && it.bodyTop == bodyTop && it.bodyBottom == bodyBottom && it.fixedZones == fixedZones }

        var marks = ArrayList<Mark>(n + 1)
        var start = if (reuse == null) 0 else head
        // A page that goes around objects of a later block cannot be kept when that is not.
        while (start > 0) {
            val page = reuse!!.reserved.filter { it.unit >= start && it.page <= reuse.marks[start].page }.minOfOrNull { it.page } ?: break
            start = lastBefore(reuse.marks, page, start - 1)
        }
        raw.clear()
        pageNotes = ArrayList()
        notesH = 0f
        reserved = ArrayList(reuse?.reserved.orEmpty().filter { it.unit < start })
        if (start > 0) {
            marks.addAll(reuse!!.marks.subList(0, start))
            resume(reuse.raw, reuse.marks[start])
        } else {
            startPage()
        }

        // Blocks that show their page number hold only on the page they were on.
        val fieldsFrom = units.indexOfLast { it != null && hasFields(listOf(it)) }
        var joined = false
        var i = start
        while (i <= n) {
            val mark = Mark(raw.size, y, pageHasContent, behind.size, ops.size, front.size, pageNotes.toList(), notesH, zones.filter { it.bottom > y })
            if (reuse != null && i >= n - tail && sameReserved(reuse, i + shift, mark.page - reuse.marks[i + shift].page, i)) {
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
                unit = i
                objects = 0
                try {
                    flow(units[i])
                } catch (again: Again) {
                    i = lastBefore(marks, again.page, i)
                    val from = marks[i]
                    marks = ArrayList(marks.subList(0, i))
                    if (i == 0) {
                        raw.clear()
                        pageNotes = ArrayList()
                        notesH = 0f
                        startPage()
                    } else {
                        resume(raw + RawPage(behind, ops, front), from)
                    }
                    continue
                }
            }
            i++
        }
        if (!joined) newPage()
        val pages = ArrayList(raw)
        numPages = pages.size
        memo = fixed
        return Run(doc, bodyTop, bodyBottom, units, memos, marks, pages, finish(pages, reuse), reserved.toList(), fixedZones)
    }

    /** The last block up to [last] that starts before page [page], or the first. */
    private fun lastBefore(marks: List<Mark>, page: Int, last: Int): Int {
        var i = last
        while (i > 0 && marks[i].page >= page) i--
        return i
    }

    /** Whether the pages up to the one being filled go around the same objects of blocks from [now] on as [from] did from [unit] on. */
    private fun sameReserved(from: Run, unit: Int, pages: Int, now: Int): Boolean {
        val then = from.reserved.filter { it.unit >= unit }.map { it.copy(page = it.page + pages, unit = it.unit - unit + now) }
        val here = reserved.filter { it.unit >= now }
        return then.containsAll(here) && then.all { it.page > raw.size || it in here }
    }

    /** Takes up the layout that filled [pages] where it was at [mark]. */
    private fun resume(pages: List<RawPage>, mark: Mark) {
        val before = pages.subList(0, mark.page).toList()
        val page = pages[mark.page]
        raw.clear()
        raw.addAll(before)
        behind = ArrayList(page.behind.subList(0, mark.behind))
        ops = ArrayList(page.ops.subList(0, mark.ops))
        front = ArrayList(page.front.subList(0, mark.front))
        pageNotes = ArrayList(mark.notes)
        notesH = mark.notesH
        y = mark.y
        pageHasContent = mark.hasContent
        pageNumber = raw.size + 1
        zones = ArrayList(mark.zones)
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
        val units = marks.size - unit
        for (o in from.reserved) if (o.unit >= unit) {
            val moved = o.copy(page = o.page + pages, unit = o.unit + units)
            if (moved !in reserved) reserved.add(moved)
        }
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
                    m.notes, m.notesH, m.zones,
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

        val fixedHeader = if (hasFields(doc.header)) null else headerStack()
        val fixedFooter = if (hasFields(doc.footer)) null else footerStack()
        return raw.mapIndexed { i, page ->
            kept[page]?.let { if (it == i || !numbered) return@mapIndexed before!!.pages[it] }
            pageNumber = i + 1
            val extraBehind = ArrayList<PageOp>()
            val headerOps = ArrayList<PageOp>()
            val footerOps = ArrayList<PageOp>()
            var extra = headerOps
            fun place(s: Stack, top: Float) {
                fun add(op: PageOp) {
                    extra.add(if (op is TextOp) op.copy(repeated = true) else op)
                }
                s.ops.forEach { add(it.moved(pg.marginLeftPt, top)) }
                for (f in s.floats.sortedBy { it.f.order }) {
                    apart(f.placed?.moved(pg.marginLeftPt, top) ?: resolveFloat(f.f, top + f.paraTop)) { op -> if (f.f.behindText && op !is TextOp) extraBehind.add(op) else add(op) }
                }
            }
            if (doc.header.isNotEmpty()) place(fixedHeader ?: headerStack(), pg.headerDistancePt)
            if (doc.footer.isNotEmpty()) {
                extra = footerOps
                val s = fixedFooter ?: footerStack()
                place(s, footerTop(s.height))
            }
            // Ops run in reading order: header, body, footer.
            Page(pg.widthPt, pg.heightPt, extraBehind + page.behind.sortedBy { it.stance.order }, headerOps + page.ops + page.front.sortedBy { it.stance.order } + footerOps)
        }
    }

    /** Whether [blocks] show a page number, or a field of [type] when given. */
    private fun hasFields(blocks: List<WordBlock>, type: FieldType? = null): Boolean = blocks.any { b ->
        when (b) {
            is WordParagraph -> b.inlines.any { it is WordInline.Field && (type == null || it.type == type) } || listOf(b).withTextBoxes().drop(1).let { it.isNotEmpty() && hasFields(it, type) }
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
        // Word drops the space before a paragraph that starts a page after a natural break.
        val naturalTop = !pageHasContent && raw.isNotEmpty() && !p.props.pageBreakBefore
        if (!naturalTop) y += p.props.spaceBeforePt
        val lines = Lines(p, pg.marginLeftPt, contentWidth)
        var own = wrapped(lines.m)
        var line = 0
        var first = true
        lines.layFrom(0, y, zones + own.map { it.zone })
        while (line < lines.m.lineCount) {
            val m = lines.m
            // Lines that refer to footnotes must leave room for them at the foot of the page.
            val bottom = bodyBottom - notesH
            var k = line
            while (k < m.lineCount && lines.bottom(k, line, y) + notesHeight(m.notesIn(line, k + 1)) <= bottom + 0.01f) k++
            k = together(line, k, m.lineCount)
            if (k == line) {
                val pushed = lines.top(line, line, y) > y + 0.01f
                if (!pageHasContent && pushed && own.isNotEmpty()) {
                    // Its own objects leave no room for the text on the page they are on.
                    own.forEach { put(it) }
                    own = emptyList()
                    pageHasContent = true
                }
                if (!pageHasContent && !(pushed && reserved.any { it.page == raw.size })) {
                    k = line + 1 // taller than a page: place it anyway
                    if (pushed) lines.straighten()
                } else {
                    newPage()
                    if (line == 0 && own.isNotEmpty()) own = wrapped(lines.m)
                    lines.layFrom(line, y, zones + own.map { it.zone })
                    continue
                }
            }
            for (o in own) {
                if (pageHasContent && o.zone.top < y - 0.01f) {
                    reserved.add(o)
                    throw Again(o.page)
                }
                put(o)
            }
            own = emptyList()
            placeLines(lines, line, k, first)
            first = false
            line = k
            if (line < m.lineCount) {
                newPage()
                lines.layFrom(line, y, zones)
            }
        }
        y += p.props.spaceAfterPt
    }

    /** Where to end before line [to] of [count] when lines from [from] on fit, so that no line is left behind or carried over alone. */
    private fun together(from: Int, to: Int, count: Int) = when {
        to >= count -> to
        from == 0 && to == 1 -> 0
        count - to == 1 && to - from >= 2 -> to - 1
        else -> to
    }

    /** What is in each box of [chain]. The last has all that is left, as any box has. */
    private fun through(chain: WordChain): List<Stack> = chains.getOrPut(chain) {
        val blocks = ArrayDeque(chain.blocks)
        // How many lines or rows of the first block are in boxes before, that were [before] wide.
        var done = 0
        var before = 0f
        chain.boxes.mapIndexed { i, box ->
            val width = (box.widthPt - box.insetLeftPt - box.insetRightPt).coerceAtLeast(12f)
            val bottom = if (i == chain.boxes.lastIndex) Float.MAX_VALUE else box.heightPt - box.insetTopPt - box.insetBottomPt + 0.01f
            val out = ArrayList<PageOp>()
            val floats = ArrayList<Floating>()
            val notes = ArrayList<Int>()
            var yy = 0f
            val first = blocks.firstOrNull()
            if (done > 0 && before != width && first is WordParagraph) {
                blocks[0] = first.from(measure(first, before).start(done))
                done = 0
            }
            before = width
            while (blocks.isNotEmpty()) {
                val b = blocks[0]
                val from = done
                if (b is WordParagraph) {
                    val m = measure(b, width)
                    if (from == 0 && (i == 0 || out.isNotEmpty())) yy += b.props.spaceBeforePt
                    var to = from
                    while (to < m.lineCount && yy + m.lineBottom(to) - m.lineTop(from) <= bottom) to++
                    to = together(from, to, m.lineCount)
                    if (to == from && out.isEmpty() && from < m.lineCount) to++
                    if (to > from) {
                        val h = m.lineBottom(to - 1) - m.lineTop(from)
                        b.props.shading?.let { out.add(RectOp(b.props.indentLeftPt, yy, width - b.props.indentLeftPt - b.props.indentRightPt, h, it)) }
                        if (from == 0) m.floats.forEach { floats.add(Floating(it, yy)) }
                        lineOps(m, 0f, yy, from until to) { out.add(it) }
                        notes.addAll(m.notesIn(from, to))
                        yy += h
                    }
                    done = to
                    if (to < m.lineCount) break
                    yy += b.props.spaceAfterPt
                } else if (b is WordTable) {
                    val rows = layoutTable(b, width)
                    while (done < rows.size && (yy + rows[done].height <= bottom || out.isEmpty())) {
                        val row = rows[done++]
                        row.ops.forEach { out.add(it.moved(0f, yy)) }
                        row.floats.forEach { floats.add(it.moved(0f, yy)) }
                        notes.addAll(row.notes)
                        yy += row.height
                    }
                    if (done < rows.size) break
                }
                blocks.removeFirst()
                done = 0
            }
            Stack(out, floats, yy, notes)
        }
    }

    /** The objects of [m], a paragraph at the place reached, that text goes around; those known before are left out. */
    private fun wrapped(m: Para): List<Reserved> {
        objects = 0
        return m.floats.mapNotNull { f ->
            val wrap = f.wrap ?: return@mapNotNull null
            val number = objects++
            if (reserved.any { it.unit == unit && it.number == number }) return@mapNotNull null
            val op = resolveFloat(f, y)
            Reserved(raw.size, unit, number, op, Zone.around(op.x, op.y, op.w, op.h, wrap), f.behindText)
        }
    }

    private fun put(o: Reserved) {
        zones.add(o.zone)
        draw(o.op, o.behind)
    }

    /** The lines of [p], which go around objects where there are any. */
    private inner class Lines(private val p: WordParagraph, private val left: Float, private val width: Float) {
        var m = measure(p, width)
            private set
        private var around: LinesAround? = null

        /** Where the lines are; null when each is right under the one before. */
        private var places: FloatArray? = null

        /** Lays out the lines from [line] on, the first of them at [y], around [zones]. */
        fun layFrom(line: Int, y: Float, zones: List<Zone>) {
            places = null
            val near = zones.filter { it.bottom > y + Zone.EPS && it.over(left, left + width) }
            var a = around
            if (near.isEmpty() && (a == null || a.rest <= line)) return
            if (a == null) a = LinesAround(left, width).also { around = it }
            a.begin(line, y, near)
            m = measurer.wrap(p, width, doc.defaultTabPt, pageNumber, numPages, a)
            places = a.places(m)
        }

        fun straighten() {
            places = null
        }

        /** Where line [i] is when line [from] is at [y]. */
        fun top(i: Int, from: Int, y: Float) = places?.get(i) ?: (y + m.lineTop(i) - m.lineTop(from))
        fun bottom(i: Int, from: Int, y: Float) = top(i, from, y) + m.lineBottom(i) - m.lineTop(i)

        /** Lines [from] until [to] in parts that are drawn in one piece each, with where they are. */
        fun parts(from: Int, to: Int, y: Float): List<Pair<IntRange, Float>> {
            val out = ArrayList<Pair<IntRange, Float>>()
            var start = from
            for (i in from until to) {
                val apart = i + 1 < to && (top(i + 1, from, y) > bottom(i, from, y) + 0.01f || m.lineTop(i + 1) > m.lineBottom(i) + 0.01f)
                if (apart || i + 1 == to) {
                    out.add(start..i to top(start, from, y))
                    start = i + 1
                }
            }
            return out
        }
    }

    private fun placeLines(lines: Lines, from: Int, to: Int, first: Boolean) {
        val m = lines.m
        val top = y
        for ((range, at) in lines.parts(from, to, top)) {
            val h = m.lineBottom(range.last) - m.lineTop(range.first)
            m.props.shading?.let {
                ops.add(
                    RectOp(
                        pg.marginLeftPt + m.props.indentLeftPt, at,
                        contentWidth - m.props.indentLeftPt - m.props.indentRightPt, h, it,
                    ),
                )
            }
            lineOps(m, pg.marginLeftPt, at, range) { ops.add(it) }
            y = at + h
        }
        addNotes(m.notesIn(from, to))
        if (first) {
            for (f in m.floats) {
                if (f.wrap != null) continue
                draw(resolveFloat(f, top), f.behindText)
            }
        }
        pageHasContent = true
    }

    private fun flowTable(t: WordTable) {
        val rows = memo.rows ?: layoutTable(t, contentWidth).also { if (!hasFields(listOf(t))) memo.rows = it }
        var aside = 0f
        for ((i, row) in rows.withIndex()) {
            val left = pg.marginLeftPt + row.left
            val right = pg.marginLeftPt + row.right
            fun besideObjects() = aside(zones, y, rows.subList(i, rows.size), pg.marginLeftPt, contentWidth, bodyBottom)
            if (i == 0) aside = besideObjects()
            fun fits() = y + row.height + notesHeight(row.notes) <= bodyBottom - notesH + 0.01f
            val top = y
            y = below(zones, y, row.height, left + aside, right + aside)
            if (!fits() && !pageHasContent && y > top) {
                // Pushed down on a page of its own: by objects placed there, or else by the header, which is on all pages.
                if (reserved.any { it.page == raw.size }) pageHasContent = true else y = top
            }
            if (!fits() && pageHasContent) {
                newPage()
                aside = besideObjects()
                y = below(zones, y, row.height, left + aside, right + aside).takeIf { it + row.height <= bodyBottom } ?: y
            }
            row.ops.forEach { ops.add(it.moved(pg.marginLeftPt + aside, y)) }
            addNotes(row.notes)
            row.floats.forEach { f ->
                draw(f.placed?.moved(pg.marginLeftPt + aside, y) ?: resolveFloat(f.f, y + f.paraTop), f.f.behindText)
            }
            y += row.height
            pageHasContent = true
        }
    }

    /** Where something [height] high from [left] to [right], that does not go around [zones], can be from [y] on. */
    private fun below(zones: List<Zone>, y: Float, height: Float, left: Float, right: Float): Float {
        var top = y
        while (true) top = zones.filter { it.crosses(top, top + height) && it.forTables().over(left, right) }.maxOfOrNull { it.bottom } ?: return top
    }

    /**
     * How far to the right (or left, when below 0) [rows], of a table in a column [width] wide with its left edge at [column],
     * go to be beside [zones] from [y] on. All rows down to [bottom] go together where they can, or else the first has to fit;
     * 0 when it does not either.
     */
    private fun aside(zones: List<Zone>, y: Float, rows: List<RowBox>, column: Float, width: Float, bottom: Float): Float {
        if (zones.isEmpty()) return 0f
        val left = column + rows[0].left
        val right = column + rows[0].right
        val from = min(column, left)
        val to = max(column + width, right)
        fun rooms(zones: List<Zone>, height: Float) = Zone.room(zones, from, to, y, y + height).filter { it.width >= right - left - Zone.EPS }
        fun forHeight(height: Float): Float? {
            val near = zones.map { it.forTables() }
            if (near.none { it.crosses(y, y + height) && it.over(left, right) }) return 0f
            // As far from the object as text where there is room for that.
            val far = rooms(zones, height)
            return rooms(near, height).map { r ->
                val room = far.firstOrNull { it.left >= r.left - Zone.EPS && it.right <= r.right + Zone.EPS } ?: r
                left.coerceIn(room.left, max(room.left, room.right - (right - left))) - left
            }.minByOrNull { abs(it) }
        }
        var all = 0f
        for (r in rows) if (y + all + r.height <= bottom) all += r.height else break
        return (if (all > rows[0].height) forHeight(all) else null) ?: forHeight(rows[0].height) ?: 0f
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
        }.let { it - f.look.roomTopPt }.let {
            // What text goes around is kept on the page, as Word does.
            if (f.wrap == null) it else it.coerceIn(0f, max(0f, pg.heightPt - f.look.roomHeight(f.heightPt)))
        }
        return f.op(x - f.look.roomLeftPt, yy)
    }

    /** Draws floating object [op] on the page being filled. Text is over that of the page even when its box is under it. */
    private fun draw(op: ImageOp, behindText: Boolean) = apart(op) { if (behindText && it !is TextOp) behind.add(it) else front.add(it) }

    /** Gives [add] what draws lines [range] of [m] with the first at ([x], [y]), and shapes in them. */
    private fun lineOps(m: Para, x: Float, y: Float, range: IntRange, add: (PageOp) -> Unit) {
        add(m.op(x, y, range.first, range.last + 1))
        for (d in m.drawings) {
            if (d.line in range) apart(ImageOp(x + d.x, y - m.lineTop(range.first) + d.y, 0f, 0f, null, drawing = d.drawing), add)
        }
    }

    /** Gives [add] what [op] consists of: itself, or the shapes and the laid-out text of a drawing. */
    private fun apart(op: ImageOp, add: (PageOp) -> Unit) {
        val drawing = op.drawing
        if (drawing == null) {
            add(op)
            return
        }
        for (l in drawing.layers) {
            add(ImageOp(op.x + l.xPt, op.y + l.yPt, l.shapes.widthEmu / EMU_PT, l.shapes.heightEmu / EMU_PT, null, diagram = l.shapes, stance = op.stance))
            val box = l.box ?: continue
            val width = (box.widthPt - box.insetLeftPt - box.insetRightPt).coerceAtLeast(12f)
            val turn = if (box.rotation % 360f == 0f) null else Turn(box.rotation, op.x + box.xPt + box.widthPt / 2, op.y + box.yPt + box.heightPt / 2)
            if (box.art != null) {
                val height = (box.heightPt - box.insetTopPt - box.insetBottomPt).coerceAtLeast(1f)
                art(box.art, l.blocks, Rect(Offset(op.x + box.xPt + box.insetLeftPt, op.y + box.yPt + box.insetTopPt), Size(width, height)), Stance(op.stance.order, turn), add)
                continue
            }
            val text = l.link?.let { through(it.chain)[it.index] } ?: stack(l.blocks, width)
            val spare = max(0f, box.heightPt - box.insetTopPt - box.insetBottomPt - text.height)
            val left = op.x + box.xPt
            val top = op.y + box.yPt
            val dx = left + box.insetLeftPt
            val dy = top + box.insetTopPt + when (box.anchor) {
                VAlign.CENTER -> spare / 2
                VAlign.BOTTOM -> spare
                else -> 0f
            }
            fun place(o: PageOp) {
                val moved = o.moved(dx, dy)
                add(moved.with(Stance(op.stance.order, moved.stance.turn ?: turn)))
            }
            text.ops.forEach(::place)
            for (f in text.floats) apart(f.placed ?: inColumn(f.f, f.paraTop, width), ::place)
        }
    }

    /** Gives [add] what draws [blocks] as [art] in [frame], and their text. */
    private fun art(art: WordArt, blocks: List<WordBlock>, frame: Rect, stance: Stance, add: (PageOp) -> Unit) {
        fun texts(width: Float) = stack(blocks, width).let { s -> s to s.ops.filterIsInstance<TextOp>() }
        // Its lines end only where paragraphs do, so it is as wide as the longest of them.
        val wide = texts(WIDEST).second.maxOfOrNull { t -> (0 until t.layout.lineCount).maxOf { t.layout.getLineRight(it) - t.layout.getLineLeft(it) } / U } ?: return
        val width = ceil(wide) + 1f
        val (whole, texts) = texts(width)
        if (whole.height <= 0f) return
        val from = Rect(frame.topLeft, Size(width, whole.height))
        val placed = texts.map { (it.moved(frame.left, frame.top) as TextOp).copy(stance = stance, stretch = Stretch(from, frame)) }
        add(ArtOp(frame.left, frame.top, frame.width, frame.height, placed, art, stance))
        placed.forEach(add)
    }

    // ------------------------------------------------------------------ unpaginated stacks (cells, headers)

    /**
     * Lays out [blocks] in a column [width] wide. What text in them goes around is where [place] says, given the top of its
     * paragraph; without it, it is in the column itself, as in a cell, which it makes higher.
     */
    private fun stack(blocks: List<WordBlock>, width: Float, place: ((WordInline.Floating, Float) -> ImageOp)? = null): Stack {
        // Objects that text above them goes around, by their number; they are known from the start the next time.
        val known = HashMap<Int, ImageOp>()
        while (true) stackOnce(blocks, width, place ?: { f, top -> inColumn(f, top, width) }, grow = place == null, known)?.let { return it }
    }

    private fun inColumn(f: WordInline.Floating, paraTop: Float, width: Float): ImageOp {
        val room = max(0f, width - f.look.roomWidth(f.widthPt))
        val x = when (f.hAlign) {
            "left" -> 0f
            "center" -> room / 2
            "right" -> room
            else -> (f.xPt - f.look.roomLeftPt).coerceIn(0f, room)
        }
        val top = if (f.vRelative == "paragraph" || f.vRelative == "line") paraTop else 0f
        return f.op(x, max(0f, top + if (f.vAlign == null) f.yPt - f.look.roomTopPt else 0f))
    }

    /** What draws this, with its room at ([x], [y]). */
    private fun WordInline.Floating.op(x: Float, y: Float) =
        ImageOp(x, y, look.roomWidth(widthPt), look.roomHeight(heightPt), image, chart, diagram, drawing, Stance(order), look)

    /** As [stack], but null when an object was found, and added to [known], that text above it goes around. */
    private fun stackOnce(blocks: List<WordBlock>, width: Float, place: (WordInline.Floating, Float) -> ImageOp, grow: Boolean, known: MutableMap<Int, ImageOp>): Stack? {
        var yy = 0f
        val out = ArrayList<PageOp>()
        val floats = ArrayList<Floating>()
        val notes = ArrayList<Int>()
        val zones = ArrayList<Zone>()
        val objects = ArrayList<PageOp>()
        var number = 0
        if (known.isNotEmpty()) {
            val all = blocks.filterIsInstance<WordParagraph>().flatMap { p -> p.inlines.filterIsInstance<WordInline.Floating>() }.filter { it.wrap != null }
            for ((n, op) in known) all.getOrNull(n)?.let { zones.add(Zone.around(op.x, op.y, op.w, op.h, it.wrap!!)) }
        }
        for (b in blocks) {
            when (b) {
                is WordParagraph -> {
                    yy += b.props.spaceBeforePt
                    val lines = Lines(b, 0f, width)
                    for (f in lines.m.floats) {
                        val wrap = f.wrap
                        if (wrap == null) {
                            floats.add(Floating(f, yy))
                            continue
                        }
                        val n = number++
                        val op = known[n] ?: place(f, yy).also {
                            val zone = Zone.around(it.x, it.y, it.w, it.h, wrap)
                            if (out.isNotEmpty() && zone.top < yy - 0.01f) {
                                known[n] = it
                                return null
                            }
                            zones.add(zone)
                        }
                        apart(op) { objects.add(it) }
                    }
                    lines.layFrom(0, yy, zones)
                    val m = lines.m
                    for ((range, at) in lines.parts(0, m.lineCount, yy)) {
                        val h = m.lineBottom(range.last) - m.lineTop(range.first)
                        b.props.shading?.let {
                            out.add(RectOp(b.props.indentLeftPt, at, width - b.props.indentLeftPt - b.props.indentRightPt, h, it))
                        }
                        lineOps(m, 0f, at, range) { out.add(it) }
                        yy = at + h
                    }
                    notes.addAll(m.notesIn(0, m.lineCount))
                    yy += b.props.spaceAfterPt
                }
                is WordTable -> {
                    val rows = layoutTable(b, width)
                    val aside = if (rows.isEmpty()) 0f else aside(zones, yy, rows, 0f, width, Float.MAX_VALUE)
                    for (row in rows) {
                        yy = below(zones, yy, row.height, row.left + aside, row.right + aside)
                        row.ops.forEach { out.add(it.moved(aside, yy)) }
                        row.floats.forEach { floats.add(it.moved(aside, yy)) }
                        notes.addAll(row.notes)
                        yy += row.height
                    }
                }
            }
        }
        if (grow) for (z in zones) yy = max(yy, z.bottom)
        return Stack(out + objects, floats, yy, notes, zones)
    }

    // ------------------------------------------------------------------ tables

    private class CellBox(val col: Int, val x: Float, val w: Float, val cell: WordTableCell, val content: Stack?)

    private class RowBox(val height: Float, val ops: List<PageOp>, val floats: List<Floating>, val notes: List<Int>, val left: Float, val right: Float)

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
                content.floats.forEach { floats.add(inCell(it.moved(x + b.cell.marginLeftPt, dy), b.cell, x, b.w)) }
            }
            RowBox(h, out + borders, floats, rowBoxes.flatMap { it.content?.notes.orEmpty() }, xOff, xOff + tableW)
        }
    }

    /**
     * [f] where [cell], [width] wide with its left edge at [x], puts it. As Word does, "page" is the cell and all else its
     * text, down from the top of the cell only "margin" and "page" are; an alignment there is always at the top.
     */
    private fun inCell(f: Floating, cell: WordTableCell, x: Float, width: Float): Floating {
        val o = f.f
        if (f.placed != null || !o.inCell) return f
        val whole = o.hRelative == "page"
        val left = if (whole) x else x + cell.marginLeftPt
        val room = (if (whole) width else width - cell.marginLeftPt - cell.marginRightPt) - o.widthPt
        val at = when (o.hAlign) {
            "left" -> left
            "center" -> left + room / 2
            "right" -> left + room
            else -> left + o.xPt
        }
        val top = if (o.vRelative == "paragraph" || o.vRelative == "line") f.paraTop else 0f
        return Floating(o, f.paraTop, o.op(at - o.look.roomLeftPt, top + (if (o.vAlign == null) o.yPt else 0f) - o.look.roomTopPt))
    }

    private fun edge(out: MutableList<PageOp>, line: BorderLine?, x1: Float, y1: Float, x2: Float, y2: Float) {
        if (line == null) return
        out.add(LineOp(x1, y1, x2, y2, max(line.widthPt, 0.25f), line.color, line.dashed))
    }

    companion object {
        const val BLACK = 0xFF000000.toInt()
        /** Word's hyperlink color, for links whose text has no color of its own. */
        const val LINK_BLUE = 0xFF0563C1.toInt()
        /** Room for text that is not to be broken into lines, in points. */
        private const val WIDEST = 4000f
        const val OBJ = '￼'
        /** Height of the band holding the rule above footnotes and endnotes: one line of 11pt text. */
        const val SEPARATOR_H = 13f

        private const val EMU_PT = 12700f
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

    /** The place in the text where line [line] starts. */
    abstract fun start(line: Int): Int

    /** Lines [fromLine] until [toLine], with the first of them at ([x], [y]). */
    abstract fun op(x: Float, y: Float, fromLine: Int, toLine: Int): PageOp

    /** Shapes in the lines, with where they are in the paragraph. */
    open val drawings: List<InLine> get() = emptyList()

    class InLine(val line: Int, val x: Float, val y: Float, val drawing: WordDrawing)

    val height get() = if (lineCount == 0) 0f else lineBottom(lineCount - 1)

    /** Footnotes referred to from lines [from] until [to]. */
    fun notesIn(from: Int, to: Int): List<Int> =
        if (notes.isEmpty()) emptyList() else notes.filter { it.first in from until to }.map { it.second }
}

/** What is left of this paragraph from character [offset] of its text as it is laid out; it goes on without its label. */
internal fun WordParagraph.from(offset: Int): WordParagraph {
    var skip = offset - if (listLabelRun?.hidden == true) 0 else listLabel.orEmpty().length
    val rest = ArrayList<WordInline>()
    for (i in inlines) {
        val length = when (i) {
            is WordInline.Text -> if (i.props.hidden) 0 else i.text.length
            is WordInline.NoteRef -> i.text.length
            is WordInline.Floating -> 0
            else -> 1
        }
        when {
            skip <= 0 -> rest.add(i)
            i is WordInline.Text && skip < length -> rest.add(WordInline.Text(i.text.substring(skip), i.props))
        }
        skip -= length
    }
    return WordParagraph(rest, props.copy(firstLinePt = 0f, spaceBeforePt = 0f), source = source)
}

/** Breaks a paragraph into lines [width] points wide; page fields show [pageNumber] and [numPages]. */
internal fun interface ParagraphMeasurer {
    fun measure(p: WordParagraph, width: Float, defaultTabPt: Float, pageNumber: Int, numPages: Int): Para

    /** As [measure], with lines only as wide as [room] says. */
    fun wrap(p: WordParagraph, width: Float, defaultTabPt: Float, pageNumber: Int, numPages: Int, room: LineRoom): Para =
        measure(p, width, defaultTabPt, pageNumber, numPages)
}

/** Measures paragraphs as they are drawn. */
internal class TextParagraphMeasurer(private val measurer: TextMeasurer) : ParagraphMeasurer {

    private class TextPara(
        val layout: TextLayoutResult,
        val boxLeft: Float,
        val images: List<Pair<Int, ImageSlot>>,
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
        /** The lines of [layout] that are lines of the paragraph, when not all are. */
        val shown: IntArray? = null,
        /** Empty room at the top of lines, by number, which is not part of them. */
        val raised: Map<Int, Float> = emptyMap(),
        slotDrawings: List<Pair<Int, WordDrawing>> = emptyList(),
        val effects: List<Pair<IntRange, TextEffect>> = emptyList(),
    ) : Para(props, floats, notes) {
        override val drawings = slotDrawings.mapNotNull { (i, d) ->
            layout.placeholderRects.getOrNull(i)?.let { r ->
                val line = layout.getLineForVerticalPosition(r.center.y)
                InLine(shown?.indexOf(line)?.coerceAtLeast(0) ?: line, boxLeft + r.left / U, r.top / U, d)
            }
        }

        override val lineCount get() = shown?.size ?: layout.lineCount

        override fun lineTop(i: Int) = layout.getLineTop(shown?.get(i) ?: i) / U + (raised[i] ?: 0f)
        override fun lineBottom(i: Int) = layout.getLineBottom(shown?.get(i) ?: i) / U
        override fun start(line: Int) = layout.getLineStart(shown?.get(line) ?: line)
        override fun op(x: Float, y: Float, fromLine: Int, toLine: Int): TextOp {
            val rects = layout.placeholderRects
            fun spare(above: Int) = if (shown == null || above !in 1 until lineCount) 0f else (lineTop(above) - lineBottom(above - 1)) / 2
            return TextOp(
                layout = layout,
                x = x + boxLeft,
                y = y - lineTop(fromLine),
                clipTop = lineTop(fromLine),
                clipBottom = lineBottom(toLine - 1),
                images = images.mapNotNull { (i, s) -> rects.getOrNull(i)?.let { InlinePicture(it, s.image!!, s.look) } },
                leaders = leaders.mapNotNull { (i, c) -> rects.getOrNull(i)?.let { Leader(it, c) } },
                charts = charts.mapNotNull { (i, c) -> rects.getOrNull(i)?.let { it to c } },
                diagrams = diagrams.mapNotNull { (i, d) -> rects.getOrNull(i)?.let { it to d } },
                links = links,
                comments = comments,
                bookmarks = if (fromLine == 0) bookmarks else emptyList(),
                tabs = tabs,
                source = source,
                spareAbove = spare(fromLine),
                spareBelow = spare(toLine),
                effects = effects,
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
        val drawing: WordDrawing? = null,
        val look: PictureLook = PictureLook.PLAIN,
    ) : Slot

    /** A paragraph ready to be broken into lines. */
    private inner class Content(val p: WordParagraph, val width: Float, val defaultTabPt: Float, val text: AnnotatedString, val slots: List<Slot>, val style: TextStyle, val minSize: Float) {
        val props get() = p.props
        val boxLeft = props.indentLeftPt + min(props.firstLinePt, 0f)
        val boxWidth = (width - boxLeft - props.indentRightPt).coerceAtLeast(12f)
        val tabWidths = FloatArray(slots.size)
        val leaders = arrayOfNulls<Char>(slots.size)

        fun run(text: AnnotatedString, style: TextStyle, widthPt: Float, from: Int = 0): TextLayoutResult {
            val placeholders = slots.mapIndexedNotNull { i, s ->
                if (s.offset < from || s.offset >= from + text.length) return@mapIndexedNotNull null
                val ph = when (s) {
                    is TabSlot -> Placeholder(max(tabWidths[i], 0.01f).sp, s.heightPt.sp, PlaceholderVerticalAlign.AboveBaseline)
                    is ImageSlot -> Placeholder(s.w.sp, s.h.sp, PlaceholderVerticalAlign.AboveBaseline)
                }
                AnnotatedString.Range(ph, s.offset - from, s.offset - from + 1)
            }
            return measurer.measure(text, style, placeholders = placeholders, constraints = Constraints.fixedWidth((widthPt * U).roundToInt().coerceAtLeast(1)))
        }

        /**
         * Makes the tabs of [first] as wide as they have to be, and gives the layout with them. [again] makes a layout of the
         * text from character [from] on, which starts [left] points after what the tab stops are counted from. Only tabs of
         * the first line are looked at with [oneLine], and none before character [after].
         */
        fun fitTabs(first: TextLayoutResult, from: Int, left: Float, oneLine: Boolean, after: Int = 0, again: () -> TextLayoutResult): TextLayoutResult {
            var layout = first
            val length = layout.layoutInput.text.length
            val tabIdx = slots.indices.filter { slots[it] is TabSlot && slots[it].offset >= after && slots[it].offset - from in 0 until length }
            for ((n, i) in tabIdx.withIndex()) {
                val off = slots[i].offset - from
                if (oneLine && layout.getLineForOffset(off) > 0) break
                val x = left + layout.getHorizontalPosition(off, true) / U
                val stop = nextStop(x, props, defaultTabPt)
                leaders[i] = stop.leader
                // Width of the text after this tab, up to the next tab or the end of its line.
                val segEnd = (
                    tabIdx.getOrNull(n + 1)?.let { slots[it].offset - from }
                        ?: layout.getLineEnd(layout.getLineForOffset(off), visibleEnd = true)
                    ).coerceIn(off + 1, length)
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
                        val dot = layout.layoutInput.text.text.substring(off + 1, segEnd).indexOfFirst { it == '.' || it == ',' }
                        stop.positionPt - x - (if (dot >= 0) widthTo(off + 1 + dot) else segW)
                    }
                }.coerceAtLeast(0f)
                layout = again()
            }
            return layout
        }
    }

    override fun measure(p: WordParagraph, width: Float, defaultTabPt: Float, pageNumber: Int, numPages: Int): Para =
        lay(p, width, defaultTabPt, pageNumber, numPages, null)

    override fun wrap(p: WordParagraph, width: Float, defaultTabPt: Float, pageNumber: Int, numPages: Int, room: LineRoom): Para =
        lay(p, width, defaultTabPt, pageNumber, numPages, room)

    private fun lay(p: WordParagraph, width: Float, defaultTabPt: Float, pageNumber: Int, numPages: Int, room: LineRoom?): Para {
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
        val effects = ArrayList<Pair<IntRange, TextEffect>>()

        fun append(text: String, rp: RunProps) {
            if (rp.hidden || text.isEmpty()) return
            val begin = b.length
            val t = if (rp.allCaps) text.uppercase() else text
            maxSize = max(maxSize, rp.sizePt)
            minSize = min(minSize, rp.sizePt)
            if (mainFont == null && t.isNotBlank()) mainFont = rp.fontFamily
            b.pushStyle(if (rp.effect?.hollow == true) spanStyle(rp).copy(color = Color.Transparent) else spanStyle(rp))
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
            rp.effect?.let { effects.add(begin until b.length to it) }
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
                    slots.add(ImageSlot(b.length, inl.image, inl.look.roomWidth(inl.widthPt).coerceAtLeast(1f), inl.look.roomHeight(inl.heightPt).coerceAtLeast(1f), look = inl.look))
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
                is WordInline.DrawingObject -> {
                    hasImage = true
                    slots.add(ImageSlot(b.length, null, inl.widthPt.coerceAtLeast(1f), inl.heightPt.coerceAtLeast(1f), drawing = inl.drawing))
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
        val content = Content(p, width, defaultTabPt, text, slots, style, if (maxSize > 0f) minSize else baseSize)
        val boxLeft = content.boxLeft
        val wrapped = room?.let { WrappedLines(content, it, lineHeight ?: natural, lineHeight != null) }
        val around = wrapped?.lay()
        val layout = around?.first ?: run {
            val again = { content.run(text, style, content.boxWidth) }
            content.fitTabs(again(), 0, boxLeft, oneLine = false, again = again)
        }
        val shown = around?.second

        val images = slots.mapIndexedNotNull { i, s -> (s as? ImageSlot)?.takeIf { it.image != null }?.let { i to it } }
        val charts = slots.mapIndexedNotNull { i, s -> (s as? ImageSlot)?.chart?.let { i to it } }
        val diagrams = slots.mapIndexedNotNull { i, s -> (s as? ImageSlot)?.diagram?.let { i to it } }
        val drawings = slots.mapIndexedNotNull { i, s -> (s as? ImageSlot)?.drawing?.let { i to it } }
        val leaders = slots.indices.mapNotNull { i -> if (content.tabWidths[i] < 2f) null else content.leaders[i]?.let { i to it } }
        val tabs = slots.filterIsInstance<TabSlot>().mapTo(HashSet()) { it.offset }
        val noteLines = notes.map { (off, i) -> layout.getLineForOffset(off.coerceAtMost(text.length)).let { shown?.indexOf(it)?.coerceAtLeast(0) ?: it } to i }
        return TextPara(layout, boxLeft, images, leaders, floats, props, charts, diagrams, links, comments, p.bookmarks, tabs, noteLines, p.source, shown, wrapped?.raised.orEmpty(), drawings, effects)
    }

    /**
     * Breaks a paragraph into lines that go around objects. All its text stays in one layout, so that selecting, finding
     * and editing work as in any other: each line is made a paragraph of that layout, set in as far as it has to be, and
     * a line on both sides of an object has a very wide space in it.
     */
    private inner class WrappedLines(private val c: Content, private val room: LineRoom, private val usualHeight: Float, private val sameHeight: Boolean) {
        private val text get() = c.text
        private val props get() = c.props

        /** Text from [start] until [end] that starts [x] points from the left edge; [wider] are characters with room after them. */
        private inner class Line(val start: Int, val end: Int, val x: Float, val height: Float, val wider: List<Pair<Int, Float>>)

        private inner class Piece(val end: Int, val width: Float, val height: Float, val lastX: Float, val lastWidth: Float)

        /** Room added to the layout above lines that are not right under the one before, by line. */
        val raised = HashMap<Int, Float>()

        /** The layout and which of its lines are lines of the paragraph. */
        fun lay(): Pair<TextLayoutResult, IntArray> {
            // Widths of text taken alone and of all of it could differ by a hair, and make a line too long for its room.
            for (slack in listOf(0.5f, 3f, 12f)) attempt(slack)?.let { return it }
            raised.clear()
            val layout = c.run(text, c.style, c.boxWidth)
            return layout to IntArray(layout.lineCount) { it }
        }

        private fun attempt(slack: Float): Pair<TextLayoutResult, IntArray>? {
            val lines = ArrayList<Line>()
            var at = 0
            raised.clear()
            while (true) {
                var height = usualHeight
                var spans = room.spans(lines.size, height) ?: break
                if (at >= text.length) break
                var line = line(at, spans, slack)
                if (line.height > height + 0.5f) {
                    height = line.height
                    spans = room.spans(lines.size, height) ?: break
                    line = line(at, spans, slack)
                }
                if (sameHeight && lines.size > 0 && room.isMovedDown(lines.size)) raised[lines.size] = usualHeight / 2
                lines.add(line)
                at = line.end
                if (at >= text.length) break
            }
            val b = AnnotatedString.Builder(text)
            for ((i, l) in lines.withIndex()) {
                val indent = (l.x - c.boxLeft).coerceAtLeast(0f).sp
                // The text of a higher line is at its foot.
                val height = raised[i]?.let { (usualHeight + it).sp } ?: TextUnit.Unspecified
                b.addStyle(ParagraphStyle(textAlign = TextAlign.Left, textIndent = TextIndent(indent, indent), lineHeight = height), l.start, l.end)
                for ((k, w) in l.wider) b.addStyle(SpanStyle(letterSpacing = w.sp, textDecoration = if (w > GAP) TextDecoration.None else null, background = if (w > GAP) Color.Transparent else Color.Unspecified), k, k + 1)
            }
            if (lines.isNotEmpty() && at < text.length) {
                val rest = max(0f, -props.firstLinePt).sp
                b.addStyle(ParagraphStyle(textIndent = TextIndent(rest, rest)), at, text.length)
            }
            val all = b.toAnnotatedString()
            val again = { c.run(all, c.style, c.boxWidth) }
            var layout = again()
            // The tabs of the other lines have their widths.
            if (at < text.length) layout = c.fitTabs(layout, 0, c.boxLeft, oneLine = false, after = at, again)
            val shown = ArrayList<Int>()
            for ((i, l) in lines.withIndex()) {
                val n = layout.getLineForOffset(l.start)
                shown.add(n)
                val next = if (l.end < text.length) layout.getLineForOffset(l.end) else layout.lineCount
                // A line break at the end of a line makes one more, which is empty.
                val broken = text[l.end - 1] == '\n'
                if (next - n != if (broken) 2 else 1) return null
                if (broken && i == lines.lastIndex && l.end == text.length) shown.add(n + 1)
            }
            if (at < text.length || text.isEmpty()) for (n in layout.getLineForOffset(at) until layout.lineCount) shown.add(n)
            return layout to shown.toIntArray()
        }

        private fun line(start: Int, spans: List<Span>, slack: Float): Line {
            val indent = props.indentLeftPt + if (start == 0) props.firstLinePt else 0f
            val wider = ArrayList<Pair<Int, Float>>()
            var at = start
            var x0 = 0f
            var height = 0f
            var last: Piece? = null
            var lastX = 0f
            for ((i, span) in spans.withIndex()) {
                if (i > 0 && (at >= text.length || text[at - 1] == '\n')) break
                // Without a space to make wide, all is in the widest place there is.
                if (i > 0 && !text[at - 1].isWhitespace()) return line(start, listOf(spans.maxBy { it.width }), slack)
                val from = span.left + if (i == 0) indent else 0f
                val avail = (span.right - from - slack - if (i == spans.lastIndex) props.indentRightPt else 0f).coerceAtLeast(12f)
                val piece = piece(at, avail, from - span.left)
                val left = (avail - piece.width).coerceAtLeast(0f)
                val ends = piece.end >= text.length || text[piece.end - 1] == '\n'
                val shift = when (props.alignment) {
                    HAlign.CENTER -> left / 2
                    HAlign.RIGHT -> left
                    else -> 0f
                }
                if (props.alignment == HAlign.JUSTIFY && !ends) spread(at, piece.end, left, wider)
                val before = last
                if (before == null) x0 = from + shift else wider.add(at - 1 to max(0f, from + shift - (lastX + before.lastX + before.lastWidth)))
                // In a justified line the last space is moved by what was added to those before it.
                lastX = from + shift + if (props.alignment == HAlign.JUSTIFY && !ends) wider.filter { it.first >= at }.sumOf { it.second.toDouble() }.toFloat() else 0f
                height = max(height, piece.height)
                last = piece
                at = piece.end
            }
            return Line(start, at, x0, height, wider)
        }

        /** Shares [room] among the spaces inside the text from [start] until [end], after its last tab. */
        private fun spread(start: Int, end: Int, room: Float, wider: MutableList<Pair<Int, Float>>) {
            var last = end
            while (last > start && text[last - 1].isWhitespace()) last--
            val first = c.slots.lastOrNull { it is TabSlot && it.offset in start until last }?.offset ?: start
            val spaces = (first until last).filter { text[it] == ' ' }
            if (spaces.isNotEmpty()) for (i in spaces) wider.add(i to room / spaces.size)
        }

        /** As much text from [start] on as goes in one line [avail] wide, [left] points after what tab stops are counted from. */
        private fun piece(start: Int, avail: Float, left: Float): Piece {
            var chunk = (avail / (c.minSize * 0.2f)).toInt() + 40
            while (true) {
                val end = min(text.length, start + chunk)
                val part = text.subSequence(start, end)
                val again = { c.run(part, c.style.copy(textAlign = TextAlign.Left, textIndent = TextIndent.None), avail, start) }
                val layout = c.fitTabs(again(), start, left, oneLine = true, again = again)
                if (layout.lineCount == 1 && end < text.length) {
                    chunk *= 2
                    continue
                }
                val stop = layout.getLineEnd(0).coerceAtLeast(1)
                val space = layout.getBoundingBox(stop - 1)
                return Piece(start + stop, layout.getLineRight(0) / U, (layout.getLineBottom(0) - layout.getLineTop(0)) / U, space.left / U, space.width / U)
            }
        }
    }

    private companion object {
        /** Room after a character that is the way past an object, not that of a justified line. */
        const val GAP = 20f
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
