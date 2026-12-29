package com.officeviewer.ui.word

import androidx.compose.ui.geometry.Offset
import androidx.compose.ui.geometry.Rect
import androidx.compose.ui.graphics.Path
import com.officeviewer.ui.Handle
import com.officeviewer.ui.ItemPlaces
import com.officeviewer.ui.SelectionTarget
import com.officeviewer.ui.handleGrip
import kotlin.math.abs
import kotlin.math.max
import kotlin.math.min

/** A place in the text of laid-out pages: before character [offset] of text op [op] on page [page]. */
internal data class WordPos(val page: Int, val op: Int, val offset: Int) : Comparable<WordPos> {
    override fun compareTo(other: WordPos): Int = compareValuesBy(this, other, WordPos::page, WordPos::op, WordPos::offset)
}

/** The text from [start] up to [end], which is not included. */
internal data class WordSelection(val start: WordPos, val end: WordPos)

/** The characters of [op] shown on its page; a paragraph split across pages shows some of its lines on each. */
internal fun shownRange(op: TextOp): IntRange {
    val l = op.layout
    if (l.lineCount == 0 || l.layoutInput.text.isEmpty()) return 0 until 0
    val first = l.getLineForVerticalPosition(op.clipTop * U + 0.5f)
    val last = max(first, l.getLineForVerticalPosition(op.clipBottom * U - 0.5f))
    return l.getLineStart(first) until l.getLineEnd(last)
}

private const val WORD_ART_AWAY = 40f

private fun Page.textOp(i: Int) = ops.getOrNull(i) as? TextOp

/**
 * The place in the text at ([x], [y]), in points on page [pi]. With [slop], only text within
 * [slop] points counts, and null means there is none; without, the nearest text counts.
 */
internal fun wordPosAt(pages: List<Page>, pi: Int, x: Float, y: Float, slop: Float?): WordPos? {
    val page = pages.getOrNull(pi) ?: return null
    var best = -1
    var bestScore = Float.MAX_VALUE
    page.ops.forEachIndexed { k, op ->
        if (op !is TextOp) return@forEachIndexed
        val p = op.local(Offset(x, y))
        val dx = max(max(op.x - p.x, p.x - (op.x + op.layout.size.width / U)), 0f)
        val dy = max(max(op.y + op.clipTop - p.y, p.y - (op.y + op.clipBottom)), 0f)
        if (slop != null && (dx > slop || dy > slop)) return@forEachIndexed
        // Being beside a line matters more than being above or below the text.
        // WordArt may be all over the page, as a watermark is, and leaves what is near other text to that.
        val score = dy * 4f + dx + if (op.stretch != null) WORD_ART_AWAY else 0f
        // Of texts one over the other, the one on top.
        if (score < bestScore || score == 0f) {
            bestScore = score
            best = k
        }
    }
    val op = page.textOp(best) ?: return null
    val p = op.local(Offset(x, y))
    val ly = if (op.clipBottom > op.clipTop) (p.y - op.y).coerceIn(op.clipTop + 0.01f, op.clipBottom - 0.01f) else op.clipTop
    val off = op.layout.getOffsetForPosition(Offset((p.x - op.x) * U, ly * U))
    val shown = shownRange(op)
    return WordPos(pi, best, if (shown.isEmpty()) off else off.coerceIn(shown.first, shown.last + 1))
}

/** The word at [pos], or the one character there when it is not in a word; null on an empty paragraph. */
internal fun wordAt(pages: List<Page>, pos: WordPos): WordSelection? {
    val op = pages.getOrNull(pos.page)?.textOp(pos.op) ?: return null
    val shown = shownRange(op)
    if (shown.isEmpty()) return null
    val off = pos.offset.coerceIn(shown.first, shown.last)
    val r = op.layout.getWordBoundary(off)
    var a = max(r.start, shown.first)
    var b = min(r.end, shown.last + 1)
    if (a >= b || op.layout.layoutInput.text.text.substring(a, b).isBlank()) {
        a = off
        b = off + 1
    }
    return WordSelection(pos.copy(offset = a), pos.copy(offset = b))
}

/** [pos] moved to the end ([forward]) or the start of the word it is in, for selecting whole words. */
internal fun snapToWord(pages: List<Page>, pos: WordPos, forward: Boolean): WordPos {
    val op = pages.getOrNull(pos.page)?.textOp(pos.op) ?: return pos
    val shown = shownRange(op)
    if (shown.isEmpty() || pos.offset <= shown.first || pos.offset > shown.last) return pos
    val r = op.layout.getWordBoundary(pos.offset)
    // Only inside a word: at its edge the place is already a word boundary.
    if (pos.offset <= r.start || pos.offset >= r.end) return pos
    return pos.copy(offset = (if (forward) r.end else r.start).coerceIn(shown.first, shown.last + 1))
}

/**
 * Calls [f] for each text op with selected text, in reading order, with the selected characters
 * [a] until [b]. Ops wholly inside the selection come even when empty, so blank lines are kept.
 * Headers and footers of pages between the first and last page of the selection are left out.
 * With [onlyPage], only that page is looked at.
 */
internal inline fun forEachSelected(
    pages: List<Page>,
    sel: WordSelection,
    onlyPage: Int = -1,
    f: (page: Int, op: Int, TextOp, a: Int, b: Int) -> Unit,
) {
    val from = if (onlyPage >= 0) max(onlyPage, sel.start.page) else sel.start.page
    val to = if (onlyPage >= 0) min(onlyPage, sel.end.page) else min(sel.end.page, pages.size - 1)
    for (pi in from..to) {
        val ops = pages[pi].ops
        for (k in ops.indices) {
            val op = ops[k] as? TextOp ?: continue
            val first = pi == sel.start.page && k == sel.start.op
            val last = pi == sel.end.page && k == sel.end.op
            if (pi == sel.start.page && k < sel.start.op) continue
            if (pi == sel.end.page && k > sel.end.op) break
            if (op.repeated && pi != sel.start.page && pi != sel.end.page) continue
            val shown = shownRange(op)
            var a = shown.first
            var b = shown.last + 1
            if (first) a = max(a, sel.start.offset)
            if (last) b = min(b, sel.end.offset)
            if (a < b || (!first && !last)) f(pi, k, op, a, max(a, b))
        }
    }
}

/**
 * The selected text: paragraphs end with a line break, tabs stay tabs, pictures are left out.
 * Table cells side by side are split by tabs, so the text pastes into a spreadsheet as a grid.
 */
internal fun selectedText(pages: List<Page>, sel: WordSelection): String {
    val sb = StringBuilder()
    var prev: TextOp? = null
    var prevPage = -1
    forEachSelected(pages, sel) { pi, _, op, a, b ->
        val p = prev
        if (p != null && op.layout !== p.layout) {
            // The part of a paragraph on the next page goes on, without a line break.
            val beside = pi == prevPage && abs((op.y + op.clipTop) - (p.y + p.clipTop)) < 1f &&
                op.x >= p.x + p.layout.size.width / U - 1f
            sb.append(if (beside) '\t' else '\n')
        }
        prevPage = pi
        val text = op.layout.layoutInput.text.text
        for (i in a until b) {
            val ch = text[i]
            when {
                ch != WordLayoutEngine.OBJ -> sb.append(ch)
                i in op.tabs -> sb.append('\t')
            }
        }
        prev = op
    }
    return sb.toString()
}

/** Everything in the body of the document, from its first to its last paragraph; null if there is no text. */
internal fun selectAll(pages: List<Page>): WordSelection? {
    fun find(reverse: Boolean, body: Boolean): WordPos? {
        val pis = if (reverse) pages.indices.reversed() else pages.indices
        for (pi in pis) {
            val ks = if (reverse) pages[pi].ops.indices.reversed() else pages[pi].ops.indices
            for (k in ks) {
                val op = pages[pi].textOp(k) ?: continue
                if (body && op.repeated) continue
                val shown = shownRange(op)
                if (shown.isEmpty()) continue
                return WordPos(pi, k, if (reverse) shown.last + 1 else shown.first)
            }
        }
        return null
    }
    val start = find(false, true) ?: find(false, false) ?: return null
    val end = find(true, true) ?: find(true, false) ?: return null
    return if (start < end) WordSelection(start, end) else null
}

/** Where a handle stands: its x, the top and bottom of its line and the [middle] of that, in points on page [page]. */
internal class HandleLine(val page: Int, val x: Float, val top: Float, val bottom: Float, val middle: Offset)

/** Where handle [h] of [sel] stands. */
internal fun handleLine(pages: List<Page>, sel: WordSelection, h: Handle): HandleLine? {
    val pos = if (h == Handle.START) sel.start else sel.end
    val op = pages.getOrNull(pos.page)?.textOp(pos.op) ?: return null
    val l = op.layout
    val len = l.layoutInput.text.length
    val off = pos.offset.coerceIn(0, len)
    // The end of a selection that stops at the end of a line belongs to that line, not the next.
    val shown = shownRange(op)
    val line = if (h == Handle.END && off > 0 && off > shown.first) l.getLineForOffset(off - 1) else l.getLineForOffset(off)
    val x = if (h == Handle.END && l.getLineForOffset(off) != line) l.getLineRight(line) else l.getHorizontalPosition(off, true)
    val at = op.stretched(Rect(op.x + x / U, op.y + l.getLineTop(line) / U, op.x + x / U, op.y + l.getLineBottom(line) / U))
    val turn = op.stance.turn ?: return HandleLine(pos.page, at.left, at.top, at.bottom, at.center)
    val foot = turn.apply(at.bottomLeft)
    val head = turn.apply(at.topLeft)
    return HandleLine(pos.page, foot.x, min(head.y, foot.y), foot.y, turn.apply(at.center))
}

/** The highlight of [sel] on page [pi]: for each text op, the path to fill, in that op's layout pixels. */
internal fun selectionPaths(pages: List<Page>, sel: WordSelection, pi: Int): List<Pair<TextOp, Path>> {
    val out = ArrayList<Pair<TextOp, Path>>()
    forEachSelected(pages, sel, onlyPage = pi) { _, _, op, a, b ->
        if (a < b) out.add(op to op.layout.getPathForRange(a, b))
    }
    return out
}

/**
 * Selection gestures on the pages of a Word document. Points come in pixels of the box around
 * the page list; [places] knows where the pages are in it.
 */
internal class WordSelector(
    private val pages: List<Page>,
    private val places: ItemPlaces,
    private val get: () -> WordSelection?,
    private val set: (WordSelection?) -> Unit,
    /** Called when a long press selects something, for touch feedback. */
    private val onSelected: () -> Unit,
    /** Grip radius of a handle, in pixels. */
    private val handleRadius: Float,
    /** How near the finger must be to text for a long press to select it, in pixels. */
    private val slop: Float,
) : SelectionTarget {
    private var word: WordSelection? = null
    private var fixed: WordPos? = null

    private class Hit(val page: Int, val x: Float, val y: Float, val scale: Float)

    /** [p] in points on the page nearest to it. */
    private fun locate(p: Offset): Hit? {
        val i = places.nearest(p) ?: return null
        val local = places.toItem(i, p) ?: return null
        val w = places.sizeOf(i)?.width ?: return null
        val s = w / pages[i].widthPt
        return Hit(i, local.x / s, local.y / s, s)
    }

    /** A point in points on page [page], in pixels of the box. */
    private fun toBox(page: Int, x: Float, y: Float): Offset? {
        val w = places.sizeOf(page)?.width ?: return null
        val s = w / pages[page].widthPt
        return places.toBox(page, Offset(x * s, y * s))
    }

    override val hasSelection: Boolean get() = get() != null

    override fun handleAt(p: Offset, touch: Float): Handle? {
        val sel = get() ?: return null
        var best: Handle? = null
        var bestDist = touch
        for (h in Handle.entries) {
            val line = handleLine(pages, sel, h) ?: continue
            val tip = toBox(line.page, line.x, line.bottom) ?: continue
            val d = (handleGrip(h, tip, handleRadius) - p).getDistance()
            if (d <= bestDist) {
                bestDist = d
                best = h
            }
        }
        return best
    }

    override fun handlePoint(h: Handle): Offset? {
        val sel = get() ?: return null
        val line = handleLine(pages, sel, h) ?: return null
        return toBox(line.page, line.middle.x, line.middle.y)
    }

    override fun selectAt(p: Offset): Boolean {
        val hit = locate(p) ?: return false
        val pos = wordPosAt(pages, hit.page, hit.x, hit.y, slop / hit.scale) ?: return false
        val w = wordAt(pages, pos) ?: return false
        word = w
        fixed = null
        set(w)
        onSelected()
        return true
    }

    override fun grab(h: Handle) {
        val sel = get() ?: return
        word = null
        fixed = if (h == Handle.START) sel.end else sel.start
    }

    override fun dragTo(p: Offset) {
        val hit = locate(p) ?: return
        val pos = wordPosAt(pages, hit.page, hit.x, hit.y, null) ?: return
        val f = fixed
        if (f != null) {
            // Never empty: the handle stops one character short of the other.
            if (pos != f) set(if (pos < f) WordSelection(pos, f) else WordSelection(f, pos))
            return
        }
        val w = word ?: return
        set(
            when {
                pos < w.start -> WordSelection(snapToWord(pages, pos, false), w.end)
                pos > w.end -> WordSelection(w.start, snapToWord(pages, pos, true))
                else -> w
            },
        )
    }

    override fun clear() {
        word = null
        fixed = null
        set(null)
    }

    /** Where to show the toolbar: around the selection, as far as it is on screen, in the window's root. */
    fun toolbarRect(): Rect? {
        val sel = get() ?: return null
        val shown = places.shown()
        if (shown.isEmpty() || sel.end.page < shown.first() || sel.start.page > shown.last()) return null
        val box = places.boxSize
        val a = handleLine(pages, sel, Handle.START)
        val b = handleLine(pages, sel, Handle.END)
        val top = a?.let { toBox(it.page, it.x, it.top) }
        val bottom = b?.let { toBox(it.page, it.x, it.bottom) }
        val oneLine = a != null && b != null && a.page == b.page && a.top == b.top
        val left = if (oneLine && top != null && bottom != null) min(top.x, bottom.x) else 0f
        val right = if (oneLine && top != null && bottom != null) max(top.x, bottom.x) else box.width.toFloat()
        val y1 = top?.y ?: 0f
        val y2 = bottom?.y ?: box.height.toFloat()
        return places.boxToRoot(Rect(left, y1, right, max(y1 + 1f, y2)))
    }
}
