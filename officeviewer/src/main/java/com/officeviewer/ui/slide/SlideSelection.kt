package com.officeviewer.ui.slide

import androidx.compose.ui.geometry.Offset
import androidx.compose.ui.geometry.Rect
import com.officeviewer.model.ShapeElement
import com.officeviewer.model.Slide
import com.officeviewer.model.TableElement
import com.officeviewer.model.TextBody
import com.officeviewer.ui.Handle
import com.officeviewer.ui.ItemPlaces
import com.officeviewer.ui.SelectionTarget
import com.officeviewer.ui.handleGrip
import kotlin.math.cos
import kotlin.math.max
import kotlin.math.min
import kotlin.math.sin

/**
 * Where the box of a text body is on its slide: its top-left corner ([x], [y]) and size [w] × [h]
 * in points, turned by [turn] degrees about its centre. [cell] says it is a table cell.
 */
internal class BodyFrame(
    val body: TextBody,
    val laid: LaidText,
    val x: Float,
    val y: Float,
    val w: Float,
    val h: Float,
    val turn: Float,
    val cell: Boolean,
) {
    /** Left and top of the laid-out text, in points from the box's corner. */
    val textLeft get() = body.insetLeft / EMU_PT
    val textTop get() = textTop(body, laid, h)

    private fun turned(px: Float, py: Float, degrees: Float): Offset {
        if (degrees % 360f == 0f) return Offset(px, py)
        val a = Math.toRadians(degrees.toDouble())
        val dx = px - w / 2
        val dy = py - h / 2
        return Offset((dx * cos(a) - dy * sin(a)).toFloat() + w / 2, (dx * sin(a) + dy * cos(a)).toFloat() + h / 2)
    }

    /** A point of the slide, in points from the box's corner, its turn undone. */
    fun toBox(sx: Float, sy: Float): Offset = turned(sx - x, sy - y, -turn)

    /** A point in points from the box's corner, on the slide. */
    fun toSlide(bx: Float, by: Float): Offset = turned(bx, by, turn).let { Offset(it.x + x, it.y + y) }

    /** A point of the laid-out text, on the slide. */
    fun textToSlide(tx: Float, ty: Float): Offset = toSlide(tx + textLeft, ty + textTop)
}

/** The text boxes of [slide] that have laid-out text, back to front, as they are drawn. */
internal fun bodyFrames(slide: Slide, scene: SlideScene): List<BodyFrame> {
    val out = ArrayList<BodyFrame>()
    for (el in slide.elements) {
        when (el) {
            is ShapeElement -> {
                val body = el.text ?: continue
                val laid = scene.texts[body] ?: continue
                val xf = el.xf
                // As SlidePainter.inBox draws it: a vertical flip turns text upside down.
                val turn = xf.rotation + if (xf.flipV) 180f else 0f
                out.add(BodyFrame(body, laid, xf.x / EMU_PT, xf.y / EMU_PT, xf.w / EMU_PT, xf.h / EMU_PT, turn, false))
            }
            is TableElement -> {
                val (colX, rowY) = tableGrid(scene, el)
                el.rows.forEachIndexed { r, row ->
                    row.cells.forEachIndexed { c, cell ->
                        if (cell.merged || c >= colX.size - 1) return@forEachIndexed
                        val laid = scene.texts[cell.text] ?: return@forEachIndexed
                        val cx = colX[c]
                        val cy = rowY[r]
                        val cw = colX[min(c + cell.gridSpan, colX.size - 1)] - cx
                        val ch = rowY[min(r + cell.rowSpan, rowY.size - 1)] - cy
                        out.add(BodyFrame(cell.text, laid, el.xf.x / EMU_PT + cx, el.xf.y / EMU_PT + cy, cw, ch, 0f, true))
                    }
                }
            }
            else -> Unit
        }
    }
    return out
}

/** A place in a text body: before character [offset] of paragraph [para]. */
internal data class SlidePos(val para: Int, val offset: Int) : Comparable<SlidePos> {
    override fun compareTo(other: SlidePos): Int = compareValuesBy(this, other, SlidePos::para, SlidePos::offset)
}

/** Text of [body] on slide [slide], from [start] up to [end], which is not included. */
internal class SlideSelection(val slide: Int, val body: TextBody, val start: SlidePos, val end: SlidePos)

/**
 * The place in [laid] at ([tx], [ty]), in points from the top-left of the laid-out text. With
 * [slop], only text within [slop] points counts; without, the nearest paragraph counts.
 */
internal fun slidePosAt(laid: LaidText, tx: Float, ty: Float, slop: Float?): SlidePos? {
    var best = -1
    var bestScore = Float.MAX_VALUE
    laid.paras.forEachIndexed { i, p ->
        if (!p.visible) return@forEachIndexed
        val dx = max(max(p.x - tx, tx - (p.x + p.layout.size.width / U)), 0f)
        val dy = max(max(p.y - ty, ty - (p.y + p.layout.size.height / U)), 0f)
        if (slop != null && (dx > slop || dy > slop)) return@forEachIndexed
        val score = dy * 4f + dx
        if (score < bestScore) {
            bestScore = score
            best = i
        }
    }
    val p = laid.paras.getOrNull(best) ?: return null
    val ly = (ty - p.y).coerceIn(0f, p.layout.size.height / U - 0.01f)
    return SlidePos(best, p.layout.getOffsetForPosition(Offset((tx - p.x) * U, ly * U)))
}

/** The word at [pos], or the one character there when it is not in a word. */
internal fun slideWordAt(laid: LaidText, pos: SlidePos): Pair<SlidePos, SlidePos>? {
    val layout = laid.paras.getOrNull(pos.para)?.layout ?: return null
    val text = layout.layoutInput.text.text
    if (text.isEmpty()) return null
    val off = pos.offset.coerceIn(0, text.length - 1)
    val r = layout.getWordBoundary(off)
    var a = r.start
    var b = r.end
    if (a >= b || text.substring(a, b).isBlank()) {
        a = off
        b = off + 1
    }
    return SlidePos(pos.para, a) to SlidePos(pos.para, b)
}

/** [pos] moved to the end ([forward]) or the start of the word it is in. */
internal fun slideSnapToWord(laid: LaidText, pos: SlidePos, forward: Boolean): SlidePos {
    val layout = laid.paras.getOrNull(pos.para)?.layout ?: return pos
    if (pos.offset <= 0 || pos.offset >= layout.layoutInput.text.length) return pos
    val r = layout.getWordBoundary(pos.offset)
    if (pos.offset <= r.start || pos.offset >= r.end) return pos
    return pos.copy(offset = if (forward) r.end else r.start)
}

/** Everything in [laid]; null when it has no text. */
internal fun slideSelectAll(laid: LaidText): Pair<SlidePos, SlidePos>? {
    val first = laid.paras.indexOfFirst { it.visible }
    val last = laid.paras.indexOfLast { it.visible }
    if (first < 0) return null
    return SlidePos(first, 0) to SlidePos(last, laid.paras[last].layout.layoutInput.text.length)
}

/** For each paragraph with selected text: its index and the selected characters. */
internal fun slideSelectedRanges(laid: LaidText, start: SlidePos, end: SlidePos): List<Pair<Int, IntRange>> {
    val out = ArrayList<Pair<Int, IntRange>>()
    for (i in start.para..min(end.para, laid.paras.size - 1)) {
        val p = laid.paras[i]
        if (!p.visible) {
            out.add(i to IntRange.EMPTY)
            continue
        }
        val len = p.layout.layoutInput.text.length
        val a = if (i == start.para) start.offset.coerceIn(0, len) else 0
        val b = if (i == end.para) end.offset.coerceIn(0, len) else len
        out.add(i to (a until max(a, b)))
    }
    return out
}

/** The selected text, one line per paragraph. */
internal fun slideSelectedText(laid: LaidText, start: SlidePos, end: SlidePos): String =
    slideSelectedRanges(laid, start, end).joinToString("\n") { (i, r) ->
        if (r.isEmpty()) "" else laid.paras[i].layout.layoutInput.text.text.substring(r.first, r.last + 1)
    }

/** Where handle [h] stands: its x and the top and bottom of its line, in points of the laid-out text. */
internal fun slideHandleLine(laid: LaidText, start: SlidePos, end: SlidePos, h: Handle): Triple<Float, Float, Float>? {
    val pos = if (h == Handle.START) start else end
    val p = laid.paras.getOrNull(pos.para) ?: return null
    val l = p.layout
    val off = pos.offset.coerceIn(0, l.layoutInput.text.length)
    val line = if (h == Handle.END && off > 0) l.getLineForOffset(off - 1) else l.getLineForOffset(off)
    val x = if (h == Handle.END && l.getLineForOffset(off) != line) l.getLineRight(line) else l.getHorizontalPosition(off, true)
    return Triple(p.x + x / U, p.y + l.getLineTop(line) / U, p.y + l.getLineBottom(line) / U)
}

/**
 * Selection gestures on the slides of a presentation: within one text box or table cell at a
 * time, as in PowerPoint. Points come in pixels of the box around the slide list; [places]
 * knows where the slides are in it, and [scenes] holds the laid-out slides.
 */
internal class SlideSelector(
    private val slides: List<Slide>,
    private val slideWidthPt: Float,
    private val places: ItemPlaces,
    private val scenes: Map<Int, SlideScene>,
    private val get: () -> SlideSelection?,
    private val set: (SlideSelection?) -> Unit,
    private val onSelected: () -> Unit,
    private val handleRadius: Float,
    private val slop: Float,
) : SelectionTarget {
    private var word: Pair<SlidePos, SlidePos>? = null
    private var fixed: SlidePos? = null

    private fun scale(i: Int): Float? = places.sizeOf(i)?.width?.let { it / slideWidthPt }

    /** [p] in points on slide [i]. */
    private fun toSlide(i: Int, p: Offset): Offset? {
        val s = scale(i) ?: return null
        return places.toItem(i, p)?.let { Offset(it.x / s, it.y / s) }
    }

    /** A point in points on slide [i], in pixels of the box. */
    private fun fromSlide(i: Int, p: Offset): Offset? {
        val s = scale(i) ?: return null
        return places.toBox(i, Offset(p.x * s, p.y * s))
    }

    private fun frameOf(sel: SlideSelection): BodyFrame? {
        val scene = scenes[sel.slide] ?: return null
        val slide = slides.getOrNull(sel.slide) ?: return null
        return bodyFrames(slide, scene).firstOrNull { it.body === sel.body }
    }

    /** Handle [h]'s tip and the middle of its line, in pixels of the box. */
    private fun handle(sel: SlideSelection, h: Handle): Pair<Offset, Offset>? {
        val f = frameOf(sel) ?: return null
        val (x, top, bottom) = slideHandleLine(f.laid, sel.start, sel.end, h) ?: return null
        val tip = fromSlide(sel.slide, f.textToSlide(x, bottom)) ?: return null
        val mid = fromSlide(sel.slide, f.textToSlide(x, (top + bottom) / 2)) ?: return null
        return tip to mid
    }

    override val hasSelection: Boolean get() = get() != null

    override fun handleAt(p: Offset, touch: Float): Handle? {
        val sel = get() ?: return null
        var best: Handle? = null
        var bestDist = touch
        for (h in Handle.entries) {
            val (tip, _) = handle(sel, h) ?: continue
            val d = (handleGrip(h, tip, handleRadius) - p).getDistance()
            if (d <= bestDist) {
                bestDist = d
                best = h
            }
        }
        return best
    }

    override fun handlePoint(h: Handle): Offset? = get()?.let { handle(it, h)?.second }

    override fun selectAt(p: Offset): Boolean {
        val i = places.nearest(p) ?: return false
        val scene = scenes[i] ?: return false
        val slide = slides.getOrNull(i) ?: return false
        val sp = toSlide(i, p) ?: return false
        val s = scale(i) ?: return false
        val slopPt = slop / s
        // The text in front wins.
        for (f in bodyFrames(slide, scene).asReversed()) {
            val b = f.toBox(sp.x, sp.y)
            if (b.x < -slopPt || b.y < -slopPt || b.x > f.w + slopPt || b.y > f.h + slopPt) continue
            val pos = slidePosAt(f.laid, b.x - f.textLeft, b.y - f.textTop, slopPt) ?: continue
            val w = slideWordAt(f.laid, pos) ?: continue
            word = w
            fixed = null
            set(SlideSelection(i, f.body, w.first, w.second))
            onSelected()
            return true
        }
        return false
    }

    override fun grab(h: Handle) {
        val sel = get() ?: return
        word = null
        fixed = if (h == Handle.START) sel.end else sel.start
    }

    override fun dragTo(p: Offset) {
        val sel = get() ?: return
        val f = frameOf(sel) ?: return
        val sp = toSlide(sel.slide, p) ?: return
        val b = f.toBox(sp.x, sp.y)
        val pos = slidePosAt(f.laid, b.x - f.textLeft, b.y - f.textTop, null) ?: return
        val fx = fixed
        if (fx != null) {
            if (pos != fx) set(if (pos < fx) SlideSelection(sel.slide, sel.body, pos, fx) else SlideSelection(sel.slide, sel.body, fx, pos))
            return
        }
        val (ws, we) = word ?: return
        val (a, z) = when {
            pos < ws -> slideSnapToWord(f.laid, pos, false) to we
            pos > we -> ws to slideSnapToWord(f.laid, pos, true)
            else -> ws to we
        }
        set(SlideSelection(sel.slide, sel.body, a, z))
    }

    override fun clear() {
        word = null
        fixed = null
        set(null)
    }

    /** All the text of the box the selection is in. */
    fun selectAll() {
        val sel = get() ?: return
        val f = frameOf(sel) ?: return
        val (a, z) = slideSelectAll(f.laid) ?: return
        set(SlideSelection(sel.slide, sel.body, a, z))
    }

    /** The selected text. */
    fun text(): String? {
        val sel = get() ?: return null
        val f = frameOf(sel) ?: return null
        return slideSelectedText(f.laid, sel.start, sel.end)
    }

    /** Where to show the toolbar, in the window's root: around the selection, as far as it is on screen. */
    fun toolbarRect(): Rect? {
        val sel = get() ?: return null
        val f = frameOf(sel) ?: return null
        val a = slideHandleLine(f.laid, sel.start, sel.end, Handle.START) ?: return null
        val b = slideHandleLine(f.laid, sel.start, sel.end, Handle.END) ?: return null
        val points = listOf(
            f.textToSlide(a.first, a.second), f.textToSlide(a.first, a.third),
            f.textToSlide(b.first, b.second), f.textToSlide(b.first, b.third),
        ).map { fromSlide(sel.slide, it) ?: return null }
        return places.boxToRoot(Rect(points.minOf { it.x }, points.minOf { it.y }, points.maxOf { it.x }, points.maxOf { it.y }))
    }
}
