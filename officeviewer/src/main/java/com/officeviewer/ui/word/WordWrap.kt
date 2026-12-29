package com.officeviewer.ui.word

import com.officeviewer.model.TextWrap
import kotlin.math.max
import kotlin.math.min

/** From [left] to [right], in points. */
internal data class Span(val left: Float, val right: Float) {
    val width get() = right - left
}

/** The outline that [wrap] has, of an object of [w] by [h] points at ([x], [y]). */
internal data class Outline(val x: Float, val y: Float, private val w: Float, private val h: Float, private val wrap: TextWrap) {
    /**
     * Where it is over a line from [top] to [bottom], from left to right and with the distance text keeps; in one part unless
     * [openings] are left out.
     */
    fun taken(top: Float, bottom: Float, openings: Boolean): List<Span> {
        val points = wrap.outline.orEmpty()
        val from = top - wrap.bottomPt
        val to = bottom + wrap.topPt
        fun px(i: Int) = x + points[i % points.size].x * w
        fun py(i: Int) = y + points[i % points.size].y * h
        // Between two heights that corners are at, the sides are straight: what is inside are the parts between two of them.
        val heights = (points.indices.map { py(it) }.filter { it > from && it < to } + from + to).distinct().sorted()
        val parts = ArrayList<Span>()
        for ((a, b) in heights.zipWithNext()) {
            val middle = (a + b) / 2
            val sides = points.indices.filter { (py(it) <= middle) != (py(it + 1) <= middle) }.map { i ->
                fun at(height: Float) = px(i) + (px(i + 1) - px(i)) * ((height - py(i)) / (py(i + 1) - py(i))).coerceIn(0f, 1f)
                Span(min(at(a), at(b)), max(at(a), at(b))) to at(middle)
            }.sortedBy { it.second }
            for (k in 0 until sides.size - 1 step 2) parts.add(Span(sides[k].first.left - wrap.leftPt, max(sides[k].first.right, sides[k + 1].first.right) + wrap.rightPt))
        }
        if (parts.isEmpty()) return parts
        if (!openings) return listOf(Span(parts.minOf { it.left }, parts.maxOf { it.right }))
        val out = ArrayList<Span>()
        for (p in parts.sortedBy { it.left }) {
            val last = out.lastOrNull()
            if (last != null && p.left <= last.right) out[out.size - 1] = Span(last.left, max(last.right, p.right)) else out.add(p)
        }
        return out
    }
}

/**
 * An area text stays out of: that of an object, with the distance text keeps from it, which is [leftGap] and [rightGap]
 * at the sides where a table may be closer. In points, on a page or in a cell.
 */
internal data class Zone(
    val left: Float, val top: Float, val right: Float, val bottom: Float, val kind: TextWrap.Kind, val sides: TextWrap.Sides,
    val outline: Outline? = null, val leftGap: Float = 0f, val rightGap: Float = 0f,
) {
    /** What a table stays out of. */
    fun forTables() = if (leftGap == 0f && rightGap == 0f) this else copy(left = left + leftGap, right = right - rightGap, leftGap = 0f, rightGap = 0f)

    fun moved(dx: Float, dy: Float) =
        copy(left = left + dx, top = top + dy, right = right + dx, bottom = bottom + dy, outline = outline?.let { it.copy(x = it.x + dx, y = it.y + dy) })

    /** What a line from [top] to [bottom] cannot have text in, from left to right. */
    private fun taken(top: Float, bottom: Float): List<Span> = outline?.taken(top, bottom, openings = kind == TextWrap.Kind.THROUGH) ?: listOf(Span(left, right))

    fun crosses(top: Float, bottom: Float) = this.top < bottom - EPS && this.bottom > top + EPS

    /** Whether it is over any of a column from [left] to [right]. */
    fun over(left: Float, right: Float) = this.left < right - EPS && this.right > left + EPS

    companion object {
        const val EPS = 0.05f

        /** Word leaves room narrower than an inch empty. */
        private const val LEAST = 72f

        /** The zone around an object at ([x], [y]). */
        fun around(x: Float, y: Float, w: Float, h: Float, wrap: TextWrap): Zone {
            val points = wrap.outline?.takeIf { it.size >= 3 && (wrap.kind == TextWrap.Kind.TIGHT || wrap.kind == TextWrap.Kind.THROUGH) }
                ?: return Zone(x - wrap.leftPt, y - wrap.topPt, x + w + wrap.rightPt, y + h + wrap.bottomPt, wrap.kind, wrap.sides, leftGap = wrap.leftPt, rightGap = wrap.rightPt)
            return Zone(
                x + points.minOf { it.x } * w - wrap.leftPt, y + points.minOf { it.y } * h - wrap.topPt,
                x + points.maxOf { it.x } * w + wrap.rightPt, y + points.maxOf { it.y } * h + wrap.bottomPt,
                wrap.kind, wrap.sides, Outline(x, y, w, h, wrap),
            )
        }

        /** Where in a column from [left] to [right] there is room for a line from [top] to [bottom]. */
        fun room(zones: List<Zone>, left: Float, right: Float, top: Float, bottom: Float): List<Span> {
            var free = listOf(Span(left, right))
            var cut = false
            for (z in zones) {
                if (!z.crosses(top, bottom) || !z.over(left, right)) continue
                if (z.kind == TextWrap.Kind.TOP_AND_BOTTOM) return emptyList()
                val taken = z.taken(top, bottom)
                if (taken.isEmpty()) continue
                cut = true
                val before = z.left - left
                val after = right - z.right
                val useBefore = z.sides == TextWrap.Sides.BOTH || z.sides == TextWrap.Sides.LEFT || (z.sides == TextWrap.Sides.LARGEST && before >= after)
                val useAfter = z.sides == TextWrap.Sides.BOTH || z.sides == TextWrap.Sides.RIGHT || (z.sides == TextWrap.Sides.LARGEST && before < after)
                val open = ArrayList<Span>()
                if (useBefore) open.add(Span(left, taken.first().left))
                if (z.sides == TextWrap.Sides.BOTH) taken.zipWithNext { a, b -> open.add(Span(a.right, b.left)) }
                if (useAfter) open.add(Span(taken.last().right, right))
                free = free.flatMap { s -> open.map { Span(max(s.left, it.left), min(s.right, it.right)) }.filter { it.width > 0 } }
            }
            return if (cut) free.filter { it.width >= LEAST } else free
        }
    }
}

/** Says where the lines of a paragraph have room, one after the other. */
internal interface LineRoom {
    /**
     * Where line [line] can have text when it is [height] points high, from the left edge of the text; null when it and all
     * after it have the full width. It is asked again for the same line when that turns out to be higher.
     */
    fun spans(line: Int, height: Float): List<Span>?

    /** Whether [line], the last one asked for, had to go down past an object. */
    fun isMovedDown(line: Int): Boolean
}

/** The lines of a paragraph that goes through text boxes of several widths, the first of them [width] points wide. */
internal class LinesByBox(width: Float) : LineRoom {
    private val widths = sortedMapOf(0 to width)
    val widest: Float get() = widths.values.max()

    /** Lines from [line] on are in a box [width] points wide; returns whether that is new. */
    fun from(line: Int, width: Float): Boolean = widths.put(line, width) != width

    override fun spans(line: Int, height: Float) = listOf(Span(0f, widths.entries.last { it.key <= line }.value))

    override fun isMovedDown(line: Int) = false
}

/**
 * The lines of a paragraph [width] points wide with its left edge at [left], that go around objects. Those placed on one
 * page stay as they are when the rest is laid out on the next.
 */
internal class LinesAround(private val left: Float, private val width: Float) : LineRoom {
    /** What each line was given; null for one with the full width. */
    private val given = ArrayList<List<Span>?>()
    private val tops = ArrayList<Float>()
    private val heights = ArrayList<Float>()

    /** The room left above each line because there was none beside an object. */
    private val gaps = ArrayList<Float>()
    private var from = 0
    private var y = 0f
    private var zones = emptyList<Zone>()

    /** Lines from this one on have the full width. */
    var rest = 0
        private set

    /** Lays out from line [line] on, which is at [y] of a page or cell with [zones]. */
    fun begin(line: Int, y: Float, zones: List<Zone>) {
        for (list in listOf(given, tops, heights, gaps)) while (list.size > line) list.removeAt(list.size - 1)
        while (given.size < line) {
            given.add(null)
            tops.add(0f)
            heights.add(0f)
            gaps.add(0f)
        }
        from = line
        this.y = y
        this.zones = zones
        rest = line
    }

    override fun spans(line: Int, height: Float): List<Span>? {
        if (line < from) return given[line] ?: listOf(Span(0f, width))
        for (list in listOf(given, tops, heights, gaps)) while (list.size > line) list.removeAt(list.size - 1)
        val start = if (line == from) y else tops[line - 1] + heights[line - 1]
        var top = start
        var room: List<Span>? = null
        while (true) {
            if (zones.none { it.bottom > top + Zone.EPS }) break
            val free = Zone.room(zones, left, left + width, top, top + height)
            if (free.isNotEmpty()) {
                room = free.map { Span(it.left - left, it.right - left) }
                break
            }
            val near = zones.filter { it.crosses(top, top + height) }
            val end = near.minOf { it.bottom }
            // Beside an outline there may be room before its end.
            top = if (near.any { it.outline != null }) min(end, top + STEP) else end
        }
        // A line moved down is told apart from those after it, even with the full width.
        if (room == null && top > start + 0.5f) room = listOf(Span(0f, width))
        given.add(room)
        tops.add(top)
        heights.add(height)
        gaps.add(top - start)
        rest = if (room == null) line else line + 1
        return room
    }

    override fun isMovedDown(line: Int) = gaps.getOrElse(line) { 0f } > 0.5f

    private companion object {
        /** How far down each time to look for room beside an outline. */
        const val STEP = 3f
    }

    /** Where each line of [m] is, counted like the place [begin] was given; those before that line are at 0. */
    fun places(m: Para): FloatArray {
        val out = FloatArray(m.lineCount)
        var at = y
        for (i in from until m.lineCount) {
            at += gaps.getOrElse(i) { 0f }
            out[i] = at
            at += m.lineBottom(i) - m.lineTop(i)
        }
        return out
    }
}
