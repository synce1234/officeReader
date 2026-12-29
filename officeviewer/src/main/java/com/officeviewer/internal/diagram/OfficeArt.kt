package com.officeviewer.internal.diagram

import com.officeviewer.internal.Colors
import com.officeviewer.internal.ole.LE
import com.officeviewer.internal.shape.OldFormula
import com.officeviewer.internal.shape.OldPath
import com.officeviewer.internal.shape.OldShapes
import com.officeviewer.internal.shape.OldSpace
import com.officeviewer.model.Fill
import com.officeviewer.model.GeomPath
import com.officeviewer.model.ImageData
import com.officeviewer.model.LineStyle
import com.officeviewer.model.PictureLook
import com.officeviewer.model.Transform
import com.officeviewer.model.WrapPoint

/** What DOC, XLS and PPT files share in how they keep a shape: a container of records, some of them tables of properties. */
internal object OfficeArt {
    const val SHAPE = 0xF004
    private const val GROUP_AREA = 0xF009
    private const val SHAPE_ID = 0xF00A
    private const val GROUP_ANCHOR = 0xF00F
    private const val CLIENT_ANCHOR = 0xF010

    /** Tables of properties: the first, and those of later versions. */
    private val TABLES = setOf(0xF00B, 0xF121, 0xF122)

    private const val PICTURE = 0x0104
    private const val HIDDEN = 0x03BF
    private const val ROTATION = 0x0004
    private const val LETTERS = 0x00C0
    private const val LETTERS_FONT = 0x00C5
    private const val LETTERS_BOOLS = 0x00FF
    private const val ITALIC = 0x0010
    private const val BOLD = 0x0020
    private const val IS_LETTERS = 0x4000

    /** Properties for what is cut off the left, top, right and bottom of a picture. */
    private val CROPS = listOf(0x0102, 0x0100, 0x0103, 0x0101)
    private const val PACKAGE = 0x03A9
    private const val OUTLINE = 0x0383
    private const val VERTICES = 0x0145
    private const val SEGMENTS = 0x0146
    private const val ADJUST = 0x0147
    private const val ADJUSTS = 8
    private const val LIMO = 0x0153
    private const val FORMULAS = 0x0156

    /** What formulas call the value of the first of them. */
    private const val FIRST_VALUE = 0x0400
    private const val TEXT = 0x0080
    private const val CLIENT_TEXT = 0xF00D

    /** An array starts with how many there are, for how many there is room, and the size of one. */
    private const val ARRAY_HEADER = 6

    /** Said for the size of points of two bytes a number instead of four. */
    private const val SHORT_POINTS = 0xFFF0

    /** A record of [type] in [data], what it holds starting at [from] and ending before [end]. */
    class Record(val data: ByteArray, val type: Int, val from: Int, val end: Int) {
        val start: Int get() = from - 8

        fun children(): List<Record> = records(data, from, end)

        /** For a table of properties: gives [f] the number and the value of each. */
        inline fun properties(f: (Int, Int) -> Unit) {
            for (i in 0 until minOf(LE.u16(data, start) ushr 4, (end - from) / 6)) f(LE.u16(data, from + i * 6) and 0x3FFF, LE.i32(data, from + i * 6 + 2))
        }
    }

    private fun tableOfProperties(tables: List<Record>): Map<Int, Int> {
        val out = HashMap<Int, Int>()
        for (t in tables) t.properties { id, v -> if (id !in out) out[id] = v }
        return out
    }

    /** The records of [data] from [from] on, up to the first that does not end before [to]. */
    fun records(data: ByteArray, from: Int, to: Int): List<Record> {
        val out = ArrayList<Record>()
        var p = from
        while (p + 8 <= to) {
            val length = LE.i32(data, p + 4)
            if (length < 0 || length > to - p - 8) break
            out.add(Record(data, LE.u16(data, p + 2), p + 8, p + 8 + length))
            p += 8 + length
        }
        return out
    }

    /** A shape in [data], what it consists of starting at [from] and ending before [to]. */
    class Shape(val data: ByteArray, val from: Int, val to: Int) {
        /** The number of its picture among those of the file, from 1; 0 without one. */
        val picture: Int get() = property(PICTURE) ?: 0

        /** What other parts of the file call it by; 0 when it does not say. */
        val id: Int get() = record(SHAPE_ID, 4)?.let { LE.i32(data, it.from) } ?: 0

        /** For a group: the left, top, right and bottom of the area its shapes are measured in. */
        val groupArea: IntArray? get() = rectangle(GROUP_AREA)

        /** The text of a shape that is drawn as letters itself; null for any other. */
        val letters: String? get() = string(LETTERS)?.takeIf { it.isNotBlank() && (OldShapes.isWordArt(type) || isSet(LETTERS_BOOLS, IS_LETTERS)) }
        val lettersFont: String? get() = string(LETTERS_FONT)?.takeIf { it.isNotBlank() }
        val lettersBold: Boolean get() = isSet(LETTERS_BOOLS, BOLD)
        val lettersItalic: Boolean get() = isSet(LETTERS_BOOLS, ITALIC)

        private fun string(id: Int): String? = longValue(id)?.toString(Charsets.UTF_16LE)?.substringBefore('\u0000')

        /** Whether [bit] of property [id] is given and set; the high half says which bits of the low one count. */
        private fun isSet(id: Int, bit: Int) = property(id)?.let { it and (bit shl 16) != 0 && it and bit != 0 } == true

        /** For a shape in a group: its left, top, right and bottom there. */
        val groupAnchor: IntArray? get() = rectangle(GROUP_ANCHOR)

        val hidden: Boolean get() = property(HIDDEN)?.let { it and 0x20000 != 0 && it and 0x2 != 0 } == true

        /** Where it is on a sheet; null for a shape in a group. */
        val anchor: ByteArray? get() = record(CLIENT_ANCHOR, 18)?.let { data.copyOfRange(it.from, it.from + 18) }

        /** The Office package kept with the shape by programs that know more than the file format can say. */
        val savedPackage: ByteArray? get() = longValue(PACKAGE)

        /** The outline text goes around; null for the frame of the shape. */
        val wrapOutline: List<WrapPoint>? get() {
            val points = points(OUTLINE) ?: return null
            return WrapPoint.outline(points.size) { points[it] }
        }

        /** The points in property [id]. */
        private fun points(id: Int): List<Pair<Int, Int>>? {
            val points = longValue(id)?.takeIf { it.size >= ARRAY_HEADER } ?: return null
            val short = LE.u16(points, 4) == SHORT_POINTS
            val size = if (short) 4 else 8
            val count = LE.u16(points, 0)
            if (count * size > points.size - ARRAY_HEADER) return null
            return List(count) { i ->
                val at = ARRAY_HEADER + i * size
                if (short) LE.i16(points, at) to LE.i16(points, at + 2) else LE.i32(points, at) to LE.i32(points, at + 4)
            }
        }

        /** What the shape is: see [OldShapes]. */
        val type: Int get() = record(SHAPE_ID, 8)?.let { LE.u16(data, it.start) ushr 4 } ?: 0

        /** Whether it is mirrored, from left to right and from top to bottom. */
        val flips: Pair<Boolean, Boolean> get() = (record(SHAPE_ID, 8)?.let { LE.i32(data, it.from + 4) } ?: 0).let { (it and 0x40 != 0) to (it and 0x80 != 0) }

        /** Degrees it is turned clockwise. */
        val rotation: Float get() = (property(ROTATION) ?: 0) / 65536f

        /** The parts of its picture cut off at the left, top, right and bottom. */
        val crops: List<Float> get() = CROPS.map { (property(it) ?: 0) / 65536f }

        /** Which text of the document it has, from 1, in the high half, and which of the boxes that text runs through it is in the low one. */
        val text: Int get() = record(CLIENT_TEXT, 4)?.let { LE.i32(data, it.from) } ?: property(TEXT) ?: 0

        /** All its properties by their numbers; those too long for the table with their size. */
        fun properties(): Map<Int, Int> = tableOfProperties(records(data, from, to).filter { it.type in TABLES })

        /** What it is adjusted to, null where that is as usual. */
        val adjust: List<Int?> get() = properties().let { all -> List(ADJUSTS) { all[ADJUST + it] } }

        /** What its formulas give when it is in [space]. */
        private fun values(space: OldSpace): List<Double> {
            val formulas = longValue(FORMULAS)?.takeIf { it.size >= ARRAY_HEADER } ?: return emptyList()
            val adjust = adjust
            val out = ArrayList<Double>()
            for (i in 0 until minOf(LE.u16(formulas, 0), (formulas.size - ARRAY_HEADER) / 8, OldFormula.MOST)) {
                val at = ARRAY_HEADER + i * 8
                val kind = LE.u16(formulas, at)
                fun p(n: Int): Double {
                    val v = LE.u16(formulas, at + 2 * n)
                    if (kind and (0x1000 shl n) == 0) return v.toDouble()
                    return when (v) {
                        in ADJUST until ADJUST + ADJUSTS -> (adjust[v - ADJUST] ?: 0).toDouble()
                        in FIRST_VALUE until FIRST_VALUE + OldFormula.MOST -> out.getOrNull(v - FIRST_VALUE) ?: 0.0
                        else -> OldFormula.named(v, space) ?: 0.0
                    }
                }
                out.add(OldFormula.result(OldFormula.NAMES.getOrNull(kind and 0x1FFF).orEmpty(), p(1), p(2), p(3)))
            }
            return out
        }

        /** The paths of a shape of [toW] by [toH] EMU that is none of the usual ones; empty when it has none or they are broken. */
        fun paths(toW: Float, toH: Float): List<GeomPath> {
            val points = points(VERTICES)?.takeIf { it.size >= 2 } ?: return emptyList()
            val left = property(0x0140) ?: 0
            val top = property(0x0141) ?: 0
            val w = (property(0x0142) ?: 21600) - left
            val h = (property(0x0143) ?: 21600) - top
            if (w <= 0 || h <= 0) return emptyList()
            val limo = property(LIMO)?.takeIf { it != Int.MIN_VALUE }?.let { x -> property(LIMO + 1)?.takeIf { it != Int.MIN_VALUE }?.let { x.toDouble() to it.toDouble() } }
            val space = OldSpace(left.toDouble(), top.toDouble(), w.toDouble(), h.toDouble(), toW.toDouble(), toH.toDouble(), limo)
            val values = values(space)
            // Points may come from formulas.
            fun value(v: Int) = if (v ushr 16 == 0x8000) values.getOrNull(v and 0xFFFF) ?: 0.0 else v.toDouble()
            val all = points.map { (x, y) -> value(x) to value(y) }
            val path = OldPath(space)
            val segments = longValue(SEGMENTS)?.takeIf { it.size >= ARRAY_HEADER }
            if (segments == null) {
                path.move(all[0].first, all[0].second)
                for (i in 1 until all.size) path.line(all[i].first, all[i].second)
                if ((property(0x0144) ?: 1) and 1 != 0) path.close()
                return path.paths()
            }
            return try {
                segments(segments, all.iterator(), path)
                path.paths()
            } catch (_: NoSuchElementException) {
                // Points that are not there.
                emptyList()
            } catch (_: IllegalArgumentException) {
                emptyList()
            }
        }

        /** Adds what [segments] do with [points] to [path]. */
        private fun segments(segments: ByteArray, points: Iterator<Pair<Double, Double>>, path: OldPath) {
            for (i in 0 until minOf(LE.u16(segments, 0), (segments.size - ARRAY_HEADER) / 2)) {
                val s = LE.u16(segments, ARRAY_HEADER + i * 2)
                val count = s and 0x1FFF
                when (s ushr 13) {
                    0 -> repeat(count.coerceAtLeast(1)) { points.next().let { (x, y) -> path.line(x, y) } }
                    1 -> repeat(count.coerceAtLeast(1)) {
                        val (a, b, c) = List(3) { points.next() }
                        path.curve(a.first, a.second, b.first, b.second, c.first, c.second)
                    }
                    2 -> points.next().let { (x, y) -> path.move(x, y) }
                    3 -> path.close()
                    4 -> path.end()
                    5 -> escape(s ushr 8 and 0x1F, s and 0xFF, points, path)
                }
            }
        }

        /** Adds what the segment of [kind] (MSOPATHESCAPE) does with [count] of [points] to [path]. */
        private fun escape(kind: Int, count: Int, points: Iterator<Pair<Double, Double>>, path: OldPath) {
            when (kind) {
                1, 2 -> repeat(count / 3) {
                    val (middle, size, turn) = List(3) { points.next() }
                    path.angles(middle.first, middle.second, size.first, size.second, turn.first, turn.second, joined = kind == 1)
                }
                in 3..6 -> repeat(count / 4) {
                    val (a, b, from, to) = List(4) { points.next() }
                    path.arc(a.first, a.second, b.first, b.second, from.first, from.second, to.first, to.second, clockwise = kind >= 5, joined = kind == 3 || kind == 5)
                }
                7, 8 -> path.quadrants(kind == 7, List(count) { points.next() })
                9 -> path.quadratics(List(count) { points.next() })
                10 -> path.noFill()
                11 -> path.noLine()
                // Colors, which are not shown.
                0x15, 0x16 -> points.next()
            }
        }

        /** The value of property [wanted] that is too long for the table of properties. */
        private fun longValue(wanted: Int): ByteArray? {
            for (r in records(data, from, to)) {
                if (r.type !in TABLES) continue
                val count = LE.u16(data, r.start) ushr 4
                val end = r.end
                // Values too long for the table follow it, in its order.
                var at = r.from + count * 6
                for (i in 0 until count) {
                    val entry = r.from + i * 6
                    if (entry + 6 > end) break
                    val id = LE.u16(data, entry)
                    if (id and 0x8000 == 0) continue
                    val size = LE.i32(data, entry + 2)
                    if (size < 0 || size > end - at) break
                    if (id and 0x3FFF == wanted) return data.copyOfRange(at, at + size)
                    at += size
                }
            }
            return null
        }

        private fun record(type: Int, size: Int) = records(data, from, to).firstOrNull { it.type == type && it.end - it.from >= size }

        private fun rectangle(type: Int) = record(type, 16)?.let { r -> IntArray(4) { LE.i32(data, r.from + it * 4) } }

        /** The value of property [id]; null when the shape leaves it as usual. */
        fun property(id: Int): Int? {
            for (r in records(data, from, to)) {
                if (r.type !in TABLES) continue
                for (i in 0 until minOf(LE.u16(data, r.start) ushr 4, (r.end - r.from) / 6)) {
                    val entry = r.from + i * 6
                    if (LE.u16(data, entry) and 0x3FFF == id) return LE.i32(data, entry + 2)
                }
            }
            return null
        }
    }

    fun isLine(preset: String) = preset == "line" || preset == "straightConnector1" || preset.startsWith("bentConnector") || preset.startsWith("curvedConnector")

    /** Color [v] of a shape, by its number in [scheme] when it is one of those; null when it is made from another. */
    private fun color(v: Int?, scheme: IntArray): Int? {
        if (v == null) return null
        val f = v ushr 24
        val r = v and 0xFF
        return when {
            f and 0x08 != 0 -> scheme.getOrNull(r)
            f and 0x10 != 0 -> null
            else -> Colors.rgb(r, (v ushr 8) and 0xFF, (v ushr 16) and 0xFF)
        }
    }

    /**
     * What a shape is filled with that says [own] and, with what is usual in its file, [all]. [usual] is whether shapes are
     * filled there, [defaultOn] whether they are when nothing says so. [picture] finds a picture by its number.
     */
    @Suppress("LongParameterList")
    fun fill(own: Map<Int, Int>, all: Map<Int, Int>, usual: Int?, scheme: IntArray, defaultOn: Boolean, picture: (Int) -> ImageData?): Fill? {
        val bools = own[0x01BF] ?: usual
        val on = if (bools != null && bools and 0x100000 != 0) bools and 0x10 != 0 else defaultOn
        if (!on) return null
        val c0 = color(all[0x0181], scheme) ?: scheme[4]
        val opacity = all[0x0182]?.let { it / 65536f } ?: 1f
        val c = if (opacity < 1f) Colors.withAlpha(c0, opacity) else c0
        return when (all[0x0180] ?: 0) {
            2, 3 -> all[0x0186]?.let { picture(it) }?.let { Fill.Picture(it) } ?: Fill.Solid(c)
            4, 5, 6, 7, 8 -> {
                val back = color(all[0x0183], scheme) ?: Colors.WHITE
                val angle = (all[0x018B] ?: 0) / 65536f
                Fill.Gradient(stops(all[0x018C] ?: 0, c, back), 90f - angle, radial = (all[0x0180] ?: 0) in 5..6)
            }
            9 -> Fill.Solid(scheme[0])
            else -> Fill.Solid(c)
        }
    }

    /** The stops of a gradient from [c] to [back] with its [focus], in percent. */
    fun stops(focus: Int, c: Int, back: Int): List<Pair<Float, Int>> = when (focus) {
        50, -50 -> listOf(0f to back, 0.5f to c, 1f to back)
        100, -100 -> listOf(0f to back, 1f to c)
        else -> listOf(0f to c, 1f to back)
    }

    /** The line around a shape; see [fill]. */
    fun line(own: Map<Int, Int>, all: Map<Int, Int>, usual: Int?, scheme: IntArray, defaultOn: Boolean): LineStyle? {
        val bools = own[0x01FF] ?: usual
        val on = if (bools != null && bools and 0x80000 != 0) bools and 0x8 != 0 else defaultOn
        if (!on) return null
        return LineStyle(
            widthEmu = (all[0x01CB] ?: 9525).toFloat(),
            color = color(all[0x01C0], scheme) ?: scheme[1],
            dashed = (all[0x01CE] ?: 0) != 0,
            headArrow = (all[0x01D0] ?: 0) != 0,
            tailArrow = (all[0x01D1] ?: 0) != 0,
        )
    }

    /** Where a shape at [at] is before it is turned: when it is more or less on its side, that is not what its file says. */
    fun upright(at: Transform): Transform {
        val turn = (at.rotation % 360 + 360) % 360
        if (!PictureLook.isOnItsSide(turn)) return at.copy(rotation = turn)
        return Transform(at.x + (at.w - at.h) / 2, at.y + (at.h - at.w) / 2, at.h, at.w, turn, at.flipH, at.flipV)
    }

    /** How the picture of [shape], of [widthPt] by [heightPt] before it is turned, is shown. */
    fun look(shape: Shape, widthPt: Float, heightPt: Float): PictureLook {
        val (left, top, right, bottom) = shape.crops
        return PictureLook(left, top, right, bottom, shape.rotation, shape.flips.first, shape.flips.second).withRoom(widthPt, heightPt)
    }

    /** The last shape in [d], which may be cut short after it: the containers around it go on in later records. */
    fun lastShape(d: ByteArray): Shape? {
        var p = 0
        var found: Shape? = null
        while (p + 8 <= d.size) {
            val length = LE.i32(d, p + 4)
            if (length < 0) break
            if (LE.u16(d, p + 2) == SHAPE) found = Shape(d, p + 8, if (length > d.size - p - 8) d.size else p + 8 + length)
            // What is in a container follows its header.
            p += 8 + if (LE.u8(d, p) and 0x0F == 0x0F) 0 else minOf(length, d.size)
        }
        return found
    }

    /** Where picture [number] of the drawing group [d] is in it. */
    fun pictureAt(d: ByteArray, number: Int): Int? {
        var p = 0
        var count = 0
        while (p + 8 <= d.size) {
            val length = LE.i32(d, p + 4)
            if (length < 0) break
            when (LE.u16(d, p + 2)) {
                0xF000, 0xF001 -> p += 8
                0xF007 -> {
                    if (++count == number) return (p + 8 + 36 + LE.u8(d, p + 8 + 33)).takeIf { it + 8 <= d.size && length > 36 }
                    p += 8 + minOf(length, d.size)
                }
                else -> p += 8 + minOf(length, d.size)
            }
        }
        return null
    }
}
