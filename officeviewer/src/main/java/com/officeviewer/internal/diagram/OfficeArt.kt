package com.officeviewer.internal.diagram

import com.officeviewer.internal.ole.LE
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
    private const val PACKAGE = 0x03A9
    private const val OUTLINE = 0x0383

    /** An array starts with how many there are, for how many there is room, and the size of one. */
    private const val ARRAY_HEADER = 6

    /** Said for the size of points of two bytes a number instead of four. */
    private const val SHORT_POINTS = 0xFFF0

    /** A record of [type] in [data], what it holds starting at [from] and ending before [end]. */
    class Record(private val data: ByteArray, val type: Int, val from: Int, val end: Int) {
        val start: Int get() = from - 8

        fun children(): List<Record> = records(data, from, end)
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

        /** For a shape in a group: its left, top, right and bottom there. */
        val groupAnchor: IntArray? get() = rectangle(GROUP_ANCHOR)

        val hidden: Boolean get() = property(HIDDEN)?.let { it and 0x20000 != 0 && it and 0x2 != 0 } == true

        /** Where it is on a sheet; null for a shape in a group. */
        val anchor: ByteArray? get() = record(CLIENT_ANCHOR, 18)?.let { data.copyOfRange(it.from, it.from + 18) }

        /** The Office package kept with the shape by programs that know more than the file format can say. */
        val savedPackage: ByteArray? get() = longValue(PACKAGE)

        /** The outline text goes around; null for the frame of the shape. */
        val wrapOutline: List<WrapPoint>? get() {
            val points = longValue(OUTLINE)?.takeIf { it.size >= ARRAY_HEADER } ?: return null
            val short = LE.u16(points, 4) == SHORT_POINTS
            val size = if (short) 4 else 8
            val count = LE.u16(points, 0)
            if (count * size > points.size - ARRAY_HEADER) return null
            return WrapPoint.outline(count) { i ->
                val at = ARRAY_HEADER + i * size
                if (short) LE.u16(points, at).toShort().toInt() to LE.u16(points, at + 2).toShort().toInt()
                else LE.i32(points, at) to LE.i32(points, at + 4)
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

    /** Whether shapes of type [spt] are letters bent along lines, which are not drawn. */
    fun isWordArt(spt: Int) = spt in 24..31 || spt in 136..175

    /** The name DrawingML has for a shape of type [spt]; "rect" for those that are not told apart. */
    fun preset(spt: Int): String = when (spt) {
        2 -> "roundRect"
        3 -> "ellipse"
        4 -> "diamond"
        5 -> "triangle"
        6 -> "rtTriangle"
        7 -> "parallelogram"
        8 -> "trapezoid"
        9 -> "hexagon"
        10 -> "octagon"
        11 -> "plus"
        12 -> "star5"
        13 -> "rightArrow"
        15 -> "homePlate"
        16 -> "cube"
        20, 32 -> "line"
        21 -> "plaque"
        22 -> "can"
        23 -> "donut"
        33 -> "bentConnector2"
        34 -> "bentConnector3"
        37, 38 -> "curvedConnector3"
        55 -> "chevron"
        56 -> "pentagon"
        66 -> "leftArrow"
        67 -> "downArrow"
        68 -> "upArrow"
        69 -> "leftRightArrow"
        70 -> "upDownArrow"
        else -> "rect"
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
