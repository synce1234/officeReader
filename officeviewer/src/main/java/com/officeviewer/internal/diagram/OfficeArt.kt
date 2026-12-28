package com.officeviewer.internal.diagram

import com.officeviewer.internal.ole.LE

/** What DOC, XLS and PPT files share in how they keep a shape: a container of records, some of them tables of properties. */
internal object OfficeArt {
    private const val SHAPE = 0xF004
    private const val CLIENT_ANCHOR = 0xF010

    /** Tables of properties: the first, and those of later versions. */
    private val TABLES = setOf(0xF00B, 0xF121, 0xF122)

    private const val PICTURE = 0x0104
    private const val HIDDEN = 0x03BF
    private const val PACKAGE = 0x03A9

    /** A shape in [data], what it consists of starting at [from] and ending before [to]. */
    class Shape(val data: ByteArray, val from: Int, val to: Int) {
        /** The number of its picture among those of the file, from 1; 0 without one. */
        val picture: Int get() = property(PICTURE) ?: 0

        val hidden: Boolean get() = property(HIDDEN)?.let { it and 0x20000 != 0 && it and 0x2 != 0 } == true

        /** Where it is on a sheet; null for a shape in a group. */
        val anchor: ByteArray? get() = records().firstOrNull { (p, length) -> type(p) == CLIENT_ANCHOR && length >= 18 }
            ?.let { (p, _) -> data.copyOfRange(p + 8, p + 26) }

        /** The Office package kept with the shape by programs that know more than the file format can say. */
        val savedPackage: ByteArray? get() {
            for ((p, length) in records()) {
                if (type(p) !in TABLES) continue
                val count = LE.u16(data, p) ushr 4
                val end = p + 8 + length
                // Values too long for the table follow it, in its order.
                var at = p + 8 + count * 6
                for (i in 0 until count) {
                    val entry = p + 8 + i * 6
                    if (entry + 6 > end) break
                    val id = LE.u16(data, entry)
                    if (id and 0x8000 == 0) continue
                    val size = LE.i32(data, entry + 2)
                    if (size < 0 || size > end - at) break
                    if (id and 0x3FFF == PACKAGE) return data.copyOfRange(at, at + size)
                    at += size
                }
            }
            return null
        }

        private fun type(p: Int) = LE.u16(data, p + 2)

        private fun property(id: Int): Int? {
            for ((p, length) in records()) {
                if (type(p) !in TABLES) continue
                for (i in 0 until minOf(LE.u16(data, p) ushr 4, length / 6)) {
                    val entry = p + 8 + i * 6
                    if (LE.u16(data, entry) and 0x3FFF == id) return LE.i32(data, entry + 2)
                }
            }
            return null
        }

        /** Its records: where each starts, and the length of what it holds. */
        private fun records(): List<Pair<Int, Int>> {
            val out = ArrayList<Pair<Int, Int>>()
            var p = from
            while (p + 8 <= to) {
                val length = LE.i32(data, p + 4)
                if (length < 0 || length > to - p - 8) break
                out.add(p to length)
                p += 8 + length
            }
            return out
        }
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
