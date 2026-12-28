package com.officeviewer

import com.officeviewer.internal.ole.CompoundFile
import com.officeviewer.internal.ole.CompoundFileWriter
import com.officeviewer.internal.ole.CompoundFileWriter.Storage
import com.officeviewer.internal.ole.CompoundFileWriter.Stream
import com.officeviewer.internal.ole.LE
import java.io.ByteArrayOutputStream
import java.io.File
import java.nio.ByteBuffer
import java.nio.ByteOrder

/**
 * Puts floating shapes into a DOC file, the way [MS-DOC] and [MS-ODRAW] describe: a character 0x08 where each is
 * anchored, its place in a table of anchors, and the shape itself among the drawings. Not made by Office.
 */
internal class DocDrawing(private val base: File) {
    /** Where a shape is, in twips. [flags] are those of the anchor: what it is relative to, how text wraps, whether it is behind. */
    class Anchor(val cp: Int, val id: Int, val left: Int, val top: Int, val right: Int, val bottom: Int, val flags: Int, val header: Boolean = false)

    private val anchors = ArrayList<Anchor>()
    private val bodyShapes = ArrayList<ByteArray>()
    private val headerShapes = ArrayList<ByteArray>()
    private val pictures = ArrayList<ByteArray>()

    /** The text of [base], which is in one piece. */
    val text: String by lazy {
        val cf = CompoundFile(base.readBytes())
        val wd = cf.stream("WordDocument")!!
        val table = cf.stream(if (LE.u16(wd, 0x0A) and 0x0200 != 0) "1Table" else "0Table")!!
        LE.utf16(wd, LE.i32(table, LE.i32(wd, 154 + 33 * 8) + 5 + 8 + 2), LE.i32(wd, 76))
    }

    /** Adds a PNG; returns its number. */
    fun picture(png: ByteArray): Int {
        pictures.add(record(0x6E0, 0xF01E, ByteArray(17) + png))
        return pictures.size
    }

    fun place(anchor: Anchor, shape: ByteArray) = apply {
        anchors.add(anchor)
        (if (anchor.header) headerShapes else bodyShapes).add(shape)
    }

    /** The text of a text box, a paragraph of new text or characters [same] of the main text, and where in it further boxes start. */
    private class BoxText(val new: String, val same: IntRange?, val breaks: List<Int>, val header: Boolean) {
        val length get() = new.length + (same?.count() ?: 0)
    }

    private val texts = ArrayList<BoxText>()

    /** Adds the text of a text box, or of several that [breaks] says the starts of; returns what the first of them has to say it has. */
    fun text(new: String, header: Boolean = false, breaks: List<Int> = emptyList(), same: IntRange? = null): Int {
        texts.add(BoxText(new, same, breaks, header))
        return texts.count { it.header == header } shl 16
    }

    /** What is added to [wd] and [table] for the texts of text boxes, which are after all other text. */
    private fun writeTexts(wd: ByteArray, table: ByteArray): Pair<ByteArray, ByteArray> {
        if (texts.isEmpty()) return wd to table
        val clx = LE.i32(wd, 154 + 33 * 8)
        val textAt = LE.i32(table, clx + 5 + 8 + 2)
        val before = (0 until 8).sumOf { LE.i32(wd, 76 + it * 4) }
        val cps = arrayListOf(0, before)
        val fcs = arrayListOf(textAt)
        var newWd = wd
        var newTable = table
        val fib = ArrayList<Pair<Int, Int>>()
        fun piece(length: Int, at: Int) {
            cps.add(cps.last() + length)
            fcs.add(at)
        }
        for (header in listOf(false, true)) {
            val own = texts.filter { it.header == header }
            if (own.isEmpty()) continue
            val starts = arrayListOf(0)
            for (t in own) {
                if (t.same != null) piece(t.same.count(), textAt + 2 * t.same.first)
                val s = t.new + "\r"
                piece(s.length, newWd.size)
                newWd += s.toByteArray(Charsets.UTF_16LE)
                starts.add(starts.last() + t.length + 1)
            }
            // One that is free to be used, with a paragraph of its own.
            piece(1, newWd.size)
            newWd += "\r".toByteArray(Charsets.UTF_16LE)
            val end = starts.last() + 1
            fun add(index: Int, bytes: ByteArray) {
                fib.add(154 + index * 8 to newTable.size)
                fib.add(158 + index * 8 to bytes.size)
                newTable += bytes
            }
            add(if (header) 58 else 56, ints(*starts.toIntArray(), end) + own.map { ints(1, 0) + shorts(0) + ByteArray(12) }.join() + ByteArray(22))
            val parts = own.flatMapIndexed { i, t -> (listOf(0) + t.breaks).map { starts[i] + it to i } }
            add(if (header) 76 else 75, ints(*parts.map { it.first }.toIntArray(), starts.last(), end) + parts.map { (_, i) -> shorts(i, 0, 0) }.join() + ByteArray(6))
            fib.add(76 + 4 * (if (header) 7 else 6) to end)
        }
        val n = fcs.size
        val plc = ints(*cps.toIntArray()) + fcs.map { shorts(0) + ints(it) + shorts(0) }.join()
        fib.add(154 + 33 * 8 to newTable.size)
        fib.add(158 + 33 * 8 to plc.size + 5)
        check(plc.size == 4 + 12 * n)
        newTable += byteArrayOf(2) + ints(plc.size) + plc
        val out = newWd.copyOf()
        ByteBuffer.wrap(out).order(ByteOrder.LITTLE_ENDIAN).let { b -> for ((at, v) in fib) b.putInt(at, v) }
        return out to newTable
    }

    fun write(target: File, extra: List<CompoundFileWriter.Node> = emptyList()): File {
        val cf = CompoundFile(base.readBytes())
        var wd = cf.stream("WordDocument")!!
        val name = if (LE.u16(wd, 0x0A) and 0x0200 != 0) "1Table" else "0Table"
        var table = cf.stream(name)!!
        val out = ByteBuffer.wrap(wd).order(ByteOrder.LITTLE_ENDIAN)
        val clx = LE.i32(wd, 154 + 33 * 8)
        val textAt = LE.i32(table, clx + 5 + 8 + 2)
        val headers = LE.i32(wd, 76) + LE.i32(wd, 80)
        for (a in anchors) out.putShort(textAt + 2 * (a.cp + if (a.header) headers else 0), 8)

        fun add(index: Int, bytes: ByteArray) {
            out.putInt(154 + index * 8, table.size).putInt(158 + index * 8, bytes.size)
            table += bytes
        }
        for ((index, header) in listOf(40 to false, 41 to true)) {
            val own = anchors.filter { it.header == header }.sortedBy { it.cp }
            if (own.isEmpty()) continue
            add(index, ints(*own.map { it.cp }.toIntArray(), LE.i32(wd, if (header) 84 else 76)) + own.map { a ->
                ints(a.id, a.left, a.top, a.right, a.bottom) + shorts(a.flags) + ints(0)
            }.join())
        }
        val store = pictures.map { p ->
            val at = wd.size
            wd += p
            record(0x62, 0xF007, byteArrayOf(6, 6) + ByteArray(18) + ints(p.size, 1, at) + ByteArray(4))
        }
        fun drawing(shapes: List<ByteArray>) = container(0xF002, container(0xF003, group(1, intArrayOf(0, 0, 0, 0), flags = 5) + shapes.join()))
        add(50, container(0xF000, container(0xF001, store.join())) + byteArrayOf(0) + drawing(bodyShapes) + byteArrayOf(1) + drawing(headerShapes))

        // The numbers of the first part of the file were written to the array it was before pictures were added.
        out.array().copyInto(wd, 0, 0, minOf(out.capacity(), wd.size))
        val same = cf.root!!.nodes().filter { n -> n.name != "WordDocument" && n.name != name && extra.none { it.name == n.name } }
        val (allWd, allTable) = writeTexts(wd, table)
        CompoundFileWriter.write(target, same + extra + Stream("WordDocument", allWd) + Stream(name, allTable))
        return target
    }

    companion object {
        const val PICTURE_FRAME = 75
        const val RECTANGLE = 1

        /** Flags of an anchor. Relative to 0 margin, 1 page, 2 column or paragraph; [wrap] 3 for none, 2 for a square. */
        fun flags(h: Int = 2, v: Int = 2, wrap: Int = 3, behind: Boolean = false) = (h shl 1) or (v shl 3) or (wrap shl 5) or (if (behind) 0x4000 else 0)

        fun shape(id: Int, type: Int, vararg properties: Pair<Int, Int>, child: IntArray? = null, complex: ByteArray = ByteArray(0), flags: Int = 0xA00): ByteArray = container(
            0xF004,
            record(type, 0xF00A, ints(id, flags), version = 2) +
                record(properties.size, 0xF00B, properties.toList().map { (p, v) -> shorts(p) + ints(v) }.join() + complex, version = 3) +
                (child?.let { record(0, 0xF00F, ints(*it)) } ?: ByteArray(0)),
        )

        /** The first shape of a group, which says what its children measure in. */
        fun group(id: Int, area: IntArray, child: IntArray? = null, flags: Int = 0x201, vararg properties: Pair<Int, Int>): ByteArray = container(
            0xF004,
            record(0, 0xF009, ints(*area), version = 1) + record(0, 0xF00A, ints(id, flags), version = 2) +
                record(properties.size, 0xF122, properties.toList().map { (p, v) -> shorts(p) + ints(v) }.join(), version = 3) +
                (child?.let { record(0, 0xF00F, ints(*it)) } ?: ByteArray(0)),
        )

        fun container(type: Int, content: ByteArray) = record(0, type, content, version = 15)

        fun record(instance: Int, type: Int, content: ByteArray, version: Int = 0) = shorts((instance shl 4) or version, type) + ints(content.size) + content

        fun ints(vararg v: Int): ByteArray = ByteBuffer.allocate(v.size * 4).order(ByteOrder.LITTLE_ENDIAN).also { b -> v.forEach { b.putInt(it) } }.array()

        fun shorts(vararg v: Int): ByteArray = ByteBuffer.allocate(v.size * 2).order(ByteOrder.LITTLE_ENDIAN).also { b -> v.forEach { b.putShort(it.toShort()) } }.array()

        fun List<ByteArray>.join(): ByteArray = ByteArrayOutputStream().also { o -> forEach { o.write(it) } }.toByteArray()
    }
}
