package com.officeviewer.internal.ole

import java.io.File
import java.io.IOException
import java.io.InputStream
import java.io.OutputStream
import java.nio.ByteBuffer
import java.nio.ByteOrder

/**
 * Writes OLE2 Compound File Binary containers (MS-CFB, version 3 with 512-byte sectors). Streams
 * under 4096 bytes share the mini stream, as the format demands. In the file: header, FAT, DIFAT,
 * directory, mini FAT, mini stream, then the large streams.
 */
internal object CompoundFileWriter {
    sealed interface Node {
        val name: String
    }

    class Storage(override val name: String, val children: List<Node>, val classId: ByteArray? = null) : Node

    class Stream(override val name: String, val size: Long, val open: () -> InputStream) : Node {
        constructor(name: String, bytes: ByteArray) : this(name, bytes.size.toLong(), { bytes.inputStream() })
    }

    private const val SECTOR = 512
    private const val MINI = 64
    private const val CUTOFF = 4096
    private const val PER_FAT = SECTOR / 4
    private const val HEADER_DIFAT = 109

    private const val FREE = -1
    private const val END = -2
    private const val FAT_SECTOR = -3
    private const val DIFAT_SECTOR = -4

    private class Entry(val node: Node?) {
        var left = FREE
        var right = FREE
        var child = FREE
        var black = true
        var start = END
        var size = 0L
    }

    fun write(target: File, nodes: List<Node>) = target.outputStream().buffered(1 shl 16).use { write(it, nodes) }

    fun write(out: OutputStream, nodes: List<Node>) {
        val entries = arrayListOf(Entry(null))
        entries[0].child = addSiblings(nodes, entries)

        val streams = entries.filter { it.node is Stream && it.node.size > 0 }
        val (small, large) = streams.partition { (it.node as Stream).size < CUTOFF }
        var minis = 0
        for (e in small) {
            e.start = minis
            e.size = (e.node as Stream).size
            minis += units(e.size, MINI)
        }
        val miniFat = IntArray(units(minis * 4L, SECTOR) * PER_FAT) { FREE }
        for (e in small) chain(miniFat, e.start, units(e.size, MINI))

        val dirSectors = units(entries.size * 128L, SECTOR)
        val miniFatSectors = miniFat.size / PER_FAT
        val miniSectors = units(minis * MINI.toLong(), SECTOR)
        val content = dirSectors.toLong() + miniFatSectors + miniSectors + large.sumOf { units((it.node as Stream).size, SECTOR).toLong() }
        // The FAT lists its own sectors and the DIFAT's too, so it may take a few rounds to fit.
        var fatSectors = 0
        var difatSectors = 0
        while (true) {
            val total = content + fatSectors + difatSectors
            if (total * SECTOR > Int.MAX_VALUE) throw IOException("Too large for a compound file")
            val f = units(total * 4, SECTOR)
            val d = units((f - HEADER_DIFAT).coerceAtLeast(0) * 4L, SECTOR - 4)
            if (f == fatSectors && d == difatSectors) break
            fatSectors = maxOf(f, fatSectors)
            difatSectors = maxOf(d, difatSectors)
            if (f < fatSectors || d < difatSectors) break
        }

        val fat = IntArray(fatSectors * PER_FAT) { FREE }
        fat.fill(FAT_SECTOR, 0, fatSectors)
        fat.fill(DIFAT_SECTOR, fatSectors, fatSectors + difatSectors)
        var next = fatSectors + difatSectors
        fun place(count: Int): Int {
            if (count == 0) return END
            chain(fat, next, count)
            return next.also { next += count }
        }
        val dirStart = place(dirSectors)
        val miniFatStart = place(miniFatSectors)
        entries[0].start = place(miniSectors)
        entries[0].size = minis * MINI.toLong()
        for (e in large) {
            e.size = (e.node as Stream).size
            e.start = place(units(e.size, SECTOR))
        }

        out.write(header(fatSectors, difatSectors, dirStart, miniFatStart, miniFatSectors))
        out.write(ints(fat))
        for (d in 0 until difatSectors) {
            val sector = IntArray(PER_FAT) { FREE }
            for (i in 0 until PER_FAT - 1) {
                val f = HEADER_DIFAT + d * (PER_FAT - 1) + i
                if (f < fatSectors) sector[i] = f
            }
            sector[PER_FAT - 1] = if (d + 1 < difatSectors) fatSectors + d + 1 else END
            out.write(ints(sector))
        }
        for (e in entries) out.write(directoryEntry(e))
        repeat(dirSectors * SECTOR / 128 - entries.size) { out.write(directoryEntry(null)) }
        out.write(ints(miniFat))
        for (e in small) copy(e.node as Stream, out, MINI)
        pad(out, minis * MINI.toLong(), SECTOR)
        for (e in large) copy(e.node as Stream, out, SECTOR)
    }

    /** Adds [nodes] and all under them as the search tree the format keeps siblings in; returns its root. */
    private fun addSiblings(nodes: List<Node>, entries: MutableList<Entry>): Int {
        if (nodes.isEmpty()) return FREE
        val sorted = nodes.sortedWith(compareBy<Node> { it.name.length }.thenBy { it.name.uppercase() })
        require(sorted.zipWithNext().none { (a, b) -> a.name.equals(b.name, true) }) { "Two entries have the same name" }
        require(sorted.all { it.name.length in 1..31 }) { "Entry names have 1 to 31 characters" }
        // Halving fills every level but the last; with that one red it is a red-black tree.
        val last = 31 - Integer.numberOfLeadingZeros(sorted.size)
        fun add(from: Int, to: Int, level: Int): Int {
            if (from >= to) return FREE
            val mid = (from + to) / 2
            val id = entries.size
            val e = Entry(sorted[mid]).also { entries.add(it) }
            e.black = level < last || level == 0
            e.left = add(from, mid, level + 1)
            e.right = add(mid + 1, to, level + 1)
            (sorted[mid] as? Storage)?.let { e.child = addSiblings(it.children, entries) }
            return id
        }
        return add(0, sorted.size, 0)
    }

    private fun header(fatSectors: Int, difatSectors: Int, dirStart: Int, miniFatStart: Int, miniFatSectors: Int): ByteArray {
        val b = buffer(SECTOR)
        b.putLong(0, -0x1EE54E5E1FEE3030L) // D0 CF 11 E0 A1 B1 1A E1
        b.putShort(0x18, 0x3E).putShort(0x1A, 3).putShort(0x1C, 0xFFFE.toShort())
        b.putShort(0x1E, 9).putShort(0x20, 6)
        b.putInt(0x2C, fatSectors).putInt(0x30, dirStart).putInt(0x38, CUTOFF)
        b.putInt(0x3C, miniFatStart).putInt(0x40, miniFatSectors)
        b.putInt(0x44, if (difatSectors > 0) fatSectors else END).putInt(0x48, difatSectors)
        for (i in 0 until HEADER_DIFAT) b.putInt(0x4C + i * 4, if (i < fatSectors) i else FREE)
        return b.array()
    }

    private fun directoryEntry(e: Entry?): ByteArray {
        val b = buffer(128)
        if (e == null) {
            b.putInt(0x44, FREE).putInt(0x48, FREE).putInt(0x4C, FREE)
            return b.array()
        }
        val name = e.node?.name ?: "Root Entry"
        name.forEachIndexed { i, c -> b.putChar(i * 2, c) }
        b.putShort(0x40, ((name.length + 1) * 2).toShort())
        b.put(0x42, if (e.node == null) 5 else if (e.node is Storage) 1 else 2)
        b.put(0x43, if (e.black) 1 else 0)
        b.putInt(0x44, e.left).putInt(0x48, e.right).putInt(0x4C, e.child)
        (e.node as? Storage)?.classId?.forEachIndexed { i, v -> b.put(0x50 + i, v) }
        b.putInt(0x74, if (e.node is Storage) 0 else e.start)
        b.putLong(0x78, e.size)
        return b.array()
    }

    private fun chain(table: IntArray, start: Int, count: Int) {
        for (i in 0 until count) table[start + i] = if (i == count - 1) END else start + i + 1
    }

    private fun copy(s: Stream, out: OutputStream, unit: Int) {
        val n = s.open().use { it.copyTo(out) }
        if (n != s.size) throw IOException("Stream ${s.name} has $n bytes, not ${s.size}")
        pad(out, n, unit)
    }

    private fun pad(out: OutputStream, written: Long, unit: Int) = out.write(ByteArray(((unit - written % unit) % unit).toInt()))

    private fun units(size: Long, unit: Int): Int = ((size + unit - 1) / unit).toInt()

    private fun ints(v: IntArray): ByteArray = buffer(v.size * 4).also { b -> v.forEach { b.putInt(it) } }.array()

    private fun buffer(size: Int): ByteBuffer = ByteBuffer.allocate(size).order(ByteOrder.LITTLE_ENDIAN)
}
