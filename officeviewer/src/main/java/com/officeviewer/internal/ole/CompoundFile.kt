package com.officeviewer.internal.ole

import com.officeviewer.OfficeReadException

/** Little-endian reads with bounds checks. */
internal object LE {
    fun u8(b: ByteArray, o: Int): Int = if (o in b.indices) b[o].toInt() and 0xFF else 0
    fun u16(b: ByteArray, o: Int): Int = u8(b, o) or (u8(b, o + 1) shl 8)
    fun i16(b: ByteArray, o: Int): Int = u16(b, o).toShort().toInt()
    fun i32(b: ByteArray, o: Int): Int = u16(b, o) or (u16(b, o + 2) shl 16)
    fun u32(b: ByteArray, o: Int): Long = i32(b, o).toLong() and 0xFFFFFFFFL
    fun f64(b: ByteArray, o: Int): Double {
        var bits = 0L
        for (i in 7 downTo 0) bits = (bits shl 8) or u8(b, o + i).toLong()
        return Double.fromBits(bits)
    }

    fun utf16(b: ByteArray, o: Int, chars: Int): String {
        val sb = StringBuilder(chars.coerceAtLeast(0))
        for (i in 0 until chars) {
            if (o + 2 * i + 1 >= b.size) break
            sb.append(u16(b, o + 2 * i).toChar())
        }
        return sb.toString()
    }

    /** Zero-terminated UTF-16 string. */
    fun utf16z(b: ByteArray, o: Int, maxChars: Int): String {
        val sb = StringBuilder()
        var i = 0
        while (i < maxChars && o + 2 * i + 1 < b.size) {
            val c = u16(b, o + 2 * i)
            if (c == 0) break
            sb.append(c.toChar())
            i++
        }
        return sb.toString()
    }
}

/** Reader for OLE2 Compound File Binary containers (DOC, XLS, PPT). */
internal class CompoundFile(private val data: ByteArray) {
    private val sectorSize: Int
    private val miniSectorSize: Int
    private val miniCutoff: Int
    private val fat: IntArray
    private val miniFat: IntArray
    private val entries = ArrayList<Entry>()
    private val miniStream: ByteArray

    class Entry(
        val name: String,
        val type: Int,
        val start: Int,
        val size: Long,
        /** Entries before and after this one in its storage, and one of those inside it; negative for none. */
        val left: Int,
        val right: Int,
        val child: Int,
        /** What kind of object a storage holds; all zero for none. */
        val classId: ByteArray,
    )

    init {
        if (data.size < 512) throw OfficeReadException("File is too small")
        sectorSize = 1 shl LE.u16(data, 0x1E).coerceIn(7, 16)
        miniSectorSize = 1 shl LE.u16(data, 0x20).coerceIn(2, 12)
        miniCutoff = LE.i32(data, 0x38).takeIf { it > 0 } ?: 4096

        // DIFAT: 109 entries in the header, then a chain of DIFAT sectors.
        val fatSectors = ArrayList<Int>()
        for (i in 0 until 109) {
            val s = LE.i32(data, 0x4C + i * 4)
            if (s >= 0) fatSectors.add(s)
        }
        var difat = LE.i32(data, 0x44)
        var guard = 0
        val perSector = sectorSize / 4 - 1
        while (difat >= 0 && guard++ < 10000) {
            val off = offset(difat)
            if (off + sectorSize > data.size) break
            for (i in 0 until perSector) {
                val s = LE.i32(data, off + i * 4)
                if (s >= 0) fatSectors.add(s)
            }
            difat = LE.i32(data, off + perSector * 4)
        }
        val fatList = IntArray(fatSectors.size * (sectorSize / 4))
        var k = 0
        for (s in fatSectors) {
            val off = offset(s)
            for (i in 0 until sectorSize / 4) fatList[k++] = LE.i32(data, off + i * 4)
        }
        fat = fatList

        val dir = readChain(LE.i32(data, 0x30), Long.MAX_VALUE)
        var o = 0
        while (o + 128 <= dir.size) {
            val nameLen = LE.u16(dir, o + 0x40)
            val name = LE.utf16(dir, o, ((nameLen / 2) - 1).coerceIn(0, 31))
            entries.add(Entry(name, LE.u8(dir, o + 0x42), LE.i32(dir, o + 0x74), LE.u32(dir, o + 0x78), LE.i32(dir, o + 0x44), LE.i32(dir, o + 0x48), LE.i32(dir, o + 0x4C), dir.copyOfRange(o + 0x50, o + 0x60)))
            o += 128
        }
        val root = entries.firstOrNull { it.type == 5 }
        miniStream = if (root != null) readChain(root.start, root.size) else ByteArray(0)
        val mf = readChain(LE.i32(data, 0x3C), Long.MAX_VALUE)
        miniFat = IntArray(mf.size / 4) { LE.i32(mf, it * 4) }
    }

    private fun offset(sector: Int): Int = (sector + 1) * sectorSize

    private fun readChain(start: Int, size: Long): ByteArray {
        if (start < 0) return ByteArray(0)
        val out = java.io.ByteArrayOutputStream()
        var s = start
        var guard = 0
        val max = (data.size / sectorSize) + 1
        while (s >= 0 && guard++ <= max && out.size() < size) {
            val off = offset(s)
            if (off >= data.size) break
            out.write(data, off, minOf(sectorSize, data.size - off))
            s = if (s < fat.size) fat[s] else -2
        }
        val bytes = out.toByteArray()
        return if (size < bytes.size) bytes.copyOf(size.toInt()) else bytes
    }

    private fun readMini(start: Int, size: Long): ByteArray {
        val out = java.io.ByteArrayOutputStream()
        var s = start
        var guard = 0
        while (s >= 0 && guard++ <= miniFat.size && out.size() < size) {
            val off = s * miniSectorSize
            if (off >= miniStream.size) break
            out.write(miniStream, off, minOf(miniSectorSize, miniStream.size - off))
            s = if (s < miniFat.size) miniFat[s] else -2
        }
        val bytes = out.toByteArray()
        return if (size < bytes.size) bytes.copyOf(size.toInt()) else bytes
    }

    /** What is in [storage], in the order of the directory. */
    private fun inside(storage: Entry): List<Entry> {
        val seen = java.util.TreeSet<Int>()
        val waiting = arrayListOf(storage.child)
        while (waiting.isNotEmpty()) {
            val i = waiting.removeAt(waiting.size - 1)
            val e = entries.getOrNull(i) ?: continue
            if (e.type == 0 || !seen.add(i)) continue
            waiting.add(e.left)
            waiting.add(e.right)
        }
        return seen.map { entries[it] }
    }

    /** The streams of the file itself, without those of objects embedded in it; all of them when its tree is broken. */
    private val own: List<Entry> by lazy {
        entries.firstOrNull { it.type == 5 }?.let { root -> inside(root) }?.takeIf { l -> l.any { it.type == 2 } } ?: entries
    }

    fun has(name: String) = own.any { it.type == 2 && it.name.equals(name, true) }

    /** Contents of a stream by name, or null. */
    fun stream(name: String): ByteArray? = own.firstOrNull { it.type == 2 && it.name.equals(name, true) }?.let { read(it) }

    /** The file as a storage. */
    val root: Storage? get() = entries.firstOrNull { it.type == 5 }?.let { Storage(inside(it)) }

    /** A folder of the file, such as the one of an embedded object. */
    inner class Storage internal constructor(private val content: List<Entry>) {
        fun storage(name: String): Storage? = content.firstOrNull { it.type == 1 && it.name.equals(name, true) }?.let { Storage(inside(it)) }

        fun stream(name: String): ByteArray? = content.firstOrNull { it.type == 2 && it.name.equals(name, true) }?.let { read(it) }

        /** All that is in it, for writing it into another file. */
        fun nodes(): List<CompoundFileWriter.Node> = nodes(content, HashSet())
    }

    private fun nodes(content: List<Entry>, seen: HashSet<Entry>): List<CompoundFileWriter.Node> = content.filter { it.type == 1 || it.type == 2 }.map { e ->
        if (!seen.add(e)) throw OfficeReadException("Storage ${e.name} is in itself", reason = OfficeReadException.Reason.DAMAGED)
        if (e.type == 2) CompoundFileWriter.Stream(e.name, read(e)) else CompoundFileWriter.Storage(e.name, nodes(inside(e), seen), e.classId)
    }

    private fun read(e: Entry): ByteArray {
        if (e.size > Int.MAX_VALUE) throw OfficeReadException("Stream ${e.name} is too large", reason = OfficeReadException.Reason.TOO_LARGE)
        return if (e.size < miniCutoff) readMini(e.start, e.size) else readChain(e.start, e.size)
    }
}
