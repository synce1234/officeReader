package com.officeviewer.internal

import com.officeviewer.OfficeReadException
import com.officeviewer.internal.xml.XElement
import com.officeviewer.internal.xml.Xml
import com.officeviewer.model.ImageData
import java.io.Closeable
import java.io.File
import java.io.InputStream
import java.util.zip.ZipEntry
import java.util.zip.ZipFile

/** An Open Packaging Conventions (ZIP) package: DOCX, XLSX or PPTX. */
internal class OpcPackage(file: File) : Closeable {
    private val zip = try {
        ZipFile(file)
    } catch (e: Exception) {
        throw OfficeReadException("The file is not a valid Office package", e)
    }
    private val entries: Map<String, ZipEntry> =
        zip.entries().asSequence().filter { !it.isDirectory }.associateBy { it.name.trimStart('/').lowercase() }
    private val relsCache = HashMap<String, Map<String, Relationship>>()
    private val xmlCache = HashMap<String, XElement?>()

    data class Relationship(val id: String, val type: String, val target: String, val external: Boolean)

    fun has(part: String) = entries.containsKey(part.trimStart('/').lowercase())

    /** Names of all file parts in the package, as stored in the ZIP. */
    fun partNames(): List<String> = entries.values.map { it.name.trimStart('/') }

    fun open(part: String): InputStream? {
        val e = entries[part.trimStart('/').lowercase()] ?: return null
        if (e.size > MAX_PART_BYTES) throw OfficeReadException("Part $part is too large", reason = OfficeReadException.Reason.TOO_LARGE)
        return LimitedInputStream(zip.getInputStream(e), MAX_PART_BYTES)
    }

    /** Uncompressed size of a part in bytes, 0 when missing or unknown. */
    fun size(part: String): Long = entries[part.trimStart('/').lowercase()]?.size?.coerceAtLeast(0) ?: 0

    fun bytes(part: String): ByteArray? = open(part)?.use { it.readBytes() }

    /** Parsed XML of a part, cached. */
    fun xml(part: String?): XElement? {
        if (part == null) return null
        val key = part.trimStart('/').lowercase()
        return xmlCache.getOrPut(key) { open(part)?.use { Xml.parse(it) } }
    }

    /** Relationships of a part, keyed by id. Targets are resolved to package paths. */
    fun rels(part: String): Map<String, Relationship> = relsCache.getOrPut(part.lowercase()) {
        val dir = part.substringBeforeLast('/', "")
        val name = part.substringAfterLast('/')
        val relsPath = if (dir.isEmpty()) "_rels/$name.rels" else "$dir/_rels/$name.rels"
        val root = open(relsPath)?.use { Xml.parse(it) } ?: return@getOrPut emptyMap()
        root.children("Relationship").mapNotNull { r ->
            val id = r.attr("Id") ?: return@mapNotNull null
            val external = r.attr("TargetMode").equals("External", true)
            val rawTarget = r.attr("Target") ?: return@mapNotNull null
            val target = if (external) rawTarget else resolve(dir, rawTarget)
            Relationship(id, r.attr("Type") ?: "", target, external)
        }.associateBy { it.id }
    }

    fun relTarget(part: String, id: String?): String? {
        val r = rels(part)[id ?: return null] ?: return null
        return if (r.external) null else r.target
    }

    /** First relationship target of the given type suffix, e.g. "/styles". */
    fun relByType(part: String, typeSuffix: String): String? =
        rels(part).values.firstOrNull { !it.external && it.type.endsWith(typeSuffix) }?.target

    fun image(part: String, id: String?): ImageData? {
        val target = relTarget(part, id) ?: return null
        val data = bytes(target) ?: return null
        return ImageData(data, target.substringAfterLast('.', "").lowercase())
    }

    /** The main document part named by the root relationships. */
    fun mainPart(): String? = relByType("", "/officeDocument")

    override fun close() = zip.close()

    companion object {
        const val MAX_PART_BYTES = 256L * 1024 * 1024

        fun resolve(baseDir: String, target: String): String {
            val raw = if (target.startsWith("/")) target.substring(1) else if (baseDir.isEmpty()) target else "$baseDir/$target"
            val out = ArrayList<String>()
            for (seg in raw.split('/')) {
                when (seg) {
                    "", "." -> {}
                    ".." -> if (out.isNotEmpty()) out.removeAt(out.size - 1)
                    else -> out.add(seg)
                }
            }
            return out.joinToString("/")
        }
    }
}

/** Stops a single ZIP entry from inflating past a size limit (zip bombs). */
internal class LimitedInputStream(private val inner: InputStream, private val limit: Long) : InputStream() {
    private var count = 0L
    private fun check(n: Long) {
        count += n
        if (count > limit) throw OfficeReadException("Part is larger than allowed", reason = OfficeReadException.Reason.TOO_LARGE)
    }

    override fun read(): Int = inner.read().also { if (it >= 0) check(1) }
    override fun read(b: ByteArray, off: Int, len: Int): Int = inner.read(b, off, len).also { if (it > 0) check(it.toLong()) }
    override fun close() = inner.close()
}
