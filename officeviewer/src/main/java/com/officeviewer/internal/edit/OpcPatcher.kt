package com.officeviewer.internal.edit

import com.officeviewer.internal.OpcPackage
import org.w3c.dom.Document
import java.io.BufferedOutputStream
import java.io.File
import java.io.FileOutputStream
import java.io.InputStream
import java.io.OutputStream
import java.util.zip.CRC32
import java.util.zip.ZipEntry
import java.util.zip.ZipFile
import java.util.zip.ZipOutputStream

/**
 * Surgical OOXML/OPC ZIP repacker.
 *
 * Every ZIP entry not listed in [modifiedParts], [streamedParts], or [deletedParts] is copied
 * byte-for-byte from the source package so images, charts, SmartArt, themes, VBA macros, pivot
 * tables, and unknown extensions remain 100% intact.
 */
internal object OpcPatcher {

    fun patch(
        sourceZip: File,
        targetZip: File,
        modifiedParts: Map<String, ByteArray> = emptyMap(),
        deletedParts: Set<String> = emptySet(),
        streamedParts: Map<String, (InputStream, OutputStream) -> Unit> = emptyMap(),
    ) {
        val modByKey = HashMap<String, Pair<String, ByteArray>>(modifiedParts.size * 2)
        for ((path, bytes) in modifiedParts) {
            val clean = path.trimStart('/')
            modByKey[clean.lowercase()] = clean to bytes
        }
        val streamByKey = HashMap<String, (InputStream, OutputStream) -> Unit>(streamedParts.size * 2)
        for ((path, handler) in streamedParts) {
            streamByKey[path.trimStart('/').lowercase()] = handler
        }
        val delKeys = deletedParts.mapTo(HashSet()) { it.trimStart('/').lowercase() }
        val written = HashSet<String>()

        ZipFile(sourceZip).use { src ->
            ZipOutputStream(BufferedOutputStream(FileOutputStream(targetZip, false))).use { zos ->
                val entries = src.entries()
                while (entries.hasMoreElements()) {
                    val entry = entries.nextElement()
                    if (entry.isDirectory) continue
                    val key = entry.name.trimStart('/').lowercase()
                    if (key in delKeys) continue
                    written.add(key)

                    val mod = modByKey[key]
                    val streamer = streamByKey[key]
                    when {
                        mod != null -> writeDeflated(zos, entry.name, mod.second)
                        streamer != null -> {
                            zos.putNextEntry(ZipEntry(entry.name).apply { method = ZipEntry.DEFLATED })
                            src.getInputStream(entry).use { input -> streamer(input, zos) }
                            zos.closeEntry()
                        }
                        entry.method == ZipEntry.STORED -> {
                            val bytes = src.getInputStream(entry).use { it.readBytes() }
                            writeStored(zos, entry.name, bytes)
                        }
                        else -> {
                            zos.putNextEntry(ZipEntry(entry.name).apply { method = ZipEntry.DEFLATED })
                            src.getInputStream(entry).use { input -> input.copyTo(zos) }
                            zos.closeEntry()
                        }
                    }
                }
                // Write any brand-new parts that did not exist in sourceZip.
                for ((key, pair) in modByKey) {
                    if (key in written || key in delKeys) continue
                    writeDeflated(zos, pair.first, pair.second)
                }
            }
        }
    }

    fun relsPathFor(partPath: String): String {
        val clean = partPath.trimStart('/')
        val dir = clean.substringBeforeLast('/', "")
        val name = clean.substringAfterLast('/')
        return if (dir.isEmpty()) "_rels/$name.rels" else "$dir/_rels/$name.rels"
    }

    /** Removes `<Override PartName="/..."/>` matching [partPath] from `[Content_Types].xml`. Returns true if modified. */
    fun removeContentTypeOverride(doc: Document, partPath: String): Boolean {
        val expected = "/" + partPath.trimStart('/')
        val root = doc.documentElement ?: return false
        var changed = false
        for (el in XmlDom.childElements(root, "Override")) {
            if (el.getAttribute("PartName").equals(expected, ignoreCase = true)) {
                root.removeChild(el)
                changed = true
            }
        }
        return changed
    }

    /** Removes `<Relationship>` targeting [targetPart] (resolved from [ownerPart]'s directory) from a `.rels` document. */
    fun removeRelationshipToPart(relsDoc: Document, ownerPart: String, targetPart: String): Boolean {
        val baseDir = ownerPart.trimStart('/').substringBeforeLast('/', "")
        val expected = targetPart.trimStart('/').lowercase()
        val root = relsDoc.documentElement ?: return false
        var changed = false
        for (el in XmlDom.childElements(root, "Relationship")) {
            if (el.getAttribute("TargetMode").equals("External", ignoreCase = true)) continue
            val raw = el.getAttribute("Target")
            if (raw.isNullOrEmpty()) continue
            val resolved = OpcPackage.resolve(baseDir, raw).lowercase()
            if (resolved == expected) {
                root.removeChild(el)
                changed = true
            }
        }
        return changed
    }

    const val CONTENT_TYPES = "[Content_Types].xml"

    /** An empty `.rels` document. */
    fun emptyRelationships(): Document = XmlDom.parse(
        """<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${XmlDom.PKG_REL_NS}"/>""".toByteArray(),
    )

    /** Adds a relationship of [type] from [ownerPart] to [targetPart] to [relsDoc]; returns its new id. */
    fun addRelationship(relsDoc: Document, ownerPart: String, type: String, targetPart: String): String {
        val root = relsDoc.documentElement
        val used = XmlDom.childElements(root, "Relationship").mapTo(HashSet()) { it.getAttribute("Id") }
        var n = used.size + 1
        while ("rId$n" in used) n++
        val id = "rId$n"
        val el = relsDoc.createElementNS(
            root.namespaceURI ?: XmlDom.PKG_REL_NS,
            if (root.prefix.isNullOrEmpty()) "Relationship" else "${root.prefix}:Relationship",
        )
        el.setAttribute("Id", id)
        el.setAttribute("Type", type)
        el.setAttribute("Target", relativeTarget(ownerPart.trimStart('/').substringBeforeLast('/', ""), targetPart))
        root.appendChild(el)
        return id
    }

    /** Relative path from [fromDir] to [target], both package paths without a leading slash. */
    fun relativeTarget(fromDir: String, target: String): String {
        val from = fromDir.split('/').filter { it.isNotEmpty() }
        val to = target.trimStart('/').split('/').filter { it.isNotEmpty() }
        var common = 0
        while (common < from.size && common < to.size - 1 && from[common] == to[common]) common++
        val sb = StringBuilder()
        repeat(from.size - common) { sb.append("../") }
        sb.append(to.drop(common).joinToString("/"))
        return sb.toString()
    }

    /** Adds `<Override PartName="/[part]" ContentType="[contentType]"/>` unless there is one; returns true if added. */
    fun addContentTypeOverride(ct: Document, part: String, contentType: String): Boolean {
        val root = ct.documentElement
        val name = "/" + part.trimStart('/')
        if (XmlDom.childElements(root, "Override").any { it.getAttribute("PartName").equals(name, ignoreCase = true) }) return false
        val el = ct.createElementNS(
            root.namespaceURI ?: XmlDom.CONTENT_TYPES_NS,
            if (root.prefix.isNullOrEmpty()) "Override" else "${root.prefix}:Override",
        )
        el.setAttribute("PartName", name)
        el.setAttribute("ContentType", contentType)
        root.appendChild(el)
        return true
    }

    private fun writeDeflated(zos: ZipOutputStream, name: String, bytes: ByteArray) {
        val out = ZipEntry(name).apply { method = ZipEntry.DEFLATED }
        zos.putNextEntry(out)
        zos.write(bytes)
        zos.closeEntry()
    }

    private fun writeStored(zos: ZipOutputStream, name: String, bytes: ByteArray) {
        val crc = CRC32().apply { update(bytes) }
        val out = ZipEntry(name).apply {
            method = ZipEntry.STORED
            size = bytes.size.toLong()
            compressedSize = bytes.size.toLong()
            this.crc = crc.value
        }
        zos.putNextEntry(out)
        zos.write(bytes)
        zos.closeEntry()
    }
}
