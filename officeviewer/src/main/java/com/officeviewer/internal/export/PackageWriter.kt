package com.officeviewer.internal.export

import com.officeviewer.internal.chart.ChartCopy
import com.officeviewer.internal.diagram.DiagramCopy
import com.officeviewer.internal.edit.OpcPatcher
import com.officeviewer.internal.edit.XmlDom
import com.officeviewer.internal.vba.VbaProject
import com.officeviewer.model.ImageData
import java.io.BufferedOutputStream
import java.io.Closeable
import java.io.File
import java.io.FileOutputStream
import java.io.OutputStreamWriter
import java.io.Writer
import java.util.IdentityHashMap
import java.util.zip.ZipEntry
import java.util.zip.ZipOutputStream

/**
 * Writes a new Office package. Parts go straight into the ZIP in the order they are given; pictures,
 * relationships and content types are collected on the way and written by [finish].
 */
internal class PackageWriter(target: File) : Closeable {
    private class Rel(val id: String, val type: String, val target: String, val external: Boolean)

    private val zip = ZipOutputStream(BufferedOutputStream(FileOutputStream(target)))
    private val rels = LinkedHashMap<String, ArrayList<Rel>>()
    private val overrides = LinkedHashMap<String, String>()
    private val defaults = linkedMapOf("rels" to "application/vnd.openxmlformats-package.relationships+xml", "xml" to "application/xml")
    private val pending = LinkedHashMap<String, ByteArray>()
    private val images = LinkedHashMap<String, ImageData>()
    private var charts = 0
    private var diagrams = 0
    private val imageParts = IdentityHashMap<ByteArray, String>()

    fun part(name: String, contentType: String, xml: String) = part(name, contentType) { it.write(xml) }

    fun part(name: String, contentType: String, write: (Writer) -> Unit) {
        overrides[name] = contentType
        entry(name, write)
    }

    /** Adds a part when another is being written: it follows when the package is finished. */
    fun later(name: String, contentType: String?, content: ByteArray) {
        contentType?.let { overrides[name] = it }
        pending[name] = content
    }

    fun default(extension: String, contentType: String) {
        defaults[extension] = contentType
    }

    private fun entry(name: String, write: (Writer) -> Unit) {
        zip.putNextEntry(ZipEntry(name))
        val w = OutputStreamWriter(zip, Charsets.UTF_8)
        w.write(HEADER)
        write(w)
        w.flush()
        zip.closeEntry()
    }

    /** The id of a relationship from [owner] ("" for the package itself) to part or address [target]. */
    fun rel(owner: String, type: String, target: String, external: Boolean = false): String {
        val list = rels.getOrPut(owner) { ArrayList() }
        val full = if (type.startsWith("http")) type else "$REL/$type"
        list.firstOrNull { it.type == full && it.target == target && it.external == external }?.let { return it.id }
        return "rId${list.size + 1}".also { list.add(Rel(it, full, target, external)) }
    }

    /** The id of a relationship from [owner] to [image], kept in [dir]; null for a kind Office does not read. */
    fun image(owner: String, dir: String, image: ImageData): String? = imagePart(dir, image)?.let { rel(owner, "image", it) }

    private fun imagePart(dir: String, image: ImageData): String? {
        val (ext, type) = IMAGE_TYPES[image.format.lowercase()] ?: return null
        return imageParts.getOrPut(image.bytes) {
            "$dir/image${images.size + 1}.$ext".also {
                images[it] = image
                defaults[ext] = type
            }
        }
    }

    /** Adds [macros], which belong to the main part [owner]. */
    fun macros(owner: String, macros: VbaProject) {
        val part = owner.substringBeforeLast('/') + "/vbaProject." + VbaProject.EXTENSION
        default(VbaProject.EXTENSION, VbaProject.CONTENT_TYPE)
        later(part, null, macros.bytes)
        rel(owner, VbaProject.RELATION, part)
    }

    /** Adds [copy] to the package, its parts under [dir], and gives the id of the relationship from [owner] to it. */
    fun chart(owner: String, dir: String, copy: ChartCopy): String {
        val part = "$dir/charts/chart${++charts}.xml"
        val xml = copy.workbook?.let { book ->
            val sheet = "$dir/embeddings/Microsoft_Excel_Sheet$charts.xlsx"
            default("xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            later(sheet, null, book)
            copy.linkedTo(rel(part, "package", sheet))
        } ?: copy.xml
        later(part, "application/vnd.openxmlformats-officedocument.drawingml.chart+xml", (HEADER + xml).toByteArray())
        return rel(owner, "chart", part)
    }

    /** Adds the parts of [copy] to the package, under [dir], and gives the graphic by which [owner] shows it. */
    fun diagram(owner: String, dir: String, copy: DiagramCopy): String {
        val number = ++diagrams
        fun name(kind: DiagramCopy.Kind) = "$dir/diagrams/${kind.file}$number.xml"
        val ids = copy.parts.associate { it.kind to rel(owner, it.kind.relation, name(it.kind)) }
        for (p in copy.parts) {
            val name = name(p.kind)
            // The part names its relationships itself.
            if (p.rels.isNotEmpty()) {
                rels[name] = p.rels.mapTo(ArrayList()) { r ->
                    val image = p.images[r.id] ?: return@mapTo Rel(r.id, r.type, r.target, r.external)
                    Rel(r.id, r.type, imagePart("$dir/media", ImageData(image, r.target.substringAfterLast('.'))) ?: r.target, false)
                }
            }
            val drawing = ids.getValue(DiagramCopy.Kind.DRAWING)
            val content = if (p.kind == DiagramCopy.Kind.DATA) String(p.bytes, Charsets.UTF_8).replace(DiagramCopy.DRAWING_ID, drawing).toByteArray() else p.bytes
            later(name, p.kind.contentType, content)
        }
        val refs = ids.entries.mapNotNull { (kind, id) -> kind.attribute?.let { """ r:$it="$id"""" } }.joinToString("")
        return """<a:graphic xmlns:a="$DRAWINGML/main"><a:graphicData uri="$DRAWINGML/diagram">""" +
            """<dgm:relIds xmlns:dgm="$DRAWINGML/diagram" xmlns:r="$REL"$refs/></a:graphicData></a:graphic>"""
    }

    /** The id of a relationship to a web or other outside address; null when it cannot be written as one. */
    fun link(owner: String, url: String): String? = uri(url)?.let { rel(owner, "hyperlink", it, external = true) }

    fun finish() {
        for ((name, content) in pending + images.mapValues { it.value.bytes }) {
            zip.putNextEntry(ZipEntry(name))
            zip.write(content)
            zip.closeEntry()
        }
        for ((owner, list) in rels) entry(if (owner.isEmpty()) "_rels/.rels" else OpcPatcher.relsPathFor(owner)) { w ->
            w.write("""<Relationships xmlns="${XmlDom.PKG_REL_NS}">""")
            for (r in list) {
                val target = if (r.external) r.target else OpcPatcher.relativeTarget(owner.substringBeforeLast('/', ""), r.target)
                val mode = if (r.external) """ TargetMode="External"""" else ""
                w.write("""<Relationship Id="${r.id}" Type="${r.type}" Target="${esc(target)}"$mode/>""")
            }
            w.write("</Relationships>")
        }
        entry(OpcPatcher.CONTENT_TYPES) { w ->
            w.write("""<Types xmlns="${XmlDom.CONTENT_TYPES_NS}">""")
            for ((ext, type) in defaults) w.write("""<Default Extension="$ext" ContentType="$type"/>""")
            for ((name, type) in overrides) w.write("""<Override PartName="/$name" ContentType="$type"/>""")
            w.write("</Types>")
        }
    }

    override fun close() = zip.close()

    companion object {
        const val REL = XmlDom.REL_NS
        private const val DRAWINGML = "http://schemas.openxmlformats.org/drawingml/2006"
        const val HEADER = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>""" + "\n"

        private val IMAGE_TYPES = mapOf(
            "png" to ("png" to "image/png"), "jpeg" to ("jpeg" to "image/jpeg"), "jpg" to ("jpeg" to "image/jpeg"),
            "gif" to ("gif" to "image/gif"), "bmp" to ("bmp" to "image/bmp"), "emf" to ("emf" to "image/x-emf"),
            "wmf" to ("wmf" to "image/x-wmf"), "tif" to ("tiff" to "image/tiff"), "tiff" to ("tiff" to "image/tiff"),
        )

        /** Whether pictures of the kind [extension] names can be written. */
        fun takes(extension: String) = extension.lowercase() in IMAGE_TYPES

        /** Text for XML content or an attribute, without the characters XML cannot hold. */
        fun esc(s: String): String {
            if (s.all { it in ' '..'~' && it != '&' && it != '<' && it != '>' && it != '"' }) return s
            val sb = StringBuilder(s.length + 16)
            var i = 0
            while (i < s.length) {
                val c = s[i]
                when {
                    c == '&' -> sb.append("&amp;")
                    c == '<' -> sb.append("&lt;")
                    c == '>' -> sb.append("&gt;")
                    c == '"' -> sb.append("&quot;")
                    c == '\n' || c == '\r' || c == '\t' -> sb.append("&#").append(c.code).append(';')
                    c < ' ' || c == '\uFFFE' || c == '\uFFFF' -> Unit
                    c.isHighSurrogate() -> if (i + 1 < s.length && s[i + 1].isLowSurrogate()) sb.append(c).append(s[++i])
                    c.isLowSurrogate() -> Unit
                    else -> sb.append(c)
                }
                i++
            }
            return sb.toString()
        }

        /** "RRGGBB" of a color. */
        fun hex(color: Int): String = Integer.toHexString(color and 0xFFFFFF).padStart(6, '0').uppercase()

        /** [url] with the characters an address cannot hold escaped: Office refuses a file with a malformed one. */
        fun uri(url: String): String? {
            val sb = StringBuilder(url.length)
            var fragment = false
            val s = url.trim().replace('\\', '/')
            for ((i, c) in s.withIndex()) {
                val ok = c in 'a'..'z' || c in 'A'..'Z' || c in '0'..'9' || c in "-._~:/?@!$&'()*+,;=" ||
                    (c == '#' && !fragment) ||
                    (c == '%' && i + 2 < s.length && s[i + 1].digitToIntOrNull(16) != null && s[i + 2].digitToIntOrNull(16) != null)
                if (c == '#') fragment = true
                if (ok || c.code > 0x9F && !c.isWhitespace()) {
                    sb.append(c)
                } else {
                    for (b in c.toString().toByteArray()) sb.append('%').append(Integer.toHexString(b.toInt() and 0xFF).padStart(2, '0').uppercase())
                }
            }
            return sb.toString().takeIf { it.isNotEmpty() && runCatching { java.net.URI(it) }.isSuccess }
        }
    }
}
