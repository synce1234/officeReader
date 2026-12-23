package com.officeviewer.internal.edit

import com.officeviewer.internal.OpcPackage
import org.w3c.dom.Document

/** A picture to put in a document: PNG or JPEG, which every version of Office reads, with its size in pixels. */
internal class NewImage private constructor(val bytes: ByteArray, val extension: String, val widthPx: Int, val heightPx: Int) {
    val contentType: String get() = "image/$extension"

    /**
     * Its size in points: as many as its pixels take at 96 to the inch, as Office does for a picture that
     * names no resolution, made smaller (never larger) to fit [maxWidth] by [maxHeight] in its own proportions.
     */
    fun fit(maxWidth: Float, maxHeight: Float): Pair<Float, Float> {
        val w = widthPx * 0.75f
        val h = heightPx * 0.75f
        val scale = minOf(1f, maxWidth / w, maxHeight / h)
        return (w * scale).coerceAtLeast(1f) to (h * scale).coerceAtLeast(1f)
    }

    companion object {
        const val EMU_PER_PT = 12700

        /** The picture in [bytes], or null when it is not a PNG or JPEG file whose size can be read. */
        fun of(bytes: ByteArray): NewImage? {
            val (type, size) = pngSize(bytes)?.let { "png" to it } ?: jpegSize(bytes)?.let { "jpeg" to it } ?: return null
            return if (size.first > 0 && size.second > 0) NewImage(bytes, type, size.first, size.second) else null
        }

        private fun u8(b: ByteArray, i: Int) = b[i].toInt() and 0xFF
        private fun u16(b: ByteArray, i: Int) = (u8(b, i) shl 8) or u8(b, i + 1)

        private val PNG = intArrayOf(0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A)

        private fun pngSize(b: ByteArray): Pair<Int, Int>? {
            if (b.size < 24 || PNG.indices.any { u8(b, it) != PNG[it] }) return null
            return ((u16(b, 16) shl 16) or u16(b, 18)) to ((u16(b, 20) shl 16) or u16(b, 22))
        }

        private fun jpegSize(b: ByteArray): Pair<Int, Int>? {
            if (b.size < 4 || u16(b, 0) != 0xFFD8) return null
            var i = 2
            while (i + 9 < b.size) {
                if (u8(b, i) != 0xFF) return null
                val marker = u8(b, i + 1)
                when {
                    marker == 0xFF -> i++
                    // Markers that stand alone.
                    marker == 0x01 || marker in 0xD0..0xD8 -> i += 2
                    // Start of frame; C4, C8 and CC are something else.
                    marker in 0xC0..0xCF && marker != 0xC4 && marker != 0xC8 && marker != 0xCC -> return u16(b, i + 7) to u16(b, i + 5)
                    marker == 0xD9 || marker == 0xDA -> return null
                    else -> i += 2 + u16(b, i + 2)
                }
            }
            return null
        }
    }
}

/** Adds picture files to a package, the same way for DOCX, XLSX and PPTX. */
internal object OpcMedia {
    const val IMAGE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
    const val A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
    const val PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"

    /** The first free `[dir]/imageN.ext`, whatever extension an `imageN` there has; [taken] are lowercase names in use elsewhere. */
    fun partName(pkg: OpcPackage, dir: String, image: NewImage, taken: MutableSet<String>): String {
        val prefix = "$dir/image"
        val used = (pkg.partNames().map { it.lowercase() } + taken)
            .filter { it.startsWith(prefix.lowercase()) }
            .mapTo(HashSet()) { it.substring(prefix.length).substringBefore('.') }
        val n = generateSequence(1) { it + 1 }.first { it.toString() !in used }
        return "$prefix$n.${image.extension}".also { taken.add(it.lowercase()) }
    }

    /** Makes [ct] say what type [part] is, by its extension where that can be; returns true if it changed. */
    fun declare(ct: Document, part: String, image: NewImage): Boolean {
        val root = ct.documentElement
        val same = XmlDom.childElements(root, "Default").firstOrNull { it.getAttribute("Extension").equals(image.extension, ignoreCase = true) }
        if (same != null) {
            if (same.getAttribute("ContentType").equals(image.contentType, ignoreCase = true)) return false
            return OpcPatcher.addContentTypeOverride(ct, part, image.contentType)
        }
        val el = ct.createElementNS(
            root.namespaceURI ?: XmlDom.CONTENT_TYPES_NS,
            if (root.prefix.isNullOrEmpty()) "Default" else "${root.prefix}:Default",
        )
        el.setAttribute("Extension", image.extension)
        el.setAttribute("ContentType", image.contentType)
        // Defaults go before overrides, as Office writes them.
        root.insertBefore(el, XmlDom.childElements(root, "Override").firstOrNull())
        return true
    }

    /**
     * A picture element named with [prefix] (`pic`, `xdr` or `p`, which must be declared around it, as must
     * `a` and `r`), showing relationship [relId] at [x], [y] with size [cx] by [cy], in EMU.
     */
    fun picture(prefix: String, id: Long, relId: String, x: Long, y: Long, cx: Long, cy: Long): String {
        val nvPr = if (prefix == "p") "<p:nvPr/>" else ""
        return """<$prefix:pic><$prefix:nvPicPr><$prefix:cNvPr id="$id" name="Picture $id"/>""" +
            """<$prefix:cNvPicPr><a:picLocks noChangeAspect="1"/></$prefix:cNvPicPr>$nvPr</$prefix:nvPicPr>""" +
            """<$prefix:blipFill><a:blip r:embed="$relId"/><a:stretch><a:fillRect/></a:stretch></$prefix:blipFill>""" +
            """<$prefix:spPr><a:xfrm><a:off x="$x" y="$y"/><a:ext cx="$cx" cy="$cy"/></a:xfrm>""" +
            """<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></$prefix:spPr></$prefix:pic>"""
    }

    /** An id for a new drawing object that is in none of [used]. */
    fun freeId(used: Set<Long>): Long {
        val next = (used.maxOrNull() ?: 0L).coerceAtLeast(0L) + 1
        return if (next <= Int.MAX_VALUE) next else generateSequence(1L) { it + 1 }.first { it !in used }
    }
}
