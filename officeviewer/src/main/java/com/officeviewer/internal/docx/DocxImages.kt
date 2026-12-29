package com.officeviewer.internal.docx

import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.docx.DocxTextPatcher.W_NS
import com.officeviewer.internal.edit.NewImage
import com.officeviewer.internal.edit.OpcMedia
import com.officeviewer.internal.edit.XmlDom
import org.w3c.dom.Element
import org.w3c.dom.Node
import kotlin.math.abs

/** Puts one picture in a DOCX package and in a paragraph of its main part. */
internal class DocxImages(pkg: OpcPackage, main: String) : DocxParts(pkg, main) {

    /** Adds the file [image], under a name not in [taken]; returns the id of the main part's relationship to it. */
    fun add(image: NewImage, taken: MutableSet<String>): String {
        val dir = main.substringBeforeLast('/', "").let { if (it.isEmpty()) "media" else "$it/media" }
        val part = OpcMedia.partName(pkg, dir, image, taken)
        put(part, image.bytes)
        contentTypes { OpcMedia.declare(it, part, image) }
        return relate(OpcMedia.IMAGE_REL, part)
    }

    /** An id for `wp:docPr` that no drawing has, in [root] (the main part as it now is) or any other part of the text. */
    fun drawingId(root: Element): Long {
        val used = HashSet<Long>()
        fun collect(e: Element) {
            val all = e.getElementsByTagNameNS("*", "docPr")
            for (i in 0 until all.length) (all.item(i) as Element).getAttribute("id").toLongOrNull()?.let { used.add(it) }
        }
        collect(root)
        for (rel in pkg.rels(main).values) {
            if (!rel.external && rel.type.substringAfterLast('/') in TEXT_PARTS) doc(rel.target)?.let { collect(it.documentElement) }
        }
        return OpcMedia.freeId(used)
    }

    companion object {
        private val TEXT_PARTS = setOf("header", "footer", "footnotes", "endnotes", "comments", "glossaryDocument")
        private const val WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"

        /** Stands for the picture while its place is made; one the text does not hold is taken. */
        private const val PLACE = '\uE0F7'

        /** [p] with an inline picture before character [at] of its text, or null when it cannot go there. */
        fun insert(p: Element, at: Int, relId: String, id: Long, widthPt: Float, heightPt: Float): Element? {
            val text = DocxTextPatcher.textOf(p) ?: return null
            val i = at.coerceIn(0, text.length)
            val place = generateSequence(PLACE) { it + 1 }.first { it !in text }
            // Typing finds the run a character belongs in; the picture then takes the character's place.
            val out = DocxTextPatcher.setText(p, text.substring(0, i) + place + text.substring(i))?.singleOrNull() ?: return null
            val t = DocxTextPatcher.atoms(out)?.firstOrNull { it.text && it.ch == place }?.node ?: return null
            val whole = t.textContent
            val cut = whole.indexOf(place)
            val run = t.parentNode
            fun piece(s: String) {
                if (s.isEmpty()) return
                val e = t.cloneNode(false) as Element
                e.appendChild(t.ownerDocument.createTextNode(s))
                XmlDom.setXmlSpacePreserve(e)
                run.insertBefore(e, t)
            }
            piece(whole.substring(0, cut))
            run.insertBefore(t.ownerDocument.importNode(drawing(relId, id, widthPt, heightPt, t), true), t)
            piece(whole.substring(cut + 1))
            run.removeChild(t)
            return out
        }

        private fun drawing(relId: String, id: Long, widthPt: Float, heightPt: Float, like: Element): Element {
            val cx = (widthPt * NewImage.EMU_PER_PT).toLong()
            val cy = (heightPt * NewImage.EMU_PER_PT).toLong()
            val w = like.prefix?.takeIf { it.isNotEmpty() } ?: "w"
            val pic = OpcMedia.picture("pic", id, relId, 0, 0, cx, cy)
                .replaceFirst("<pic:pic>", """<pic:pic xmlns:pic="${OpcMedia.PIC_NS}" xmlns:r="${XmlDom.REL_NS}">""")
            val xml = """<$w:drawing xmlns:$w="$W_NS"><wp:inline xmlns:wp="$WP_NS" distT="0" distB="0" distL="0" distR="0">""" +
                """<wp:extent cx="$cx" cy="$cy"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="$id" name="Picture $id"/>""" +
                """<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="${OpcMedia.A_NS}" noChangeAspect="1"/></wp:cNvGraphicFramePr>""" +
                """<a:graphic xmlns:a="${OpcMedia.A_NS}"><a:graphicData uri="${OpcMedia.PIC_NS}">$pic</a:graphicData></a:graphic></wp:inline></$w:drawing>"""
            return XmlDom.parse(xml.toByteArray()).documentElement
        }

        /** The width and height, in points, that a picture in [p] has room for: its cell's or column's, on its section's page. */
        fun room(p: Element): Pair<Float, Float> {
            var cell: Float? = null
            var box: Pair<Float, Float>? = null
            var top: Element = p
            while (true) {
                val parent = top.parentNode as? Element ?: break
                if (XmlDom.localNameOf(parent) == "body") break
                if (cell == null && box == null && XmlDom.localNameOf(parent) == "tc") cell = cellWidth(parent)
                if (box == null && XmlDom.localNameOf(parent) == DocxShapes.TEXT) box = boxSize(parent)
                top = parent
            }
            // A section's page is told of at its end: by its last paragraph, or for the last one by the body.
            var sect: Element? = null
            var n: Node? = top
            while (n != null && sect == null) {
                if (n is Element) sect = if (XmlDom.localNameOf(n) == "sectPr") n else DocxTextPatcher.sectionOf(n)
                n = n.nextSibling
            }
            fun twips(child: String, name: String, default: Int) =
                sect?.let { XmlDom.firstChild(it, child) }?.getAttributeNS(W_NS, name)?.toFloatOrNull()?.toInt() ?: default
            var width = twips("pgSz", "w", 12240) - twips("pgMar", "left", 1440) - twips("pgMar", "right", 1440) - twips("pgMar", "gutter", 0)
            val columns = twips("cols", "num", 1).coerceAtLeast(1)
            width = (width - (columns - 1) * twips("cols", "space", 720)) / columns
            val height = twips("pgSz", "h", 15840) - abs(twips("pgMar", "top", 1440)) - abs(twips("pgMar", "bottom", 1440))
            val w = box?.first ?: (width / 20f)
            val h = box?.second ?: (height / 20f)
            // Leaves the line that holds the picture some room for its spacing.
            return minOf(w, cell ?: w).coerceAtLeast(36f) to (h * 0.9f).coerceAtLeast(36f)
        }

        /** The room in the text box with [content], in points, if it is a shape that says how large it is. */
        private fun boxSize(content: Element): Pair<Float, Float>? {
            val shape = content.parentNode?.parentNode as? Element ?: return null
            val size = XmlDom.firstChild(shape, "spPr")?.let { XmlDom.firstChild(it, "xfrm") }?.let { XmlDom.firstChild(it, "ext") } ?: return null
            val body = XmlDom.firstChild(shape, "bodyPr")
            fun inset(name: String, usual: Float) = body?.getAttribute(name)?.toFloatOrNull() ?: usual
            val w = (size.getAttribute("cx").toFloatOrNull() ?: return null) - inset("lIns", 91440f) - inset("rIns", 91440f)
            val h = (size.getAttribute("cy").toFloatOrNull() ?: return null) - inset("tIns", 45720f) - inset("bIns", 45720f)
            return w / 12700f to h / 12700f
        }

        private fun cellWidth(tc: Element): Float? {
            fun attr(e: Element?, name: String) = e?.getAttributeNS(W_NS, name).orEmpty()
            val own = XmlDom.firstChild(tc, "tcPr")?.let { XmlDom.firstChild(it, "tcW") }
            val twips = attr(own, "w").toFloatOrNull()?.takeIf { it > 0 && attr(own, "type").let { t -> t == "dxa" || t.isEmpty() } } ?: run {
                val row = tc.parentNode as? Element ?: return null
                val table = row.parentNode as? Element ?: return null
                val grid = XmlDom.firstChild(table, "tblGrid")?.let { XmlDom.childElements(it, "gridCol") } ?: return null
                fun span(c: Element) = XmlDom.firstChild(c, "tcPr")?.let { XmlDom.firstChild(it, "gridSpan") }?.let { attr(it, "val").toIntOrNull() } ?: 1
                val from = XmlDom.childElements(row, "tc").takeWhile { it !== tc }.sumOf { span(it) }
                grid.drop(from).take(span(tc)).sumOf { (attr(it, "w").toFloatOrNull() ?: 0f).toDouble() }.toFloat().takeIf { it > 0 }
            }
            // Less the space Word leaves at the sides of a cell.
            return twips?.let { (it - 216f) / 20f }
        }
    }
}
