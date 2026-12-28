package com.officeviewer.internal.diagram

import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.Theme
import com.officeviewer.internal.edit.XmlDom
import com.officeviewer.internal.edit.plainColors
import com.officeviewer.internal.export.PackageWriter
import com.officeviewer.internal.xml.XElement
import org.w3c.dom.Element

/** A SmartArt to be written into another document: its parts, looking the same whatever theme that document has. */
internal class DiagramCopy private constructor(val parts: List<Part>, val margins: DiagramMargins) {

    /** What a part of a SmartArt is, by the attribute of `dgm:relIds` that names it; the drawing is named by the data. */
    enum class Kind(val attribute: String?, val file: String, val relation: String, val contentType: String) {
        DATA("dm", "data", "$OFFICE/diagramData", "$DRAWINGML.diagramData+xml"),
        LAYOUT("lo", "layout", "$OFFICE/diagramLayout", "$DRAWINGML.diagramLayout+xml"),
        STYLE("qs", "quickStyle", "$OFFICE/diagramQuickStyle", "$DRAWINGML.diagramStyle+xml"),
        COLORS("cs", "colors", "$OFFICE/diagramColors", "$DRAWINGML.diagramColors+xml"),
        DRAWING(null, "drawing", "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing", "application/vnd.ms-office.drawingml.diagramDrawing+xml"),
    }

    /** [bytes] refers to [rels] by their ids; [images] holds the pictures among them, by id. */
    class Part(val kind: Kind, val bytes: ByteArray, val rels: List<OpcPackage.Relationship>, val images: Map<String, ByteArray>)

    companion object {
        private const val OFFICE = XmlDom.REL_NS
        private const val DRAWINGML = "application/vnd.openxmlformats-officedocument.drawingml"
        private const val A = "http://schemas.openxmlformats.org/drawingml/2006/main"

        /** Stands in the data for the id the drawing has in the new document. */
        const val DRAWING_ID = "rIdOfDrawing"

        /** What may stand before the font in the look of a text. */
        private val BEFORE_FONT = setOf(
            "ln", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "effectLst", "effectDag",
            "highlight", "uLnTx", "uLn", "uFillTx", "uFill",
        )

        /** The SmartArt [relIds] of [part] names; null when a part of it is missing or needs more than pictures. */
        fun of(pkg: OpcPackage, part: String, relIds: XElement, theme: Theme, clrMap: Map<String, String>, margins: DiagramMargins): DiagramCopy? {
            val parts = Kind.entries.map { kind ->
                val name = (if (kind.attribute != null) pkg.relTarget(part, relIds.relAttr(kind.attribute)) else pkg.relByType(part, "/diagramDrawing")) ?: return null
                val rels = pkg.rels(name).values.toList()
                val images = HashMap<String, ByteArray>()
                for (r in rels) if (!r.external) {
                    if (!r.type.endsWith("/image") || !PackageWriter.takes(r.target.substringAfterLast('.'))) return null
                    images[r.id] = pkg.bytes(r.target) ?: return null
                }
                Part(kind, plain(kind, pkg.bytes(name) ?: return null, theme, clrMap), rels, images)
            }
            return DiagramCopy(parts, margins)
        }

        private fun plain(kind: Kind, bytes: ByteArray, theme: Theme, clrMap: Map<String, String>): ByteArray {
            if (kind == Kind.LAYOUT) return bytes
            val doc = XmlDom.parse(bytes)
            val all = doc.documentElement.getElementsByTagName("*").let { l -> List(l.length) { l.item(it) as Element } }
            for (e in all) if (e.localName == "dataModelExt" && e.hasAttribute("relId")) e.setAttribute("relId", DRAWING_ID)
            for (e in all) if (e.namespaceURI == A) font(e, theme)
            plainColors(all, theme, clrMap)
            return XmlDom.serialize(doc)
        }

        /** Names the theme's font in the look [e] of a text that names none. */
        private fun font(e: Element, theme: Theme) {
            if (e.localName == "latin") {
                val font = when (e.getAttribute("typeface")) {
                    "+mn-lt" -> theme.minorFont
                    "+mj-lt" -> theme.majorFont
                    else -> null
                }
                font?.let { e.setAttribute("typeface", it) }
            } else if (e.localName == "rPr" && XmlDom.firstChild(e, "latin") == null) {
                val latin = e.ownerDocument.createElementNS(A, "a:latin")
                latin.setAttribute("typeface", theme.minorFont ?: return)
                e.insertBefore(latin, XmlDom.childElements(e).firstOrNull { it.localName !in BEFORE_FONT })
            }
        }
    }
}
