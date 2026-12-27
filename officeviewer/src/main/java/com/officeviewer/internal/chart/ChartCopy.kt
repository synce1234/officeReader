package com.officeviewer.internal.chart

import com.officeviewer.internal.ColorResolver
import com.officeviewer.internal.Theme
import com.officeviewer.internal.edit.XmlDom
import org.w3c.dom.Element

/** A chart to be written into another document: its part, without a header, and the workbook its numbers are edited in. */
internal class ChartCopy(val xml: String, val workbook: ByteArray?) {

    /** The part with its workbook at relationship [id]. */
    fun linkedTo(id: String): String =
        xml.removeSuffix(END) + """<c:externalData xmlns:r="${XmlDom.REL_NS}" r:id="$id"><c:autoUpdate val="0"/></c:externalData>""" + END

    companion object {
        private const val END = "</c:chartSpace>"
        private const val C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
        private const val A = "http://schemas.openxmlformats.org/drawingml/2006/main"

        /** What follows the workbook in a chart part, and the workbook itself: all of it refers to other parts. */
        private val AFTER = listOf("externalData", "printSettings", "userShapes", "extLst")

        /**
         * The chart part [bytes] of [workbook], made to look the same in a document with another theme and other
         * sizes of text; null when it cannot stand without other parts of the workbook.
         */
        fun of(bytes: ByteArray, theme: Theme, workbook: ByteArray): ChartCopy? {
            val doc = XmlDom.parse(bytes)
            val root = doc.documentElement
            if (root.namespaceURI != C || root.nodeName != "c:chartSpace") return null
            for (name in AFTER) XmlDom.removeChildren(root, name)
            val all = root.getElementsByTagName("*").let { l -> List(l.length) { l.item(it) as Element } }
            if (all.any { e -> List(e.attributes.length) { e.attributes.item(it) }.any { it.namespaceURI == XmlDom.REL_NS } }) return null

            val names = ColorResolver.DEFAULT_MAP
            for (e in all) {
                if (e.namespaceURI != A || e.localName != "schemeClr") continue
                val name = e.getAttribute("val")
                val color = theme.colors[names[name] ?: name] ?: continue
                val plain = doc.createElementNS(A, "a:srgbClr")
                plain.setAttribute("val", Integer.toHexString(color and 0xFFFFFF).padStart(6, '0').uppercase())
                while (e.firstChild != null) plain.appendChild(e.firstChild)
                e.parentNode.replaceChild(plain, e)
            }
            textSize(root)
            val xml = String(XmlDom.serialize(doc), Charsets.UTF_8).let { it.substring(it.indexOf("<c:chartSpace")) }.trimEnd()
            return if (xml.endsWith(END)) ChartCopy(xml, workbook) else null
        }

        /** Says the 9 points this library, as Excel 2013, gives a chart in a workbook that names no size: a slide would make it 18. */
        private fun textSize(root: Element) {
            fun child(parent: Element, ns: String, name: String): Element =
                XmlDom.firstChild(parent, name) ?: root.ownerDocument.createElementNS(ns, (if (ns == C) "c:" else "a:") + name).also { parent.appendChild(it) }
            val text = child(root, C, "txPr")
            child(text, A, "bodyPr")
            if (XmlDom.firstChild(text, "p") == null) child(text, A, "lstStyle")
            val p = child(text, A, "p")
            val pPr = XmlDom.firstChild(p, "pPr") ?: root.ownerDocument.createElementNS(A, "a:pPr").also { p.insertBefore(it, p.firstChild) }
            val look = XmlDom.firstChild(pPr, "defRPr") ?: child(pPr, A, "defRPr")
            if (!look.hasAttribute("sz")) look.setAttribute("sz", "900")
        }
    }
}
