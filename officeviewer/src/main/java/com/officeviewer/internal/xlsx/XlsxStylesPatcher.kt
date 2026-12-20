package com.officeviewer.internal.xlsx

import com.officeviewer.internal.edit.CellStylePatch
import com.officeviewer.internal.edit.XmlDom
import com.officeviewer.model.CellHAlign
import com.officeviewer.model.VAlign
import org.w3c.dom.Document
import org.w3c.dom.Element
import java.util.Locale

/**
 * Surgically clones and deduplicates `<font>`, `<fill>`, and `<xf>` entries in `xl/styles.xml`.
 *
 * Existing style indices are NEVER mutated in place, so formatting one cell never alters any other
 * cell that originally shared the same `s` index. Every added font, fill, and cellXf is deduplicated
 * by its canonical XML signature and updates the parent `count` attribute accurately.
 */
internal object XlsxStylesPatcher {

    class Result(
        val stylesBytes: ByteArray,
        /** Maps `(baseStyleIndex, patch)` -> resolved style index `s` in the patched `styles.xml`. */
        val styleIndexMap: Map<Pair<Int, CellStylePatch>, Int>,
    )

    private val MINIMAL_STYLES_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs>
</styleSheet>""".toByteArray(Charsets.UTF_8)

    fun patch(
        stylesBytes: ByteArray?,
        requests: Set<Pair<Int, CellStylePatch>>,
    ): Result {
        val doc = XmlDom.parse(stylesBytes ?: MINIMAL_STYLES_XML)
        val root = doc.documentElement
        val ns = root.namespaceURI ?: XmlDom.SSML_NS
        val prefix = root.prefix

        val fontsEl = ensureSection(doc, root, ns, prefix, "fonts", listOf("fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs", "extLst"))
        val fillsEl = ensureSection(doc, root, ns, prefix, "fills", listOf("borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs", "extLst"))
        val cellXfsEl = ensureSection(doc, root, ns, prefix, "cellXfs", listOf("cellStyles", "dxfs", "tableStyles", "colors", "extLst"))

        val fontList = XmlDom.childElements(fontsEl, "font").toMutableList()
        if (fontList.isEmpty()) {
            val def = XmlDom.createElement(doc, ns, prefix, "font").apply {
                appendChild(XmlDom.createElement(doc, ns, prefix, "sz").apply { setAttribute("val", "11") })
                appendChild(XmlDom.createElement(doc, ns, prefix, "name").apply { setAttribute("val", "Calibri") })
            }
            fontsEl.appendChild(def)
            fontList.add(def)
        }
        val fillList = XmlDom.childElements(fillsEl, "fill").toMutableList()
        if (fillList.isEmpty()) {
            val noneFill = XmlDom.createElement(doc, ns, prefix, "fill").apply {
                appendChild(XmlDom.createElement(doc, ns, prefix, "patternFill").apply { setAttribute("patternType", "none") })
            }
            fillsEl.appendChild(noneFill)
            fillList.add(noneFill)
        }
        // ECMA-376 reserves fill 0 = none and fill 1 = gray125; user solid fills start at index 2.
        if (fillList.size == 1) {
            val grayFill = XmlDom.createElement(doc, ns, prefix, "fill").apply {
                appendChild(XmlDom.createElement(doc, ns, prefix, "patternFill").apply { setAttribute("patternType", "gray125") })
            }
            fillsEl.appendChild(grayFill)
            fillList.add(grayFill)
        }
        val xfList = XmlDom.childElements(cellXfsEl, "xf").toMutableList()
        if (xfList.isEmpty()) {
            val defXf = XmlDom.createElement(doc, ns, prefix, "xf").apply {
                setAttribute("numFmtId", "0")
                setAttribute("fontId", "0")
                setAttribute("fillId", "0")
                setAttribute("borderId", "0")
            }
            cellXfsEl.appendChild(defXf)
            xfList.add(defXf)
        }

        val fontIndexByKey = HashMap<String, Int>(fontList.size * 2)
        fontList.forEachIndexed { idx, el -> fontIndexByKey.putIfAbsent(canonicalKey(el), idx) }
        val fillIndexByKey = HashMap<String, Int>(fillList.size * 2)
        fillList.forEachIndexed { idx, el -> fillIndexByKey.putIfAbsent(canonicalKey(el), idx) }
        val xfIndexByKey = HashMap<String, Int>(xfList.size * 2)
        xfList.forEachIndexed { idx, el -> xfIndexByKey.putIfAbsent(canonicalKey(el), idx) }

        val resolved = HashMap<Pair<Int, CellStylePatch>, Int>(requests.size * 2)

        for (req in requests) {
            val (baseStyleIdx, patch) = req
            if (patch.isEmpty) {
                resolved[req] = baseStyleIdx
                continue
            }
            val baseXf = xfList.getOrElse(baseStyleIdx) { xfList[0] }
            val newXf = baseXf.cloneNode(true) as Element

            // 1. Font overrides -> clone & deduplicate <font>.
            if (patch.bold != null || patch.italic != null || patch.underline != null || patch.color != null) {
                val baseFontId = baseXf.getAttribute("fontId").toIntOrNull() ?: 0
                val baseFont = fontList.getOrElse(baseFontId) { fontList[0] }
                val newFont = baseFont.cloneNode(true) as Element
                applyFontPatch(doc, newFont, patch, ns, prefix)
                val fk = canonicalKey(newFont)
                val fontId = fontIndexByKey[fk] ?: run {
                    val idx = fontList.size
                    fontsEl.appendChild(newFont)
                    fontList.add(newFont)
                    fontIndexByKey[fk] = idx
                    idx
                }
                newXf.setAttribute("fontId", fontId.toString())
                newXf.setAttribute("applyFont", "1")
            }

            // 2. Fill override -> reuse fill 0 for clear, or deduplicate solid <fill>.
            if (patch.fill != null) {
                val fillId = if (patch.fill == CellStylePatch.CLEAR_COLOR) {
                    0
                } else {
                    val newFill = createSolidFill(doc, patch.fill, ns, prefix)
                    val k = canonicalKey(newFill)
                    fillIndexByKey[k] ?: run {
                        val idx = fillList.size
                        fillsEl.appendChild(newFill)
                        fillList.add(newFill)
                        fillIndexByKey[k] = idx
                        idx
                    }
                }
                newXf.setAttribute("fillId", fillId.toString())
                newXf.setAttribute("applyFill", "1")
            }

            // 3. Alignment / wrap overrides inside cloned <xf>.
            if (patch.hAlign != null || patch.vAlign != null || patch.wrap != null) {
                val al = XmlDom.firstChild(newXf, "alignment") ?: run {
                    val created = XmlDom.createElement(doc, ns, prefix, "alignment")
                    val before = XmlDom.firstChild(newXf, "protection") ?: XmlDom.firstChild(newXf, "extLst")
                    if (before != null) newXf.insertBefore(created, before) else newXf.appendChild(created)
                    created
                }
                patch.hAlign?.let { h ->
                    val v = when (h) {
                        CellHAlign.GENERAL -> null
                        CellHAlign.LEFT -> "left"
                        CellHAlign.CENTER -> "center"
                        CellHAlign.RIGHT -> "right"
                        CellHAlign.FILL -> "fill"
                        CellHAlign.JUSTIFY -> "justify"
                        CellHAlign.CENTER_CONTINUOUS -> "centerContinuous"
                    }
                    if (v == null) al.removeAttribute("horizontal") else al.setAttribute("horizontal", v)
                }
                patch.vAlign?.let { v ->
                    val s = when (v) {
                        VAlign.TOP -> "top"
                        VAlign.CENTER -> "center"
                        VAlign.BOTTOM -> "bottom"
                    }
                    al.setAttribute("vertical", s)
                }
                patch.wrap?.let { wrap ->
                    if (wrap) al.setAttribute("wrapText", "1") else al.removeAttribute("wrapText")
                }
                if (al.attributes.length == 0) {
                    newXf.removeChild(al)
                }
                newXf.setAttribute("applyAlignment", "1")
            }

            val xk = canonicalKey(newXf)
            val newXfId = xfIndexByKey[xk] ?: run {
                val idx = xfList.size
                cellXfsEl.appendChild(newXf)
                xfList.add(newXf)
                xfIndexByKey[xk] = idx
                idx
            }
            resolved[req] = newXfId
        }

        fontsEl.setAttribute("count", fontList.size.toString())
        fillsEl.setAttribute("count", fillList.size.toString())
        cellXfsEl.setAttribute("count", xfList.size.toString())

        return Result(XmlDom.serialize(doc), resolved)
    }

    private fun ensureSection(
        doc: Document,
        root: Element,
        ns: String,
        prefix: String?,
        name: String,
        afterNames: List<String>,
    ): Element {
        XmlDom.firstChild(root, name)?.let { return it }
        val created = XmlDom.createElement(doc, ns, prefix, name)
        val afterSet = afterNames.toSet()
        val before = XmlDom.childElements(root).firstOrNull { XmlDom.localNameOf(it) in afterSet }
        if (before != null) root.insertBefore(created, before) else root.appendChild(created)
        return created
    }

    private fun applyFontPatch(doc: Document, fontEl: Element, patch: CellStylePatch, ns: String, prefix: String?) {
        patch.bold?.let { bold ->
            XmlDom.removeChildren(fontEl, "b")
            if (bold) insertFontChild(fontEl, XmlDom.createElement(doc, ns, prefix, "b"))
        }
        patch.italic?.let { italic ->
            XmlDom.removeChildren(fontEl, "i")
            if (italic) insertFontChild(fontEl, XmlDom.createElement(doc, ns, prefix, "i"))
        }
        patch.underline?.let { u ->
            XmlDom.removeChildren(fontEl, "u")
            if (u) insertFontChild(fontEl, XmlDom.createElement(doc, ns, prefix, "u"))
        }
        patch.color?.let { argb ->
            XmlDom.removeChildren(fontEl, "color")
            if (argb != CellStylePatch.CLEAR_COLOR) {
                val cEl = XmlDom.createElement(doc, ns, prefix, "color")
                cEl.setAttribute("rgb", argbHex(argb))
                insertFontChild(fontEl, cEl)
            }
        }
    }

    private val FONT_ORDER = listOf("b", "i", "strike", "condense", "extend", "outline", "shadow", "u", "vertAlign", "sz", "color", "name", "family", "charset", "scheme")

    private fun insertFontChild(fontEl: Element, child: Element) {
        val rank = FONT_ORDER.indexOf(XmlDom.localNameOf(child)).let { if (it < 0) FONT_ORDER.size else it }
        val before = XmlDom.childElements(fontEl).firstOrNull {
            val r = FONT_ORDER.indexOf(XmlDom.localNameOf(it)).let { idx -> if (idx < 0) FONT_ORDER.size else idx }
            r > rank
        }
        if (before != null) fontEl.insertBefore(child, before) else fontEl.appendChild(child)
    }

    private fun createSolidFill(doc: Document, argb: Int, ns: String, prefix: String?): Element {
        val fill = XmlDom.createElement(doc, ns, prefix, "fill")
        val pf = XmlDom.createElement(doc, ns, prefix, "patternFill").apply { setAttribute("patternType", "solid") }
        pf.appendChild(XmlDom.createElement(doc, ns, prefix, "fgColor").apply { setAttribute("rgb", argbHex(argb)) })
        pf.appendChild(XmlDom.createElement(doc, ns, prefix, "bgColor").apply { setAttribute("indexed", "64") })
        fill.appendChild(pf)
        return fill
    }

    private fun argbHex(argb: Int): String {
        val full = argb or (0xFF shl 24)
        return String.format(Locale.US, "%08X", full)
    }

    /** Canonical signature for an element's local name, sorted attributes, and child elements. */
    private fun canonicalKey(el: Element): String {
        val sb = StringBuilder(96)
        appendCanonical(sb, el)
        return sb.toString()
    }

    private fun appendCanonical(sb: StringBuilder, el: Element) {
        sb.append('<').append(XmlDom.localNameOf(el))
        val attrs = el.attributes
        if (attrs.length > 0) {
            val list = ArrayList<Pair<String, String>>(attrs.length)
            for (i in 0 until attrs.length) {
                val a = attrs.item(i)
                val name = a.nodeName
                if (name.startsWith("xmlns")) continue
                list.add((a.localName ?: name) to a.nodeValue)
            }
            list.sortBy { it.first }
            for ((k, v) in list) sb.append(' ').append(k).append('=').append(v)
        }
        sb.append('>')
        for (c in XmlDom.childElements(el)) appendCanonical(sb, c)
        sb.append("</>")
    }
}
