package com.officeviewer.internal.docx

import com.officeviewer.internal.docx.DocxTextPatcher.W_NS
import com.officeviewer.internal.edit.XmlDom
import org.w3c.dom.Element

/** Changes the style and list of whole paragraphs. The elements given are not changed: copies are returned. */
internal object DocxParagraphPatcher {

    /** [p] with paragraph style [style], or with the default one when null. */
    fun withStyle(p: Element, style: String?): Element = changed(p) { pPr ->
        XmlDom.removeChildren(pPr, "pStyle")
        XmlDom.removeChildren(pPr, "outlineLvl")
        if (style != null) set(pPr, "pStyle") { setVal(it, "val", style) }
    }

    /**
     * [p] with the font, size, colour and weight removed that all of its text has alike, so the style's
     * show; what only part of the text has is emphasis, and stays.
     */
    fun withoutUniformLook(p: Element): Element {
        val copy = p.cloneNode(true) as Element
        val runs = DocxTextPatcher.atoms(copy).orEmpty().filter { it.text }.mapNotNull { it.run }.distinct()
        val props = runs.map { XmlDom.firstChild(it, "rPr") }
        for (names in LOOKS) {
            val first = props.firstOrNull()?.let { XmlDom.firstChild(it, names[0]) } ?: continue
            if (!props.all { r -> r?.let { XmlDom.firstChild(it, names[0]) }?.isEqualNode(first) == true }) continue
            for (r in props) for (n in names) XmlDom.removeChildren(r!!, n)
        }
        for (r in props) if (r != null && XmlDom.childElements(r).isEmpty()) r.parentNode.removeChild(r)
        XmlDom.firstChild(copy, "pPr")?.let { pPr ->
            val mark = XmlDom.firstChild(pPr, "rPr") ?: return@let
            for (names in LOOKS) for (n in names) XmlDom.removeChildren(mark, n)
            if (XmlDom.childElements(mark).isEmpty()) pPr.removeChild(mark)
        }
        return copy
    }

    /** [p] at level [level] of list [numId], set in as the list says. */
    fun inList(p: Element, numId: Int, level: Int): Element = changed(p) { pPr ->
        clearIndent(pPr)
        numPr(pPr, numId, level)
    }

    /** [p] out of its list; [styled] when its style would put it back in one. */
    fun outOfList(p: Element, styled: Boolean): Element = changed(p) { pPr ->
        clearIndent(pPr)
        XmlDom.removeChildren(pPr, "numPr")
        if (styled) {
            // List 0 is no list; the indent the style has for its list goes with it.
            numPr(pPr, 0, null)
            val ind = XmlDom.firstChild(pPr, "ind") ?: set(pPr, "ind") {}
            setVal(ind, "left", "0")
            setVal(ind, "firstLine", "0")
        }
    }

    private fun numPr(pPr: Element, numId: Int, level: Int?) = set(pPr, "numPr") { e ->
        if (level != null) e.appendChild(DocxTextPatcher.create(pPr, "ilvl").also { setVal(it, "val", level.toString()) })
        e.appendChild(DocxTextPatcher.create(pPr, "numId").also { setVal(it, "val", numId.toString()) })
    }

    /** Removes the paragraph's own left and first-line indent, which would win over the list's. */
    private fun clearIndent(pPr: Element) {
        val ind = XmlDom.firstChild(pPr, "ind") ?: return
        for (a in INDENTS) ind.removeAttributeNS(W_NS, a)
        if ((0 until ind.attributes.length).none { !ind.attributes.item(it).nodeName.startsWith("xmlns") }) pPr.removeChild(ind)
    }

    private fun changed(p: Element, change: (Element) -> Unit): Element {
        val copy = p.cloneNode(true) as Element
        val pPr = XmlDom.firstChild(copy, "pPr") ?: DocxTextPatcher.create(copy, "pPr").also { copy.insertBefore(it, copy.firstChild) }
        change(pPr)
        if (XmlDom.childElements(pPr).isEmpty()) copy.removeChild(pPr)
        return copy
    }

    /** Puts property [name] in [pPr], in place of the one there, where the schema wants it. */
    private fun set(pPr: Element, name: String, fill: (Element) -> Unit): Element {
        XmlDom.removeChildren(pPr, name)
        val e = DocxTextPatcher.create(pPr, name)
        fill(e)
        val rank = ORDER.indexOf(name)
        pPr.insertBefore(e, XmlDom.childElements(pPr).firstOrNull { c -> ORDER.indexOf(XmlDom.localNameOf(c)).let { it < 0 || it > rank } })
        return e
    }

    private fun setVal(e: Element, name: String, value: String) =
        e.setAttributeNS(W_NS, "${e.prefix?.takeIf { it.isNotEmpty() } ?: "w"}:$name", value)

    private val LOOKS = listOf(listOf("rFonts"), listOf("b", "bCs"), listOf("color"), listOf("sz", "szCs"))

    private val INDENTS = listOf(
        "left", "start", "hanging", "firstLine", "leftChars", "startChars", "hangingChars", "firstLineChars",
    )

    /** The children of CT_PPr up to the last one set here, in the order of the schema; all others follow. */
    private val ORDER = listOf(
        "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr", "suppressLineNumbers",
        "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct", "topLinePunct",
        "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind",
    )
}
