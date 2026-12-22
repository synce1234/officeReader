package com.officeviewer.internal.pptx

import com.officeviewer.internal.edit.XmlDom
import com.officeviewer.model.Transform
import org.w3c.dom.Element
import kotlin.math.roundToLong

/** A box in EMU: offset and extent, as `a:off` and `a:ext` hold them. */
internal data class EmuFrame(val x: Long, val y: Long, val cx: Long, val cy: Long)

/**
 * Reads and writes the position and size of an item of a slide's shape tree: `a:xfrm` of a shape,
 * picture or connector (in `p:spPr`), of a group (in `p:grpSpPr`), or `p:xfrm` of a graphic frame.
 * Only `a:off` and `a:ext` change; rotation, flips and a group's child space stay as they are, so
 * a group's children follow it.
 */
internal object PptxFramePatcher {

    /** The transform element of [item], or null when it has none (a placeholder taking its place from the layout). */
    fun xfrmOf(item: Element): Element? = when (XmlDom.localNameOf(item)) {
        "sp", "pic", "cxnSp" -> XmlDom.firstChild(item, "spPr")?.let { XmlDom.firstChild(it, "xfrm") }
        "grpSp" -> XmlDom.firstChild(item, "grpSpPr")?.let { XmlDom.firstChild(it, "xfrm") }
        "graphicFrame" -> XmlDom.firstChild(item, "xfrm")
        else -> null
    }

    /** Whether [item] is a kind of element that has a position on the slide. */
    fun movable(item: Element): Boolean = XmlDom.localNameOf(item) in MOVABLE

    /** The frame [xfrm] gives, with its rotation and flips; null when it has no offset or extent. */
    fun frameOf(xfrm: Element): Transform? {
        val off = XmlDom.firstChild(xfrm, "off") ?: return null
        val ext = XmlDom.firstChild(xfrm, "ext") ?: return null
        return Transform(
            x = off.getAttribute("x").toFloatOrNull() ?: 0f,
            y = off.getAttribute("y").toFloatOrNull() ?: 0f,
            w = ext.getAttribute("cx").toFloatOrNull() ?: 0f,
            h = ext.getAttribute("cy").toFloatOrNull() ?: 0f,
            rotation = (xfrm.getAttribute("rot").toFloatOrNull() ?: 0f) / 60000f,
            flipH = xfrm.getAttribute("flipH").let { it == "1" || it == "true" },
            flipV = xfrm.getAttribute("flipV").let { it == "1" || it == "true" },
        )
    }

    /**
     * Gives [item] the frame [frame]. An item with no transform of its own gets one, with the
     * rotation and flips of [inherited] (what it showed before); a group with no child space gets
     * its old box as child space first, so its children scale with it.
     */
    fun setFrame(item: Element, frame: EmuFrame, inherited: Transform?) {
        val doc = item.ownerDocument
        val a = PptxTextPatcher.prefixOf(doc, PptxTextPatcher.A_NS, "a")
        val xfrm = xfrmOf(item) ?: createXfrm(item, a, inherited)
        val off = XmlDom.firstChild(xfrm, "off")
        val ext = XmlDom.firstChild(xfrm, "ext")
        if (XmlDom.localNameOf(item) == "grpSp" && XmlDom.firstChild(xfrm, "chOff") == null && off != null && ext != null) {
            xfrm.appendChild(doc.createElementNS(PptxTextPatcher.A_NS, "$a:chOff").also {
                it.setAttribute("x", off.getAttribute("x").ifEmpty { "0" })
                it.setAttribute("y", off.getAttribute("y").ifEmpty { "0" })
            })
            xfrm.appendChild(doc.createElementNS(PptxTextPatcher.A_NS, "$a:chExt").also {
                it.setAttribute("cx", ext.getAttribute("cx").ifEmpty { "0" })
                it.setAttribute("cy", ext.getAttribute("cy").ifEmpty { "0" })
            })
        }
        val offEl = off ?: doc.createElementNS(PptxTextPatcher.A_NS, "$a:off").also { xfrm.insertBefore(it, xfrm.firstChild) }
        val extEl = ext ?: doc.createElementNS(PptxTextPatcher.A_NS, "$a:ext").also { xfrm.insertBefore(it, offEl.nextSibling) }
        offEl.setAttribute("x", frame.x.toString())
        offEl.setAttribute("y", frame.y.toString())
        extEl.setAttribute("cx", frame.cx.coerceAtLeast(0).toString())
        extEl.setAttribute("cy", frame.cy.coerceAtLeast(0).toString())
    }

    /** Makes the transform of an item that has none, where its schema puts it. */
    private fun createXfrm(item: Element, a: String, inherited: Transform?): Element {
        val doc = item.ownerDocument
        val name = XmlDom.localNameOf(item)
        if (name == "graphicFrame") {
            // CT_GraphicalObjectFrame: nvGraphicFramePr, xfrm, graphic.
            val xfrm = doc.createElementNS(item.namespaceURI ?: PptxTextPatcher.P_NS, qualified(item, "xfrm"))
            val nv = XmlDom.childElements(item).firstOrNull { XmlDom.localNameOf(it).startsWith("nv") }
            item.insertBefore(xfrm, nv?.nextSibling ?: item.firstChild)
            return xfrm
        }
        val propsName = if (name == "grpSp") "grpSpPr" else "spPr"
        val props = XmlDom.firstChild(item, propsName) ?: doc.createElementNS(item.namespaceURI ?: PptxTextPatcher.P_NS, qualified(item, propsName)).also {
            val nv = XmlDom.childElements(item).firstOrNull { c -> XmlDom.localNameOf(c).startsWith("nv") }
            item.insertBefore(it, nv?.nextSibling ?: item.firstChild)
        }
        // CT_ShapeProperties and CT_GroupShapeProperties both start with xfrm.
        val xfrm = doc.createElementNS(PptxTextPatcher.A_NS, "$a:xfrm")
        props.insertBefore(xfrm, props.firstChild)
        if (inherited != null) {
            if (inherited.rotation != 0f) xfrm.setAttribute("rot", (inherited.rotation * 60000f).roundToLong().toString())
            if (inherited.flipH) xfrm.setAttribute("flipH", "1")
            if (inherited.flipV) xfrm.setAttribute("flipV", "1")
        }
        return xfrm
    }

    private fun qualified(owner: Element, local: String): String =
        owner.prefix?.takeIf { it.isNotEmpty() }?.let { "$it:$local" } ?: local

    private val MOVABLE = setOf("sp", "pic", "cxnSp", "grpSp", "graphicFrame")
}
