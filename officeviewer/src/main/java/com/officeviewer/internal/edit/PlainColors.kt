package com.officeviewer.internal.edit

import com.officeviewer.internal.ColorResolver
import com.officeviewer.internal.Theme
import org.w3c.dom.Element

private const val A = "http://schemas.openxmlformats.org/drawingml/2006/main"

/** Puts the colors themselves in place of the names of [theme] colors among [elements], for a document with another theme. */
internal fun plainColors(elements: List<Element>, theme: Theme, names: Map<String, String> = ColorResolver.DEFAULT_MAP) {
    for (e in elements) {
        if (e.namespaceURI != A || e.localName != "schemeClr") continue
        val name = e.getAttribute("val")
        val color = theme.colors[names[name] ?: name] ?: continue
        val plain = e.ownerDocument.createElementNS(A, "a:srgbClr")
        plain.setAttribute("val", Integer.toHexString(color and 0xFFFFFF).padStart(6, '0').uppercase())
        while (e.firstChild != null) plain.appendChild(e.firstChild)
        e.parentNode.replaceChild(plain, e)
    }
}
