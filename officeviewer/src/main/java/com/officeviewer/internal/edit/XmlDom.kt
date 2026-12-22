package com.officeviewer.internal.edit

import org.w3c.dom.Document
import org.w3c.dom.Element
import org.w3c.dom.Node
import java.io.ByteArrayInputStream
import java.io.ByteArrayOutputStream
import java.io.InputStream
import javax.xml.XMLConstants
import javax.xml.parsers.DocumentBuilderFactory
import javax.xml.transform.OutputKeys
import javax.xml.transform.TransformerFactory
import javax.xml.transform.dom.DOMSource
import javax.xml.transform.stream.StreamResult

/**
 * Namespace-aware W3C DOM parser and serializer for surgical OOXML patching.
 *
 * Preserves unknown elements, attributes, namespaces, and extension lists (`<extLst>`, `mc:AlternateContent`,
 * etc.) untouched while allowing targeted edits to specific nodes.
 */
internal object XmlDom {
    const val XML_NS = "http://www.w3.org/XML/1998/namespace"
    const val SSML_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    const val REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    const val PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
    const val CONTENT_TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

    fun parse(bytes: ByteArray): Document = ByteArrayInputStream(bytes).use { parse(it) }

    fun parse(input: InputStream): Document {
        val factory = DocumentBuilderFactory.newInstance().apply {
            isNamespaceAware = true
            isExpandEntityReferences = false
            // Android's DocumentBuilderFactory throws UnsupportedOperationException for any XInclude setting.
            runCatching { isXIncludeAware = false }
            runCatching { setFeature(XMLConstants.FEATURE_SECURE_PROCESSING, true) }
            runCatching { setFeature("http://apache.org/xml/features/disallow-doctype-decl", true) }
            runCatching { setFeature("http://xml.org/sax/features/external-general-entities", false) }
            runCatching { setFeature("http://xml.org/sax/features/external-parameter-entities", false) }
        }
        return factory.newDocumentBuilder().parse(input)
    }

    fun serialize(doc: Document): ByteArray {
        val tf = TransformerFactory.newInstance()
        val transformer = tf.newTransformer().apply {
            setOutputProperty(OutputKeys.ENCODING, "UTF-8")
            setOutputProperty(OutputKeys.METHOD, "xml")
            setOutputProperty(OutputKeys.OMIT_XML_DECLARATION, "no")
            setOutputProperty(OutputKeys.INDENT, "no")
        }
        val out = ByteArrayOutputStream(4096)
        transformer.transform(DOMSource(doc), StreamResult(out))
        return out.toByteArray()
    }

    fun localNameOf(node: Node): String = node.localName ?: node.nodeName.substringAfter(':')

    fun childElements(parent: Node): List<Element> {
        val out = ArrayList<Element>()
        var cur = parent.firstChild
        while (cur != null) {
            if (cur is Element) out.add(cur)
            cur = cur.nextSibling
        }
        return out
    }

    fun childElements(parent: Node, localName: String): List<Element> {
        val out = ArrayList<Element>()
        var cur = parent.firstChild
        while (cur != null) {
            if (cur is Element && localNameOf(cur) == localName) out.add(cur)
            cur = cur.nextSibling
        }
        return out
    }

    fun firstChild(parent: Node, localName: String): Element? {
        var cur = parent.firstChild
        while (cur != null) {
            if (cur is Element && localNameOf(cur) == localName) return cur
            cur = cur.nextSibling
        }
        return null
    }

    fun removeChildren(parent: Node, localName: String) {
        var cur = parent.firstChild
        while (cur != null) {
            val next = cur.nextSibling
            if (cur is Element && localNameOf(cur) == localName) parent.removeChild(cur)
            cur = next
        }
    }

    fun createElement(doc: Document, ns: String?, prefix: String?, localName: String): Element {
        val qName = if (prefix.isNullOrEmpty()) localName else "$prefix:$localName"
        return if (ns.isNullOrEmpty()) doc.createElement(localName) else doc.createElementNS(ns, qName)
    }

    fun setXmlSpacePreserve(el: Element) {
        el.setAttributeNS(XML_NS, "xml:space", "preserve")
    }
}
