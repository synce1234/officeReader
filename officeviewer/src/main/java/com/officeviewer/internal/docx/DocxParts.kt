package com.officeviewer.internal.docx

import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.edit.OpcPatcher
import com.officeviewer.internal.edit.XmlDom
import org.w3c.dom.Document
import org.w3c.dom.Element

/**
 * One change to parts of a DOCX package beside the main one ([main]). Parts are read from [pkg] as it now
 * is, overlay included; nothing is written to it, and [result] gives the parts that changed.
 */
internal abstract class DocxParts(protected val pkg: OpcPackage, protected val main: String) {
    private val docs = LinkedHashMap<String, Document>()
    private val changed = LinkedHashSet<String>()
    private val files = LinkedHashMap<String, ByteArray>()

    /** The parts changed, by name. */
    fun result(): Map<String, ByteArray> = changed.associateWith { XmlDom.serialize(docs.getValue(it)) } + files

    protected fun doc(part: String?): Document? {
        part ?: return null
        docs[part]?.let { return it }
        return pkg.bytes(part)?.let { XmlDom.parse(it) }?.also { docs[part] = it }
    }

    protected fun changed(part: String) {
        changed.add(part)
    }

    /** Adds a part named like [name] beside the main one; returns its path. */
    protected fun create(name: String, relType: String, contentType: String, xml: String): String {
        val dir = main.substringBeforeLast('/', "").let { if (it.isEmpty()) "" else "$it/" }
        val part = generateSequence(0) { it + 1 }.map { "$dir$name${if (it == 0) "" else it}.xml" }.first { !pkg.has(it) }
        docs[part] = XmlDom.parse("""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>$xml""".toByteArray())
        changed.add(part)
        relate(relType, part)
        contentTypes { OpcPatcher.addContentTypeOverride(it, part, contentType) }
        return part
    }

    /** Adds the file [part], which is not XML. */
    protected fun put(part: String, bytes: ByteArray) {
        files[part] = bytes
    }

    /** Adds a relationship from the main part to [part]; returns its id. */
    protected fun relate(relType: String, part: String): String {
        val relsPart = OpcPatcher.relsPathFor(main)
        val rels = doc(relsPart) ?: OpcPatcher.emptyRelationships().also { docs[relsPart] = it }
        changed.add(relsPart)
        return OpcPatcher.addRelationship(rels, main, relType, part)
    }

    /** Lets [change] change the content types, and say whether it did. */
    protected fun contentTypes(change: (Document) -> Boolean) {
        doc(OpcPatcher.CONTENT_TYPES)?.let { if (change(it)) changed.add(OpcPatcher.CONTENT_TYPES) }
    }

    /** The prefix of namespace [ns] on [root], declared as [preferred] when it has none. */
    protected fun prefix(root: Element, ns: String, preferred: String): String {
        val attrs = root.attributes
        for (i in 0 until attrs.length) {
            val a = attrs.item(i)
            if (a.nodeName.startsWith("xmlns:") && a.nodeValue == ns) return a.nodeName.substring(6)
        }
        val name = generateSequence(0) { it + 1 }.map { if (it == 0) preferred else "$preferred$it" }.first { !root.hasAttribute("xmlns:$it") }
        root.setAttributeNS("http://www.w3.org/2000/xmlns/", "xmlns:$name", ns)
        return name
    }

    /** The elements [xml] holds, made for [root]'s document; `w:` in it is the main namespace. */
    protected fun elements(root: Element, xml: String): List<Element> {
        val made = XmlDom.parse("""<w:x xmlns:w="${DocxTextPatcher.W_NS}">$xml</w:x>""".toByteArray())
        return XmlDom.childElements(made.documentElement).map { root.ownerDocument.importNode(it, true) as Element }
    }
}
