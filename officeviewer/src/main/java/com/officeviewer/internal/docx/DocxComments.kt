package com.officeviewer.internal.docx

import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.docx.DocxTextPatcher.W_NS
import com.officeviewer.internal.edit.OpcPatcher
import com.officeviewer.internal.edit.XmlDom
import org.w3c.dom.Document
import org.w3c.dom.Element

/**
 * One change to the comment parts of a DOCX package: `comments.xml` holds the comments, and
 * `commentsExtended.xml` (Word 2013 and later) which are resolved and which are replies, naming a comment
 * by the `w14:paraId` of its last paragraph. Parts are read from [pkg] as it now is, overlay included, and
 * [result] gives those that changed. The marks in the text are not handled here.
 */
internal class DocxComments(private val pkg: OpcPackage, private val main: String) {
    private val docs = LinkedHashMap<String, Document>()
    private val changed = LinkedHashSet<String>()

    /** The parts changed, by name. */
    fun result(): Map<String, ByteArray> = changed.associateWith { XmlDom.serialize(docs.getValue(it)) }

    private fun doc(part: String?): Document? {
        part ?: return null
        docs[part]?.let { return it }
        return pkg.bytes(part)?.let { XmlDom.parse(it) }?.also { docs[part] = it }
    }

    private val commentsPart: String? = pkg.relByType(main, "/comments")
    private var extendedPart: String? = pkg.relByType(main, "/commentsExtended")

    private fun comments(): List<Element> = doc(commentsPart)?.let { XmlDom.childElements(it.documentElement, "comment") }.orEmpty()

    private fun comment(id: String): Element? = comments().firstOrNull { idOf(it) == id }

    private fun idOf(comment: Element): String = comment.getAttributeNS(W_NS, "id")

    /** Ids of all comments. */
    fun ids(): List<String> = comments().map { idOf(it) }

    // ------------------------------------------------------------------ text

    /** Text of a comment as its editor shows it, or null when there is no such comment. */
    fun text(id: String): String? = comment(id)?.let { c -> paragraphs(c).joinToString("\n") { shown(it) } }

    private fun paragraphs(comment: Element) = XmlDom.childElements(comment, "p")

    private fun shown(p: Element): String = DocxTextPatcher.textOf(p).orEmpty().filter { it != DocxTextPatcher.OBJECT }

    /** Replaces the text of a comment, keeping the formatting of what is not changed. */
    fun setText(id: String, text: String): Boolean {
        val c = comment(id) ?: return false
        val new = DocxTextPatcher.normalize(text)
        if (new == text(id)) return false
        val old = paragraphs(c)
        val lines = new.split('\n')
        val linked = old.lastOrNull()?.let { paraId(it) }
        val out = ArrayList<Element>()
        var next = 0
        for ((i, p) in old.withIndex()) {
            if (next >= lines.size) break
            val take = if (i == old.size - 1) lines.size - next else shown(p).count { it == '\n' } + 1
            val part = lines.subList(next, minOf(lines.size, next + take)).joinToString("\n")
            next += take
            val now = DocxTextPatcher.setText(p, part)
            out.addAll(if (now.isNullOrEmpty()) listOf(p.cloneNode(true) as Element) else now)
        }
        if (out.isEmpty()) out.addAll(newParagraphs(c, new, mark = false))
        for (p in old) c.removeChild(p)
        // The last paragraph's id is what commentsExtended.xml knows the comment by.
        for (p in out) {
            if (p !== out.last() && linked != null && paraId(p) == linked) setParaId(p, null)
            c.appendChild(p)
        }
        if (linked != null) setParaId(out.last(), linked)
        changed.add(commentsPart!!)
        return true
    }

    /** Adds a comment with a new [id]. */
    fun add(id: String, text: String, author: String, date: String) {
        val part = commentsPart ?: create("comments", COMMENTS_REL, COMMENTS_TYPE, """<w:comments xmlns:w="$W_NS"/>""")
        val root = doc(part)!!.documentElement
        val w = prefix(root, W_NS, "w")
        val c = root.ownerDocument.createElementNS(W_NS, "$w:comment")
        c.setAttributeNS(W_NS, "$w:id", id)
        c.setAttributeNS(W_NS, "$w:author", DocxTextPatcher.normalize(author))
        c.setAttributeNS(W_NS, "$w:date", date)
        val initials = author.split(' ').filter { it.isNotBlank() }.joinToString("") { it.substring(0, it.offsetByCodePoints(0, 1)) }.uppercase()
        if (initials.isNotEmpty()) c.setAttributeNS(W_NS, "$w:initials", DocxTextPatcher.normalize(initials).take(9))
        for (p in newParagraphs(c, DocxTextPatcher.normalize(text), mark = true)) c.appendChild(p)
        root.appendChild(c)
        changed.add(part)
    }

    private fun newParagraphs(comment: Element, text: String, mark: Boolean): List<Element> {
        fun el(local: String) = DocxTextPatcher.create(comment, local)
        val w = comment.prefix ?: "w"
        val textStyle = style("annotation text")
        return text.split('\n').mapIndexed { i, line ->
            val p = el("p")
            if (textStyle != null) {
                p.appendChild(el("pPr")).appendChild(el("pStyle").also { it.setAttributeNS(W_NS, "$w:val", textStyle) })
            }
            // The text patcher writes tabs as they should be.
            val out = DocxTextPatcher.setText(p, line)?.firstOrNull() ?: p
            if (mark && i == 0) {
                val r = el("r")
                style("annotation reference")?.let { s ->
                    r.appendChild(el("rPr")).appendChild(el("rStyle").also { it.setAttributeNS(W_NS, "$w:val", s) })
                }
                r.appendChild(el("annotationRef"))
                out.insertBefore(r, XmlDom.childElements(out).firstOrNull { XmlDom.localNameOf(it) != "pPr" })
            }
            out
        }
    }

    /** Id of the style with built-in name [name]; ids differ between languages of Word. */
    fun style(name: String): String? = pkg.xml(pkg.relByType(main, "/styles"))?.children("style")
        ?.firstOrNull { it.child("name")?.attr("val").equals(name, ignoreCase = true) }?.attr("styleId")

    // ------------------------------------------------------------------ threads and their state

    private fun extended(): List<Element> = doc(extendedPart)?.let { XmlDom.childElements(it.documentElement, "commentEx") }.orEmpty()

    /** The `w15:paraId` a comment is known by, if it has one. */
    private fun link(comment: Element): String? = paragraphs(comment).lastOrNull()?.let { paraId(it) }

    /** Comment [id] with its replies, or, for a reply, with the rest of its thread when [whole]. */
    fun thread(id: String, whole: Boolean): Set<String> {
        val own = comment(id)?.let { link(it) } ?: return setOf(id)
        val parents = HashMap<String, String>()
        for (e in extended()) {
            val parent = attribute(e, "paraIdParent")
            if (parent.isNotEmpty()) parents[attribute(e, "paraId").uppercase()] = parent.uppercase()
        }
        fun chain(link: String): List<String> {
            val out = arrayListOf(link.uppercase())
            while (true) out.add(parents[out.last()]?.takeIf { it !in out } ?: return out)
        }
        val top = if (whole) chain(own).last() else own.uppercase()
        return comments().filter { c -> link(c)?.let { top in chain(it) } == true }.mapTo(linkedSetOf(id)) { idOf(it) }
    }

    /** Marks the thread of comment [id] resolved or open. */
    fun setResolved(id: String, resolved: Boolean): Boolean {
        if (comment(id) == null || (!resolved && extendedPart == null)) return false
        var any = false
        for (member in thread(id, whole = true)) {
            val c = comment(member) ?: continue
            val link = link(c) ?: newLink(c)
            val part = extendedPart
                ?: create("commentsExtended", EXTENDED_REL, EXTENDED_TYPE, """<w15:commentsEx xmlns:w15="$W15_NS"/>""").also { extendedPart = it }
            val root = doc(part)!!.documentElement
            val w15 = prefix(root, W15_NS, "w15")
            val value = if (resolved) "1" else "0"
            val e = XmlDom.childElements(root, "commentEx").firstOrNull { attribute(it, "paraId").equals(link, true) }
                ?: root.ownerDocument.createElementNS(W15_NS, "$w15:commentEx").also {
                    it.setAttributeNS(W15_NS, "$w15:paraId", link)
                    root.appendChild(it)
                }
            if (attribute(e, "done") == value) continue
            e.setAttributeNS(W15_NS, "$w15:done", value)
            changed.add(part)
            any = true
        }
        return any
    }

    /** Gives the last paragraph of [comment] a new `w14:paraId`. */
    private fun newLink(comment: Element): String {
        val used = HashSet<String>()
        for (part in listOf(main, commentsPart)) {
            for (e in pkg.xml(part)?.descendants("p").orEmpty()) e.attr("paraId")?.let { used.add(it.uppercase()) }
        }
        for (c in comments()) for (p in paragraphs(c)) paraId(p)?.let { used.add(it.uppercase()) }
        // Ids are below 0x80000000.
        val id = generateSequence { "%08X".format(java.util.Locale.ROOT, kotlin.random.Random.nextInt(1, Int.MAX_VALUE)) }.first { it !in used }
        val p = paragraphs(comment).lastOrNull() ?: comment.appendChild(DocxTextPatcher.create(comment, "p")) as Element
        setParaId(p, id)
        changed.add(commentsPart!!)
        return id
    }

    /** Removes comments [ids] from every comment part. */
    fun remove(ids: Set<String>) {
        val links = HashSet<String>()
        for (c in comments()) {
            if (idOf(c) !in ids) continue
            link(c)?.let { links.add(it.uppercase()) }
            c.parentNode.removeChild(c)
            changed.add(commentsPart!!)
        }
        if (links.isEmpty()) return
        val durable = HashSet<String>()
        fun drop(part: String?, key: String, values: Set<String>) {
            for (e in doc(part)?.let { XmlDom.childElements(it.documentElement) }.orEmpty()) {
                if (attribute(e, key).uppercase() !in values) continue
                attribute(e, "durableId").takeIf { it.isNotEmpty() }?.let { durable.add(it.uppercase()) }
                e.parentNode.removeChild(e)
                changed.add(part!!)
            }
        }
        drop(extendedPart, "paraId", links)
        drop(pkg.relByType(main, "/commentsIds"), "paraId", links)
        if (durable.isNotEmpty()) drop(pkg.relByType(main, "/commentsExtensible"), "durableId", durable)
    }

    // ------------------------------------------------------------------ parts and attributes

    /** Adds a part named like [name] beside the main one; returns its path. */
    private fun create(name: String, relType: String, contentType: String, xml: String): String {
        val dir = main.substringBeforeLast('/', "").let { if (it.isEmpty()) "" else "$it/" }
        val part = generateSequence(0) { it + 1 }.map { "$dir$name${if (it == 0) "" else it}.xml" }.first { !pkg.has(it) }
        docs[part] = XmlDom.parse("""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>$xml""".toByteArray())
        changed.add(part)
        val relsPart = OpcPatcher.relsPathFor(main)
        val rels = doc(relsPart) ?: OpcPatcher.emptyRelationships().also { docs[relsPart] = it }
        OpcPatcher.addRelationship(rels, main, relType, part)
        changed.add(relsPart)
        doc(OpcPatcher.CONTENT_TYPES)?.let {
            if (OpcPatcher.addContentTypeOverride(it, part, contentType)) changed.add(OpcPatcher.CONTENT_TYPES)
        }
        return part
    }

    /** Attribute by local name: Word's extension parts differ in the namespace of theirs. */
    private fun attribute(e: Element, local: String): String {
        val attrs = e.attributes
        for (i in 0 until attrs.length) if (XmlDom.localNameOf(attrs.item(i)) == local) return attrs.item(i).nodeValue.orEmpty()
        return ""
    }

    private fun paraId(p: Element): String? = p.getAttributeNS(W14_NS, "paraId")?.takeIf { it.isNotEmpty() }

    private fun setParaId(p: Element, id: String?) {
        if (id == null) {
            p.removeAttributeNS(W14_NS, "paraId")
            return
        }
        val root = p.ownerDocument.documentElement
        val w14 = prefix(root, W14_NS, "w14")
        // Word 2007 does not know w14 and must be told that it may skip it.
        val ignorable = root.getAttributeNS(MC_NS, "Ignorable").split(' ').filter { it.isNotEmpty() }
        if (w14 !in ignorable) root.setAttributeNS(MC_NS, "${prefix(root, MC_NS, "mc")}:Ignorable", (ignorable + w14).joinToString(" "))
        p.setAttributeNS(W14_NS, "$w14:paraId", id)
    }

    /** The prefix of namespace [ns] on [root], declared as [preferred] when it has none. */
    private fun prefix(root: Element, ns: String, preferred: String): String {
        val attrs = root.attributes
        for (i in 0 until attrs.length) {
            val a = attrs.item(i)
            if (a.nodeName.startsWith("xmlns:") && a.nodeValue == ns) return a.nodeName.substring(6)
        }
        val name = generateSequence(0) { it + 1 }.map { if (it == 0) preferred else "$preferred$it" }.first { !root.hasAttribute("xmlns:$it") }
        root.setAttributeNS("http://www.w3.org/2000/xmlns/", "xmlns:$name", ns)
        return name
    }

    companion object {
        const val W14_NS = "http://schemas.microsoft.com/office/word/2010/wordml"
        const val W15_NS = "http://schemas.microsoft.com/office/word/2012/wordml"
        private const val MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
        private const val COMMENTS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
        private const val COMMENTS_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
        private const val EXTENDED_REL = "http://schemas.microsoft.com/office/2011/relationships/commentsExtended"
        private const val EXTENDED_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"
    }
}
