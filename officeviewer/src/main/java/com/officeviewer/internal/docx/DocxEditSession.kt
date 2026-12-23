package com.officeviewer.internal.docx

import com.officeviewer.OfficeReadException
import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.edit.EditCommand
import com.officeviewer.internal.edit.OpcPatcher
import com.officeviewer.internal.edit.WordEdit
import com.officeviewer.internal.edit.WordEditSession
import com.officeviewer.internal.edit.XmlDom
import com.officeviewer.internal.xml.XElement
import com.officeviewer.internal.xml.Xml
import com.officeviewer.model.ImageData
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.WordDocument
import org.w3c.dom.Document
import org.w3c.dom.Element
import org.w3c.dom.Node
import java.io.File
import java.util.IdentityHashMap

/**
 * Surgical DOCX editing session backed by an immutable baseline copy ([workingFile]) of the source.
 *
 * The main part is kept as a DOM. Each change puts new paragraphs in place of a stretch of siblings;
 * undoing puts the very same old nodes back. After each change the document is read again from the
 * DOM, so the viewer shows what will be saved. On save only the main part is written; every other
 * part, and every paragraph not edited, stays as it was.
 *
 * Paragraphs of the body, its tables and its unlocked content controls can be edited; headers, notes,
 * text boxes and the inside of fields that span paragraphs (a table of contents) cannot.
 */
internal class DocxEditSession(private val workingFile: File) : WordEditSession {

    override val format: OfficeFormat = OfficeFormat.DOCX

    override val suggestedMimeType: String = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

    private val pkg = OpcPackage(workingFile)
    private val main: String
    private val dom: Document
    private val images = HashMap<String, ImageData?>()

    /** Paragraph ids: of each element, also those replaced (for undo), and the element that now has each id. */
    private val idOf = IdentityHashMap<Element, Int>()
    private val current = HashMap<Int, Element>()
    private var nextId = 0

    /** Paragraphs a field that spans paragraphs runs through. */
    private val inField = HashSet<Int>()

    /** What the reader is given for a paragraph, kept as long as the paragraph is not changed. */
    private class Converted(val xml: XElement, val fieldBegins: Int, val fieldEnds: Int)

    private val converted = IdentityHashMap<Element, Converted>()

    /** Names the DOM's present state; 0 is the file as it was opened. */
    private var state = 0
    private var states = 0

    override var document: WordDocument
        private set

    override var lastTouched: Int? = null
        private set

    init {
        try {
            main = pkg.mainPart() ?: throw OfficeReadException("Missing document part")
            dom = XmlDom.parse(pkg.originalBytes(main) ?: throw OfficeReadException("Missing $main"))
            document = read()
        } catch (e: Throwable) {
            pkg.close()
            throw e
        }
    }

    // ------------------------------------------------------------------ editing

    @Synchronized
    override fun paragraphText(id: Int): String? = editable(id)?.let { DocxTextPatcher.textOf(it) }

    private fun editable(id: Int): Element? = current[id]?.takeIf { id !in inField }

    @Synchronized
    override fun setParagraphText(id: Int, text: String): WordEdit? {
        val p = editable(id) ?: return null
        val now = DocxTextPatcher.setText(p, text)
        if (now.isNullOrEmpty()) return null
        idOf[now[0]] = id
        return replace(listOf(p), now, now)
    }

    @Synchronized
    override fun mergeWithPrevious(id: Int): WordEdit? {
        val p = editable(id) ?: return null
        // Only marks such as a bookmark's ends may stand between the two.
        val between = ArrayList<Element>()
        var prev = previous(p)
        while (prev != null && XmlDom.localNameOf(prev).let { it in DocxTextPatcher.RANGE_ENDS || it == "proofErr" }) {
            between.add(0, prev)
            prev = previous(prev)
        }
        if (prev == null) return null
        val prevId = idOf[prev]?.takeIf { editable(it) === prev } ?: return null
        val caret = DocxTextPatcher.textOf(prev)?.length ?: return null
        if (DocxTextPatcher.textOf(p) == null) return null
        // A section ends with the paragraph before: joining would move this text into it, so only an empty one goes.
        if (DocxTextPatcher.sectionOf(prev) != null && (DocxTextPatcher.sectionOf(p) != null || !DocxTextPatcher.isEmpty(p))) return null
        val joined = if (DocxTextPatcher.sectionOf(prev) != null) {
            DocxTextPatcher.withSection(DocxTextPatcher.join(prev, between, p), DocxTextPatcher.sectionOf(prev)!!)
        } else {
            DocxTextPatcher.join(prev, between, p)
        }
        idOf[joined] = prevId
        return replace(siblings(prev, p), listOf(joined), listOf(joined), caret)
    }

    @Synchronized
    override fun deleteParagraph(id: Int): WordEdit? {
        val p = editable(id) ?: return null
        if (DocxTextPatcher.textOf(p) == null) return null
        val prev = block(p) { previous(it) }
        val next = block(p) { next(it) }
        fun isParagraph(e: Element?) = e != null && XmlDom.localNameOf(e) == "p"
        val section = DocxTextPatcher.sectionOf(p)
        val ranges = DocxTextPatcher.openRanges(p)

        if (section != null && prev != null && isParagraph(prev) && DocxTextPatcher.sectionOf(prev) == null) {
            val ends = DocxTextPatcher.withSection(prev, section)
            idOf[prev]?.let { idOf[ends] = it }
            val old = siblings(prev, p)
            val kept = old.subList(1, old.size - 1).map { it.cloneNode(true) }
            return replace(old, listOf(ends) + kept + ranges, listOf(ends), end(ends))
        }
        // A cell and the body need a paragraph, and one keeps two tables apart.
        if (section != null || (!isParagraph(prev) && !isParagraph(next))) {
            if (DocxTextPatcher.isEmpty(p)) return null
            val empty = DocxTextPatcher.emptied(p)
            idOf[empty] = id
            return replace(listOf(p), listOf(empty) + ranges, listOf(empty))
        }
        val target = if (isParagraph(prev)) prev!! else next!!
        return replace(listOf(p), ranges, listOf(target), if (target === prev) end(target) else 0)
    }

    private fun end(p: Element) = DocxTextPatcher.textOf(p)?.length ?: 0

    private fun previous(n: Node): Element? {
        var c = n.previousSibling
        while (c != null && c !is Element) c = c.previousSibling
        return c as Element?
    }

    private fun next(n: Node): Element? {
        var c = n.nextSibling
        while (c != null && c !is Element) c = c.nextSibling
        return c as Element?
    }

    /** The nearest sibling of [p], going by [step], that is content: not a mark, properties or the section. */
    private fun block(p: Element, step: (Element) -> Element?): Element? {
        var e = step(p)
        while (e != null && XmlDom.localNameOf(e).let { it != "p" && it != "tbl" && it != "sdt" && it != "customXml" && it != "ins" && it != "altChunk" }) e = step(e)
        return e
    }

    /** [first] to [last], with all between them. */
    private fun siblings(first: Node, last: Node): List<Node> {
        val out = arrayListOf(first)
        while (out.last() !== last) out.add(out.last().nextSibling)
        return out
    }

    /** Puts [new] in the place of the adjoining siblings [old]; [shown] are the paragraphs to tell of. */
    private fun replace(old: List<Node>, new: List<Node>, shown: List<Element>, caret: Int = 0): WordEdit {
        val parent = old[0].parentNode
        // Undo and redo run in order, so the tree around is then as it is now, and this node still follows.
        val anchor: Node? = old.last().nextSibling
        val from = state
        val to = ++states
        fun swap(out: List<Node>, into: List<Node>, newState: Int) {
            for (n in out) {
                parent.removeChild(n)
                idOf[n]?.let { current.remove(it) }
            }
            for (n in into) {
                parent.insertBefore(n, anchor)
                if (n is Element) idOf[n]?.let { current[it] = n }
            }
            state = newState
            document = read()
            lastTouched = into.firstNotNullOfOrNull { idOf[it] }
        }
        swap(old, new, to)
        return WordEdit(
            object : EditCommand {
                override fun undo() = synchronized(this@DocxEditSession) { swap(new, old, from) }
                override fun redo() = synchronized(this@DocxEditSession) { swap(old, new, to) }
            },
            shown.mapNotNull { idOf[it] },
            caret,
        )
    }

    // ------------------------------------------------------------------ reading the DOM

    private fun read(): WordDocument {
        inField.clear()
        fieldDepth = 0
        val root = dom.documentElement
        val x = shell(root)
        for (c in XmlDom.childElements(root)) {
            if (XmlDom.localNameOf(c) == "body") x.children.add(blocks(c)) else x.children.addAll(plain(c))
        }
        return DocxParser(pkg, main, images).parse(x)
    }

    /** Fields open where [blocks] has got to. */
    private var fieldDepth = 0

    /** Converts a container of blocks, naming the paragraphs that can be edited. */
    private fun blocks(parent: Element): XElement {
        val out = shell(parent)
        for (c in XmlDom.childElements(parent)) {
            when (XmlDom.localNameOf(c)) {
                "p" -> out.children.add(paragraph(c))
                "tbl", "tr", "tc", "sdtContent", "customXml", "ins", "moveTo" -> out.children.add(blocks(c))
                "sdt" -> if (DocxTextPatcher.isLocked(c)) out.children.addAll(other(c)) else out.children.add(blocks(c))
                else -> out.children.addAll(other(c))
            }
        }
        return out
    }

    private fun other(e: Element): List<XElement> {
        val c = converted.getOrPut(e) { convert(e) }
        fieldDepth = (fieldDepth + c.fieldBegins - c.fieldEnds).coerceAtLeast(0)
        // An mc:AlternateContent stands for the children of one of its branches.
        return if (XmlDom.localNameOf(e) == "AlternateContent") c.xml.children else listOf(c.xml)
    }

    private fun paragraph(p: Element): XElement {
        val id = idOf.getOrPut(p) { nextId++ }
        current[id] = p
        val c = converted.getOrPut(p) { convert(p).also { it.xml.editId = id } }
        val open = fieldDepth > 0
        fieldDepth = (fieldDepth + c.fieldBegins - c.fieldEnds).coerceAtLeast(0)
        if (open || fieldDepth > 0) inField.add(id)
        return c.xml
    }

    private fun convert(e: Element): Converted {
        val xml = if (XmlDom.localNameOf(e) == "AlternateContent") {
            shell(e).also { it.children.addAll(plain(e)) }
        } else {
            plain(e).single()
        }
        var begins = 0
        var ends = 0
        for (f in xml.descendants("fldChar")) when (f.attr("fldCharType")) {
            "begin" -> begins++
            "end" -> ends++
        }
        return Converted(xml, begins, ends)
    }

    /** [e] as [Xml.parse] reads it. */
    private fun plain(e: Element): List<XElement> {
        val out = shell(e)
        val children = XmlDom.childElements(e)
        for (c in children) out.children.addAll(plain(c))
        if (children.isEmpty()) out.text = e.textContent.orEmpty()
        return if (out.name == "AlternateContent") Xml.resolveAlternate(out) else listOf(out)
    }

    /** [e] with its attributes, without its content. */
    private fun shell(e: Element): XElement {
        val out = XElement(e.namespaceURI ?: "", XmlDom.localNameOf(e))
        val attrs = e.attributes
        val list = (0 until attrs.length).map { attrs.item(it) }.filter { it.nodeName != "xmlns" && !it.nodeName.startsWith("xmlns:") }
        if (list.isNotEmpty()) {
            out.setAttributes(
                Array(list.size) { list[it].namespaceURI ?: "" },
                Array(list.size) { XmlDom.localNameOf(list[it]) },
                Array(list.size) { list[it].nodeValue ?: "" },
            )
        }
        return out
    }

    // ------------------------------------------------------------------ saving

    /** The parts the edits change. */
    @Synchronized
    internal fun buildParts(): Map<String, ByteArray> = if (state == 0) emptyMap() else mapOf(main to XmlDom.serialize(dom))

    override fun writeTo(target: File) {
        OpcPatcher.patch(workingFile, target, modifiedParts = buildParts())
    }

    override fun close() {
        pkg.close()
    }
}
