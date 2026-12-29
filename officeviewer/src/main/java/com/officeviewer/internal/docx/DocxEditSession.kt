package com.officeviewer.internal.docx

import com.officeviewer.OfficeReadException
import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.edit.EditCommand
import com.officeviewer.internal.edit.NewImage
import com.officeviewer.internal.edit.OpcPatcher
import com.officeviewer.internal.edit.WordEdit
import com.officeviewer.internal.edit.WordEditSession
import com.officeviewer.internal.edit.WordFormat
import com.officeviewer.internal.edit.WordList
import com.officeviewer.internal.edit.WordStructure
import com.officeviewer.internal.edit.WordTableEdit
import com.officeviewer.internal.edit.WordSpan
import com.officeviewer.internal.edit.XmlDom
import com.officeviewer.internal.xml.XElement
import com.officeviewer.internal.xml.Xml
import com.officeviewer.model.ImageData
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.ChangeKind
import com.officeviewer.model.WordBlock
import com.officeviewer.model.WordChange
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.WordTable
import com.officeviewer.model.WordTextBox
import com.officeviewer.model.drawings
import org.w3c.dom.Document
import org.w3c.dom.Element
import org.w3c.dom.Node
import java.io.File
import java.text.SimpleDateFormat
import java.util.Date
import java.util.IdentityHashMap
import java.util.Locale

/**
 * Surgical DOCX editing session backed by an immutable baseline copy ([workingFile]) of the source.
 *
 * The main part is kept as a DOM. Each change puts new paragraphs in place of a stretch of siblings;
 * undoing puts the very same old nodes back. After each change the document is read again from the
 * DOM, so the viewer shows what will be saved. Comments live in parts of their own, which are kept as
 * bytes laid over the package. On save only the parts that changed are written; every other part, and
 * every paragraph not edited, stays as it was.
 *
 * Paragraphs of the body, its tables, text boxes and unlocked content controls can be edited; headers,
 * notes and the inside of fields that span paragraphs (a table of contents) cannot. Word saves a text box
 * in two versions, one for older programs: what is done to the text of the one read is done to the other.
 */
internal class DocxEditSession(private val workingFile: File) : WordEditSession {

    override val format: OfficeFormat = OfficeFormat.DOCX

    private val pkg = OpcPackage(workingFile)

    override val suggestedMimeType: String = pkg.macroMimeType() ?: "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

    private val main: String
    private val dom: Document
    private val images = HashMap<String, ImageData?>()
    private val drawings = HashMap<String, Any?>()

    /** Paragraph ids: of each element, also those replaced (for undo), and the element that now has each id. */
    private val idOf = IdentityHashMap<Element, Int>()
    private val current = HashMap<Int, Element>()
    private var nextId = 0

    /** Paragraphs a field that spans paragraphs runs through. */
    private val inField = HashSet<Int>()

    /** What the reader is given for a paragraph, kept as long as the paragraph is not changed. */
    private class Converted(val xml: XElement, val fieldBegins: Int, val fieldEnds: Int) {
        /** Paragraphs in its text boxes that a field runs through. */
        val inField = ArrayList<Int>()
    }

    private val converted = IdentityHashMap<Element, Converted>()

    /** The element each part of what was converted last stands for. */
    private val origin = IdentityHashMap<XElement, Element>()

    /** Names the DOM's present state; 0 is the file as it was opened. */
    private var state = 0
    private var states = 0

    /** Comment parts, relationships and content types as changed; laid over [pkg]. */
    private var parts: Map<String, ByteArray> = emptyMap()

    /** The parser that last read the document; it knows the styles. */
    private lateinit var parser: DocxParser

    override var document: WordDocument
        private set

    override var lastTouched: Int? = null
        private set

    /** Changes the reader was told of, by the ids it was given for them. */
    private val changeOf = HashMap<Int, Element>()
    private val changeIds = IdentityHashMap<Element, Int>()

    override var tracking: String? = null

    override val tracksChanges: Boolean

    init {
        try {
            main = pkg.mainPart() ?: throw OfficeReadException("Missing document part")
            dom = XmlDom.parse(pkg.originalBytes(main) ?: throw OfficeReadException("Missing $main"))
            document = read()
            tracksChanges = parser.tracksChanges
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
        val by = reviser()
        val now = if (by != null) DocxRevisions.setText(p, text, by) else DocxTextPatcher.setText(p, text)
        if (now.isNullOrEmpty()) return null
        // A new paragraph after a heading is plain text, as the heading's style says.
        val last = now.last()
        val next = if (now.size > 1 && DocxTextPatcher.isEmpty(last)) parser.nextStyle(parser.place(id)?.style) else null
        val out = if (next == null) now else now.dropLast(1) + DocxParagraphPatcher.withoutUniformLook(
            DocxParagraphPatcher.withStyle(last, next.ifEmpty { null }),
        ).also { if (by != null && DocxRevisions.survivor(now) == now.size - 1) DocxFormatChanges.look(last, it, by) }
        // Splitting a run or a paragraph may have split a change as well.
        DocxRevisions.distinctIds(out, ::newRevisionId)
        idOf[out[0]] = id
        return replace(listOf(p), out, out)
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
        val by = reviser()
        if (by != null && DocxRevisions.markChange(prev, setOf("ins"))?.let { DocxRevisions.authorOf(it) } != by.author) {
            // The two stay apart, with the line end between them marked as deleted.
            if (DocxTextPatcher.sectionOf(prev) != null || DocxRevisions.markChange(prev, DocxRevisions.DELETED) != null) return null
            val marked = prev.cloneNode(true) as Element
            DocxRevisions.setMark(marked, "del", by)
            idOf[marked] = prevId
            return replace(listOf(prev), listOf(marked), listOf(marked), caret)
        }
        // A section ends with the paragraph before: joining would move this text into it, so only an empty one goes.
        if (DocxTextPatcher.sectionOf(prev) != null && (DocxTextPatcher.sectionOf(p) != null || !DocxTextPatcher.isEmpty(p))) return null
        val joined = if (DocxTextPatcher.sectionOf(prev) != null) {
            DocxTextPatcher.withSection(DocxRevisions.join(prev, between, p), DocxTextPatcher.sectionOf(prev)!!)
        } else {
            DocxRevisions.join(prev, between, p)
        }
        if (by != null) DocxFormatChanges.rebase(joined, if (DocxRevisions.survives(prev)) prev else p, by)
        DocxRevisions.distinctIds(listOf(joined), ::newRevisionId)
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
        val by = reviser()
        if (by != null) {
            val marked = p.cloneNode(true) as Element
            val deleted = DocxRevisions.delete(marked, 0, end(marked), by)
            val mine = DocxRevisions.markChange(p, setOf("ins"))?.let { DocxRevisions.authorOf(it) } == by.author
            // What this author added, line end and all, just goes.
            if (!mine || !DocxRevisions.isBare(marked)) {
                val ends = !mine && section == null && isParagraph(next) && DocxRevisions.markChange(p, DocxRevisions.DELETED) == null
                if (!deleted && !ends) return null
                if (ends) DocxRevisions.setMark(marked, "del", by)
                idOf[marked] = id
                val target = listOfNotNull(prev, next).firstOrNull { e -> isParagraph(e) && idOf[e]?.let { editable(it) } != null }
                return replace(listOf(p), listOf(marked), listOf(target ?: marked), if (target != null && target === prev) end(target) else 0)
            }
        }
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

    @Synchronized
    override fun paragraphSpans(id: Int): List<WordSpan> {
        val p = editable(id) ?: return emptyList()
        return DocxRangePatcher.spans(p, DocxRangePatcher.commentsBefore(p)).map { s ->
            val comments = document.comments.indices.filter { document.comments[it].id in s.comments }
            val change = s.insertedBy?.let { WordChange(ChangeKind.INSERTED, it, null, "") }
            WordSpan(s.start, s.end, look(id, s.rPr, direct = true).copy(comments = comments, change = change))
        }
    }

    private fun look(id: Int, rPr: Element?, direct: Boolean) = parser.runLook(id, rPr?.let { plain(it).single() }, direct)

    @Synchronized
    override fun formatText(id: Int, from: Int, to: Int, format: WordFormat): WordEdit? {
        val p = editable(id) ?: return null
        val now = DocxRangePatcher.format(p, from, to, format, reviser()) { look(id, it, direct = false) } ?: return null
        DocxRevisions.distinctIds(listOf(now), ::newRevisionId)
        idOf[now] = id
        return replace(listOf(p), listOf(now), listOf(now), from)
    }

    // ------------------------------------------------------------------ tracked changes

    /** Who edits are to be tracked as, or null when they are just made. */
    private fun reviser(): Reviser? = tracking?.let { Reviser(it.ifBlank { NO_AUTHOR }, localTime(), ::newRevisionId) }

    /** Word writes the local time and marks it as UTC. */
    private fun localTime(): String = SimpleDateFormat("yyyy-MM-dd'T'HH:mm:ss'Z'", Locale.US).format(Date())

    /** Ids of annotations in any part, those given to changes since included. */
    private val usedIds: HashSet<Int> by lazy {
        val used = HashSet<Int>()
        for (e in descendants(dom.documentElement)) e.getAttributeNS(DocxTextPatcher.W_NS, "id").toIntOrNull()?.let { used.add(it) }
        val stories = listOf("/header", "/footer", "/footnotes", "/endnotes", "/comments")
        for (rel in pkg.rels(main).values) {
            if (stories.none { rel.type.endsWith(it) }) continue
            val x = pkg.xml(rel.target) ?: continue
            for (name in listOf("ins", "del", "moveFrom", "moveTo", "rPrChange", "pPrChange", "cellIns", "cellDel", "comment", "bookmarkStart")) {
                for (e in x.descendants(name)) e.attr("id")?.toIntOrNull()?.let { used.add(it) }
            }
        }
        used
    }
    private var nextRevisionId = -1

    private fun newRevisionId(): String {
        if (nextRevisionId < 0) nextRevisionId = (usedIds.maxOrNull() ?: 0).let { if (it > Int.MAX_VALUE - 1_000_000) 1 else maxOf(it, 0) + 1 }
        while (!usedIds.add(nextRevisionId)) nextRevisionId++
        return (nextRevisionId++).toString()
    }

    @Synchronized
    override fun resolveChanges(ids: Collection<Int>, accept: Boolean): WordEdit? {
        val chosen = java.util.Collections.newSetFromMap(IdentityHashMap<Element, Boolean>())
        val holders = java.util.Collections.newSetFromMap(IdentityHashMap<Element, Boolean>())
        val ofTables = java.util.Collections.newSetFromMap(IdentityHashMap<Element, Boolean>())
        for (id in ids) {
            val e = changeOf[id] ?: continue
            if (XmlDom.localNameOf(e.parentNode) in DocxTable.PROPERTIES) ofTables.add(e)
            val p = generateSequence(e.parentNode) { it.parentNode }.firstOrNull { it is Element && it in idOf } as Element? ?: continue
            if (editable(idOf.getValue(p)) !== p) continue
            chosen.add(e)
            holders.add(p)
        }
        // What is in text boxes first, and in the cells before their tables: that leaves what is around it in place.
        fun depth(e: Node) = generateSequence(e.parentNode) { it.parentNode }.count { it is Element && XmlDom.localNameOf(it) == DocxShapes.TEXT }
        fun at(depth: Int, all: Set<Element>) = java.util.Collections.newSetFromMap(IdentityHashMap<Element, Boolean>()).apply { all.filterTo(this) { depth(it) == depth } }
        val edits = (chosen + ofTables).map { depth(it) }.distinct().sortedDescending().flatMap { d ->
            val text = at(d, chosen)
            val tables = at(d, ofTables)
            listOfNotNull(
                if (text.isEmpty()) null else resolveText(text, at(d, holders), accept),
                if (tables.isEmpty()) null else resolveTables(tables, accept),
            )
        }
        if (edits.size < 2) return edits.firstOrNull()
        return WordEdit(
            object : EditCommand {
                override fun undo() = edits.asReversed().forEach { it.command.undo() }
                override fun redo() = edits.forEach { it.command.redo() }
            },
            edits.flatMap { it.paragraphs }.filter { it in current }.distinct(),
        )
    }

    private fun resolveText(chosen: Set<Element>, holders: Set<Element>, accept: Boolean): WordEdit {
        fun canJoin(p: Element?) = p != null && XmlDom.localNameOf(p) == "p" && idOf[p]?.let { editable(it) } === p
        val done = java.util.Collections.newSetFromMap(IdentityHashMap<Element, Boolean>())
        val swaps = ArrayList<Swap>()
        val shown = ArrayList<Element>()
        for (p in descendants(dom.documentElement).filter { it in holders }.toList()) {
            if (p in done) continue
            val first = DocxRevisions.resolve(p, chosen, accept)
            var now = first.paragraph
            var joins = first.joins
            var last = p
            var gone = false
            while (joins) {
                val between = ArrayList<Element>()
                var n = next(last)
                while (n != null && XmlDom.localNameOf(n).let { it in DocxTextPatcher.RANGE_ENDS || it == "proofErr" }) {
                    between.add(n)
                    n = next(n)
                }
                if (DocxTextPatcher.sectionOf(now) != null || !canJoin(n)) {
                    // Nothing to join: an empty paragraph goes, unless the place needs one.
                    gone = DocxTextPatcher.sectionOf(now) == null && DocxRevisions.isBare(now) &&
                        block(p) { previous(it) }?.let { XmlDom.localNameOf(it) } == "p"
                    break
                }
                val following = DocxRevisions.resolve(n!!, chosen, accept)
                now = DocxRevisions.join(now, between, following.paragraph)
                joins = following.joins
                done.add(n)
                last = n
            }
            if (gone) {
                swaps.add(Swap(siblings(p, last), DocxTextPatcher.openRanges(now)))
            } else {
                idOf[now] = idOf.getValue(p)
                swaps.add(Swap(siblings(p, last), listOf(now)))
                shown.add(now)
            }
        }
        return change(swaps, parts, shown)
    }

    /** Accepts or rejects [marks], changes of rows, cells and properties of tables. */
    private fun resolveTables(marks: Set<Element>, accept: Boolean): WordEdit? {
        fun around(e: Node) = generateSequence(e.parentNode) { it.parentNode }.filterIsInstance<Element>().filter { XmlDom.localNameOf(it) == "tbl" }
        val tables = java.util.Collections.newSetFromMap(IdentityHashMap<Element, Boolean>())
        for (e in marks) around(e).firstOrNull()?.takeIf { dom.documentElement.contains(it) }?.let { tables.add(it) }
        val swaps = ArrayList<Swap>()
        val shown = ArrayList<Element>()
        for (old in descendants(dom.documentElement).filter { t -> t in tables && around(t).none { it in tables } }.toList()) {
            val new = old.cloneNode(true) as Element
            copyIds(old, new, old)
            val copies = java.util.Collections.newSetFromMap(IdentityHashMap<Element, Boolean>())
            val inside = ArrayList<Element>()
            fun visit(a: Element, b: Element) {
                if (a in marks) copies.add(b)
                if (a in tables) inside.add(b)
                val from = XmlDom.childElements(a)
                val to = XmlDom.childElements(b)
                for (i in from.indices) visit(from[i], to[i])
            }
            visit(old, new)
            var done = false
            // A table in a cell of another comes after it, and is done before it.
            for (t in inside.asReversed()) {
                val table = DocxTable(t)
                if (!table.resolve(copies, accept)) continue
                done = true
                if (t === new || table.rows.isNotEmpty()) continue
                val holder = t.parentNode as Element
                if (next(t) == null && previous(t)?.let { XmlDom.localNameOf(it) } != "p") holder.appendChild(DocxTextPatcher.create(t, "p"))
                holder.removeChild(t)
            }
            if (!done) continue
            if (DocxTable(new).rows.isEmpty()) {
                val (swap, beside) = withoutTable(old)
                swaps.add(swap)
                beside?.let { shown.add(it) }
            } else {
                swaps.add(Swap(listOf(old), listOf(new)))
                descendants(new).firstOrNull { XmlDom.localNameOf(it) == "p" }?.let { shown.add(it) }
            }
        }
        return if (swaps.isEmpty()) null else change(swaps, parts, shown)
    }

    private fun Element.contains(e: Node): Boolean = generateSequence(e) { it.parentNode }.any { it === this }

    // ------------------------------------------------------------------ headings and lists

    @Synchronized
    override fun structure(id: Int): WordStructure? = editable(id)?.let { parser.structure(id) }

    @Synchronized
    override fun setHeading(id: Int, level: Int): WordEdit? {
        val p = editable(id) ?: return null
        if (level !in 0..3 || parser.structure(id)?.heading == level) return null
        val styles = DocxStructure(pkg, main)
        val style = if (level == 0) null else styles.heading(level)
        return restructure(id, p, DocxParagraphPatcher.withoutUniformLook(DocxParagraphPatcher.withStyle(p, style)), styles)
    }

    @Synchronized
    override fun setList(id: Int, kind: WordList?): WordEdit? {
        val p = editable(id) ?: return null
        val now = parser.structure(id) ?: return null
        val place = parser.place(id) ?: return null
        if (now.list == kind) return null
        val lists = DocxStructure(pkg, main)
        val listStyle = parser.styleNamed(DocxParser.LIST_PARAGRAPH)
        if (kind == null) {
            val out = DocxParagraphPatcher.outOfList(p, place.styledList)
            return restructure(id, p, if (listStyle != null && place.style == listStyle) DocxParagraphPatcher.withStyle(out, null) else out, lists)
        }
        val beside = listBeside(p, kind) { previous(it) } ?: listBeside(p, kind) { next(it) }
        val level = if (now.list != null) now.level else beside?.level ?: 0
        val numId = beside?.numId?.takeIf { parser.hasListLevel(it, level) } ?: lists.newList(kind)
        val out = DocxParagraphPatcher.inList(p, numId, level)
        // Word gives plain text in a list this style, which keeps its paragraphs close together.
        val plain = now.heading == 0 && listStyle != null && place.style != listStyle
        return restructure(id, p, if (plain) DocxParagraphPatcher.withStyle(out, listStyle) else out, lists)
    }

    /** The list of [kind] that the paragraph next to [p], going by [step], is in; not one that numbers headings. */
    private fun listBeside(p: Element, kind: WordList, step: (Element) -> Element?): DocxParser.Place? {
        val id = block(p, step)?.let { idOf[it] } ?: return null
        val place = parser.place(id) ?: return null
        val look = parser.structure(id) ?: return null
        return place.takeIf { look.list == kind && look.heading == 0 && !place.styledList }
    }

    @Synchronized
    override fun moveListLevel(id: Int, by: Int): WordEdit? {
        val p = editable(id) ?: return null
        val now = parser.structure(id)?.takeIf { it.list != null } ?: return null
        val numId = parser.place(id)?.numId ?: return null
        val level = now.level + by
        if (by == 0 || level !in 0..8 || !parser.hasListLevel(numId, level)) return null
        return restructure(id, p, DocxParagraphPatcher.inList(p, numId, level), null)
    }

    private fun restructure(id: Int, old: Element, new: Element, changed: DocxParts?): WordEdit {
        DocxFormatChanges.look(old, new, reviser())
        idOf[new] = id
        return change(listOf(Swap(listOf(old), listOf(new))), if (changed == null) parts else parts + changed.result(), listOf(new))
    }

    // ------------------------------------------------------------------ tables

    /** The table cell paragraph [p] is in, or null. */
    private fun cellOf(p: Element): Element? {
        var e = p.parentNode as? Element
        while (e != null) {
            when (XmlDom.localNameOf(e)) {
                "tc" -> return e
                "sdtContent", "sdt", "customXml", "ins", "moveTo" -> e = e.parentNode as? Element
                else -> return null
            }
        }
        return null
    }

    private fun tableOf(cell: Element): Element? =
        generateSequence(cell.parentNode) { it.parentNode }.firstOrNull { it is Element && XmlDom.localNameOf(it) == "tbl" } as Element?

    @Synchronized
    override fun inTable(id: Int): Boolean = editable(id)?.let { cellOf(it) } != null

    @Synchronized
    override fun inTextBox(id: Int): Boolean = editable(id)?.let { boxOf(it) } != null

    @Synchronized
    override fun editTable(id: Int, how: WordTableEdit): WordEdit? {
        val p = editable(id) ?: return null
        val cell = cellOf(p) ?: return null
        val old = tableOf(cell) ?: return null
        val by = reviser()
        if (how == WordTableEdit.DELETE_TABLE && (by == null || !DocxTable.removable(old))) return deleteTable(old, id)
        // The change is made to a copy, whose paragraphs keep their ids.
        val new = old.cloneNode(true) as Element
        val tc = copyIds(old, new, cell) ?: return null
        val table = DocxTable(new)
        val row = table.rows.indexOfFirst { r -> r.cells.any { it.el === tc } }
        val column = table.rows.getOrNull(row)?.cells?.first { it.el === tc }?.start ?: return null
        val shown = when (how) {
            WordTableEdit.ROW_ABOVE -> table.insertRow(tc, below = false, by)
            WordTableEdit.ROW_BELOW -> table.insertRow(tc, below = true, by)
            WordTableEdit.COLUMN_LEFT -> table.insertColumn(tc, right = false, by)
            WordTableEdit.COLUMN_RIGHT -> table.insertColumn(tc, right = true, by)
            WordTableEdit.DELETE_TABLE -> if (table.markAllDeleted(by!!)) table.cellNear(row, column) ?: return deleteTable(old, id) else null
            // What is only marked stays where it is.
            WordTableEdit.DELETE_ROW -> if (if (by != null) table.markRowDeleted(tc, by) else table.deleteRow(tc)) table.cellNear(row, column) ?: return deleteTable(old, id) else null
            WordTableEdit.DELETE_COLUMN -> if (if (by != null) table.markColumnDeleted(tc, by) else table.deleteColumn(tc)) table.cellNear(row, column) ?: return deleteTable(old, id) else null
        } ?: return null
        DocxRevisions.distinctIds(listOf(new), ::newRevisionId)
        val at = descendants(shown).firstOrNull { XmlDom.localNameOf(it) == "p" }
        return change(listOf(Swap(listOf(old), listOf(new))), parts, listOfNotNull(at), before = id)
    }

    /** Gives the paragraphs of [new], a copy of [old], their ids; returns the copy of [wanted]. */
    private fun copyIds(old: Element, new: Element, wanted: Element): Element? {
        var found: Element? = if (old === wanted) new else null
        idOf[old]?.let { idOf[new] = it }
        val a = XmlDom.childElements(old)
        val b = XmlDom.childElements(new)
        for (i in a.indices) copyIds(a[i], b[i], wanted)?.let { found = it }
        return found
    }

    private fun deleteTable(table: Element, id: Int): WordEdit? {
        if (!DocxTable.removable(table)) return null
        val (swap, shown) = withoutTable(table)
        return change(listOf(swap), parts, listOfNotNull(shown), before = id)
    }

    /** What takes [table] away, and the paragraph to go to then. */
    private fun withoutTable(table: Element): Pair<Swap, Element?> {
        val prev = block(table) { previous(it) }
        val next = block(table) { next(it) }
        val marks = DocxTextPatcher.openRanges(table)
        val beside = listOfNotNull(next, prev).filter { XmlDom.localNameOf(it) == "p" }
        // A cell and the body need a paragraph, and one keeps two tables apart.
        val empty = if (beside.isEmpty()) listOf(DocxTextPatcher.create(table, "p")) else emptyList()
        val shown = (empty + beside).firstOrNull { e -> e in empty || idOf[e]?.let { editable(it) } != null }
        return Swap(listOf(table), empty + marks) to shown
    }

    private fun descendants(e: Element): Sequence<Element> = sequence {
        yield(e)
        for (c in XmlDom.childElements(e)) yieldAll(descendants(c))
    }

    // ------------------------------------------------------------------ pictures

    /** Names of picture files ever added; none is used twice, so what was read by name stays true through undo. */
    private val mediaNames = HashSet<String>()

    @Synchronized
    override fun insertImage(id: Int, at: Int, image: NewImage): WordEdit? {
        val p = editable(id) ?: return null
        val images = DocxImages(pkg, main)
        val (roomW, roomH) = DocxImages.room(p, if (boxOf(p) == null) null else shownBox(document.blocks, id))
        val props = shownParagraph(document.blocks, id)?.props
        val indent = (props?.indentLeftPt ?: 0f).coerceAtLeast(0f) + (props?.indentRightPt ?: 0f).coerceAtLeast(0f)
        val (w, h) = image.fit((roomW - indent).coerceAtLeast(36f), roomH)
        val rel = images.add(image, mediaNames)
        val now = DocxImages.insert(p, at, rel, images.drawingId(dom.documentElement), w, h) ?: return null
        reviser()?.let { by -> at.coerceIn(0, end(p)).let { DocxRevisions.insert(now, it, it + 1, by) } }
        DocxRevisions.distinctIds(listOf(now), ::newRevisionId)
        idOf[now] = id
        val caret = at.coerceIn(0, end(p)) + 1
        return change(listOf(Swap(listOf(p), listOf(now))), parts + images.result(), listOf(now), caret)
    }

    private fun shownParagraph(blocks: List<WordBlock>, id: Int): WordParagraph? = blocks.firstNotNullOfOrNull { b ->
        when (b) {
            is WordParagraph -> b.takeIf { it.source == id } ?: b.drawings().firstNotNullOfOrNull { d -> d.layers.firstNotNullOfOrNull { shownParagraph(it.blocks, id) } }
            is WordTable -> b.rows.firstNotNullOfOrNull { r -> r.cells.firstNotNullOfOrNull { shownParagraph(it.blocks, id) } }
        }
    }

    /** The text box that paragraph [id] is in, the innermost if it is in several. */
    private fun shownBox(blocks: List<WordBlock>, id: Int): WordTextBox? = blocks.firstNotNullOfOrNull { b ->
        when (b) {
            is WordParagraph -> b.drawings().firstNotNullOfOrNull { d ->
                d.layers.firstNotNullOfOrNull { l -> shownBox(l.blocks, id) ?: l.box?.takeIf { shownParagraph(l.blocks, id) != null } }
            }
            is WordTable -> b.rows.firstNotNullOfOrNull { r -> r.cells.firstNotNullOfOrNull { shownBox(it.blocks, id) } }
        }
    }

    // ------------------------------------------------------------------ comments

    @Synchronized
    override fun addComment(id: Int, from: Int, to: Int, text: String, author: String): WordEdit? {
        val p = editable(id) ?: return null
        if (text.isBlank() || boxOf(p) != null) return null
        val comments = DocxComments(pkg, main)
        val new = newAnnotationId(comments.ids())
        val now = DocxRangePatcher.comment(p, from, to, new, comments.style("annotation reference")) ?: return null
        DocxRevisions.distinctIds(listOf(now), ::newRevisionId)
        idOf[now] = id
        new.toIntOrNull()?.let { usedIds.add(it) }
        comments.add(new, text.trim(), author, localTime())
        return change(listOf(Swap(listOf(p), listOf(now))), parts + comments.result(), listOf(now), from)
    }

    /** An id no comment, bookmark or other annotation of the document has. */
    private fun newAnnotationId(comments: List<String>): String {
        val used = comments.mapNotNullTo(HashSet()) { it.toIntOrNull() }
        val all = dom.getElementsByTagNameNS("*", "*")
        var i = 0
        while (true) {
            val e = all.item(i++) as Element? ?: break
            e.getAttributeNS(DocxTextPatcher.W_NS, "id").toIntOrNull()?.let { used.add(it) }
        }
        val max = used.maxOrNull() ?: -1
        val new = if (max in -1 until Int.MAX_VALUE - 1) max + 1 else generateSequence(0) { it + 1 }.first { it !in used }
        return new.toString()
    }

    @Synchronized
    override fun commentText(comment: String): String? = DocxComments(pkg, main).text(comment)

    @Synchronized
    override fun setCommentText(comment: String, text: String): WordEdit? {
        if (text.isBlank()) return null
        val comments = DocxComments(pkg, main)
        return if (comments.setText(comment, text.trim())) change(emptyList(), parts + comments.result(), emptyList()) else null
    }

    @Synchronized
    override fun setCommentResolved(comment: String, resolved: Boolean): WordEdit? {
        val comments = DocxComments(pkg, main)
        return if (comments.setResolved(comment, resolved)) change(emptyList(), parts + comments.result(), emptyList()) else null
    }

    @Synchronized
    override fun deleteComment(comment: String): WordEdit? {
        val comments = DocxComments(pkg, main)
        if (comment !in comments.ids()) return null
        val ids = comments.thread(comment, whole = false)
        comments.remove(ids)
        // Each mark goes with the paragraph, or the other piece of the body, it was read with.
        val units = LinkedHashSet<Element>()
        for (mark in DocxRangePatcher.commentMarks(dom.documentElement, ids)) {
            var e: Element? = mark
            while (e != null && e !in converted) e = e.parentNode as? Element
            e?.let { units.add(it) }
        }
        val swaps = units.map { unit ->
            if (DocxRangePatcher.commentMarks(unit, ids).firstOrNull() === unit) return@map Swap(listOf(unit), emptyList())
            val now = DocxRangePatcher.withoutComments(unit, ids)
            idOf[unit]?.let { idOf[now] = it }
            Swap(listOf(unit), listOf(now))
        }
        return change(swaps, parts + comments.result(), swaps.flatMap { it.new }.filterIsInstance<Element>())
    }

    // ------------------------------------------------------------------ changing the document

    /** Puts [new] in the place of the adjoining siblings [old]. */
    private inner class Swap(val old: List<Node>, val new: List<Node>) {
        private val parent: Node = old[0].parentNode

        /** The text box it is in, if any. */
        val box: Element? get() = if (parent is Element && XmlDom.localNameOf(parent) == DocxShapes.TEXT) parent else boxOf(parent)

        // Undo and redo run in order, so the tree around is then as it was, and this node still follows.
        private var anchor: Node? = null

        fun apply() {
            anchor = old.last().nextSibling
            put(old, new)
        }

        fun revert() = put(new, old)

        private fun put(out: List<Node>, into: List<Node>) {
            // A paragraph is read with the text boxes in it.
            for (e in generateSequence(parent) { it.parentNode }) if (e is Element) converted.remove(e)
            for (n in out) {
                parent.removeChild(n)
                if (n is Element) for (e in descendants(n)) idOf[e]?.let { current.remove(it) }
            }
            for (n in into) {
                parent.insertBefore(n, anchor)
                if (n is Element) for (e in descendants(n)) idOf[e]?.let { current[it] = e }
            }
        }
    }

    private fun replace(old: List<Node>, new: List<Node>, shown: List<Element>, caret: Int = 0): WordEdit =
        change(listOf(Swap(old, new)), parts, shown, caret)

    /**
     * Makes [swaps] in the text and [newParts] the changed parts; [shown] are the paragraphs to tell of,
     * and [before] the one to go back to on undo where the swaps do not say.
     */
    private fun change(
        swaps: List<Swap>,
        newParts: Map<String, ByteArray>,
        shown: List<Element>,
        caret: Int = 0,
        before: Int? = null,
    ): WordEdit {
        val oldParts = parts
        val from = state
        val to = if (swaps.isEmpty()) from else ++states
        fun show(p: Map<String, ByteArray>, newState: Int, touched: List<Node>, otherwise: Int?) {
            if (p !== parts) {
                parts = p
                pkg.setOverlay(p)
            }
            state = newState
            document = read()
            if (swaps.isNotEmpty()) lastTouched = touched.firstNotNullOfOrNull { idOf[it] } ?: otherwise
        }
        for (s in swaps) keepBoxIds(s.old, s.new)
        var others: List<Swap>? = null
        fun forward() {
            swaps.forEach { it.apply() }
            others?.forEach { it.apply() } ?: run { others = swaps.flatMap { updateOther(it) } }
            show(newParts, to, swaps.flatMap { it.new }, null)
            if (lastTouched == null) lastTouched = shown.firstNotNullOfOrNull { idOf[it] }
        }
        fun back() {
            others.orEmpty().asReversed().forEach { it.revert() }
            swaps.asReversed().forEach { it.revert() }
            show(oldParts, from, swaps.flatMap { it.old }, before)
        }
        forward()
        return WordEdit(
            object : EditCommand {
                override fun undo() = synchronized(this@DocxEditSession) { back() }
                override fun redo() = synchronized(this@DocxEditSession) { forward() }
            },
            shown.mapNotNull { idOf[it] },
            caret,
        )
    }

    // ------------------------------------------------------------------ text boxes

    /** The content of the text box that [e] is in, or null. */
    private fun boxOf(e: Node): Element? =
        generateSequence(e.parentNode) { it.parentNode }.firstOrNull { it is Element && XmlDom.localNameOf(it) == DocxShapes.TEXT } as Element?

    /** The contents of the text boxes in [e] that have any, but for those in others. */
    private fun boxesIn(e: Element): List<Element> = XmlDom.childElements(e).flatMap { c ->
        if (XmlDom.localNameOf(c) != DocxShapes.TEXT) boxesIn(c) else if (XmlDom.childElements(c).isEmpty()) emptyList() else listOf(c)
    }

    /** What stands for [box] in other versions of its shape, each null when it cannot be told; those without text are left out. */
    private fun versionsOf(box: Element): List<Element?> {
        val up = generateSequence<Node>(box) { it.parentNode }.takeWhile { it === box || XmlDom.localNameOf(it) != DocxShapes.TEXT }.toList()
        val i = up.indexOfFirst { XmlDom.localNameOf(it) == "AlternateContent" }
        if (i < 1) return emptyList()
        val mine = up[i - 1] as Element
        val boxes = boxesIn(mine)
        val at = boxes.indexOfFirst { it === box }
        return XmlDom.childElements(up[i]).filter { it !== mine }.mapNotNull { version ->
            boxesIn(version).ifEmpty { null }?.let { listOf(if (it.size == boxes.size) it.getOrNull(at) else null) }
        }.flatten()
    }

    /** Gives the other versions of the text boxes that [swap], just made, is in the same text; returns how. */
    private fun updateOther(swap: Swap): List<Swap> {
        val out = ArrayList<Swap>()
        var box = swap.box
        while (box != null) {
            val now = generateSequence(box.firstChild) { it.nextSibling }.toList()
            for (other in versionsOf(box)) {
                if (other == null) continue
                val old = generateSequence(other.firstChild) { it.nextSibling }.toList()
                out.add(Swap(old, now.map { it.cloneNode(true) }).also { it.apply() })
            }
            box = boxOf(box)
        }
        return out
    }

    /** Paragraphs of the text boxes in [new] go on as those in [old], where all of them are still there. */
    private fun keepBoxIds(old: List<Node>, new: List<Node>) {
        fun paragraphs(nodes: List<Node>) = nodes.filterIsInstance<Element>().flatMap { e ->
            boxesIn(e).flatMap { b -> descendants(b).filter { XmlDom.localNameOf(it) == "p" } }
        }
        val from = paragraphs(old)
        val to = if (from.isEmpty()) return else paragraphs(new)
        if (from.size == to.size) for (i in from.indices) if (to[i] !in idOf) idOf[from[i]]?.let { idOf[to[i]] = it }
    }

    /** Names the paragraphs of the text boxes in [host], what paragraph [p] was converted to, that can be edited. */
    private fun nameBoxes(p: Element, host: Converted) {
        for (x in host.xml.descendants(DocxShapes.TEXT)) {
            val box = origin[x] ?: continue
            val open = generateSequence<Node>(box) { it.parentNode }.takeWhile { it !== p }.none { e ->
                val name = XmlDom.localNameOf(e)
                name in DocxRevisions.DELETED || name == "sdt" && DocxTextPatcher.isLocked(e as Element) ||
                    name == DocxShapes.TEXT && null in versionsOf(e as Element)
            }
            if (!open) continue
            var depth = 0
            fun visit(parent: XElement) {
                for (c in parent.children) {
                    val e = origin[c] ?: continue
                    when (c.name) {
                        "p" -> {
                            val id = idOf.getOrPut(e) { nextId++ }
                            current[id] = e
                            c.editId = id
                            nameChanges(e, c)
                            val before = depth
                            for (f in c.descendants("fldChar")) when (f.attr("fldCharType")) {
                                "begin" -> depth++
                                "end" -> depth = (depth - 1).coerceAtLeast(0)
                            }
                            if (before > 0 || depth > 0) host.inField.add(id)
                        }
                        "tbl", "tr", "tc", "sdtContent", "customXml", "ins", "moveTo" -> visit(c)
                        "sdt" -> if (!DocxTextPatcher.isLocked(e)) visit(c)
                        in DocxTable.PROPERTIES -> for (m in c.children) if (m.name in DocxTable.CHANGES) origin[m]?.let { name(it, m) }
                    }
                }
            }
            visit(x)
        }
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
        return DocxParser(pkg, main, images, drawings).also { parser = it }.parse(x)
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
        val c = converted.getOrPut(e) {
            convert(e).also {
                if (XmlDom.localNameOf(e) in DocxTable.PROPERTIES) for (m in XmlDom.childElements(e)) {
                    if (XmlDom.localNameOf(m) in DocxTable.CHANGES) it.xml.child(XmlDom.localNameOf(m))?.let { x -> name(m, x) }
                }
            }
        }
        fieldDepth = (fieldDepth + c.fieldBegins - c.fieldEnds).coerceAtLeast(0)
        // An mc:AlternateContent stands for the children of one of its branches.
        return if (XmlDom.localNameOf(e) == "AlternateContent") c.xml.children else listOf(c.xml)
    }

    private fun paragraph(p: Element): XElement {
        val id = idOf.getOrPut(p) { nextId++ }
        current[id] = p
        val c = converted.getOrPut(p) {
            convert(p).also {
                it.xml.editId = id
                nameChanges(p, it.xml)
                nameBoxes(p, it)
                origin.clear()
            }
        }
        inField.addAll(c.inField)
        val open = fieldDepth > 0
        fieldDepth = (fieldDepth + c.fieldBegins - c.fieldEnds).coerceAtLeast(0)
        if (open || fieldDepth > 0) inField.add(id)
        return c.xml
    }

    private fun name(change: Element, x: XElement) {
        x.editId = changeIds.getOrPut(change) { changeIds.size }.also { changeOf[it] = change }
    }

    /** Names the changes of paragraph [e] in [x], what it was converted to. Those in a locked control have to stay; those in text boxes are named with their own paragraphs. */
    private fun nameChanges(e: Element, x: XElement) {
        val name = XmlDom.localNameOf(e)
        if (name == "r") {
            // What else a run holds may be a text box, which has paragraphs of its own.
            val change = XmlDom.firstChild(e, "rPr")?.let { XmlDom.firstChild(it, "rPrChange") } ?: return
            x.child("rPr")?.child("rPrChange")?.let { nameChanges(change, it) }
            return
        }
        if (name == "sdt" && DocxTextPatcher.isLocked(e)) return
        val format = name in DocxFormatChanges.NAMES
        if (format || name in DocxRevisions.INSERTED || name in DocxRevisions.DELETED) {
            name(e, x)
        }
        if (format) return
        val children = XmlDom.childElements(e)
        // An mc:AlternateContent is read as what one of its branches holds.
        if (children.size != x.children.size) return
        for (i in children.indices) nameChanges(children[i], x.children[i])
    }

    private fun convert(e: Element): Converted {
        origin.clear()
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
        origin[out] = e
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
    internal fun buildParts(): Map<String, ByteArray> = if (state == 0) parts else parts + (main to XmlDom.serialize(dom))

    override fun writeTo(target: File) {
        OpcPatcher.patch(workingFile, target, modifiedParts = buildParts())
    }

    override fun close() {
        pkg.close()
        workingFile.delete()
    }

    private companion object {
        /** A change has to have an author. */
        const val NO_AUTHOR = "Author"
    }
}
