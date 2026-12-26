package com.officeviewer.internal.docx

import com.officeviewer.internal.edit.TextDiff
import com.officeviewer.internal.edit.XmlDom
import org.w3c.dom.Element
import org.w3c.dom.Node
import java.util.IdentityHashMap

/**
 * Surgical text editor for WordprocessingML paragraphs (`w:p`).
 *
 * A paragraph's text is exchanged as a string: a line break reads as `\n`, a tab as `\t`, and anything
 * else that takes a place in the text without being text (a picture, a note's mark, a whole field, an
 * equation, a page break) as [OBJECT]. A new text is applied by a character diff, on a copy of the
 * paragraph: only runs whose text changed are rewritten, typed characters take the formatting of the
 * text they replace or follow, and everything that is not text stays where it was, whatever the new
 * text says. A line end that is new splits the paragraph.
 *
 * No function here changes the elements it is given: each returns new ones to put in their place.
 */
internal object DocxTextPatcher {
    const val W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

    /** Stands in the text for something that is not text. */
    const val OBJECT = '\uFFFC'

    /** An atom that takes no place in the text. */
    const val NONE = '\u0000'
    private const val SPLIT = "officeviewer-split"

    /** One character of a paragraph's text, or something without a place in it ([ch] is [NONE]). */
    class Atom(
        val ch: Char,
        /** The element it comes from: a `w:t`, another child of a run, or a child of the paragraph. */
        val node: Element,
        /** The run it is in, or null when it is not in one. */
        val run: Element?,
        /** A character of a `w:t`. */
        val text: Boolean = false,
        /** Belongs with the atom before it (the rest of a field), so nothing is typed between them. */
        val glued: Boolean = false,
    )

    // ------------------------------------------------------------------ reading

    /** The text of paragraph [p], or null when it cannot be edited (a field begins or ends outside it). */
    fun textOf(p: Element): String? {
        val sb = StringBuilder()
        for (a in atoms(p) ?: return null) if (a.ch != NONE) sb.append(a.ch)
        return sb.toString()
    }

    /** Whether [p] shows nothing: no text and nothing that stands in it. */
    fun isEmpty(p: Element): Boolean = atoms(p)?.none { it.ch != NONE } == true

    /** Whether content control [sdt] refuses changes, or shows data kept elsewhere that would overwrite them. */
    fun isLocked(sdt: Element): Boolean {
        val pr = XmlDom.firstChild(sdt, "sdtPr") ?: return false
        if (XmlDom.firstChild(pr, "dataBinding") != null) return true
        val lock = XmlDom.firstChild(pr, "lock")?.getAttributeNS(W_NS, "val") ?: return false
        return lock == "contentLocked" || lock == "sdtContentLocked"
    }

    /** What paragraph [p] holds, in order, or null when it cannot be edited (see [textOf]). */
    fun atoms(p: Element): List<Atom>? {
        val out = ArrayList<Atom>()
        var depth = 0
        var balanced = true

        fun place(node: Element, run: Element?, ch: Char) {
            out.add(if (depth > 0) Atom(NONE, node, run, glued = true) else Atom(ch, node, run))
        }

        fun run(r: Element) {
            val hidden = XmlDom.firstChild(r, "rPr")?.let { XmlDom.firstChild(it, "vanish") }?.let { isOn(it) } == true
            if (hidden && XmlDom.firstChild(r, "fldChar") == null) {
                place(r, null, NONE)
                return
            }
            for (c in XmlDom.childElements(r)) {
                when (XmlDom.localNameOf(c)) {
                    "rPr" -> Unit
                    "fldChar" -> when (c.getAttributeNS(W_NS, "fldCharType")) {
                        "begin" -> {
                            place(c, r, OBJECT)
                            depth++
                        }
                        "end" -> {
                            place(c, r, NONE)
                            if (depth == 0) balanced = false else depth--
                        }
                        else -> place(c, r, NONE)
                    }
                    "t" -> if (depth > 0) place(c, r, NONE) else for (ch in c.textContent) out.add(Atom(ch, c, r, text = true))
                    "tab", "ptab" -> place(c, r, '\t')
                    "br" -> place(c, r, if (c.getAttributeNS(W_NS, "type").let { it == "page" || it == "column" }) OBJECT else '\n')
                    "cr" -> place(c, r, '\n')
                    "noBreakHyphen" -> place(c, r, '\u2011')
                    "drawing", "pict", "object", "AlternateContent", "footnoteReference", "endnoteReference", "sym", "ruby" ->
                        place(c, r, OBJECT)
                    else -> place(c, r, NONE)
                }
            }
        }

        fun walk(parent: Element) {
            for (c in XmlDom.childElements(parent)) {
                when (XmlDom.localNameOf(c)) {
                    "pPr" -> Unit
                    "r" -> run(c)
                    "hyperlink", "ins", "moveTo", "smartTag", "customXml", "bdo", "dir" -> walk(c)
                    "sdt" -> if (isLocked(c)) place(c, null, OBJECT) else XmlDom.firstChild(c, "sdtContent")?.let { walk(it) }
                    "fldSimple", "oMath", "oMathPara", "AlternateContent" -> place(c, null, OBJECT)
                    else -> place(c, null, NONE)
                }
            }
        }
        walk(p)
        return out.takeIf { balanced && depth == 0 }
    }

    fun isOn(e: Element): Boolean = e.getAttributeNS(W_NS, "val").let { it.isEmpty() || it == "1" || it == "true" || it == "on" }

    /** [text] with CR line ends made LF and characters XML cannot hold removed. */
    fun normalize(text: String): String {
        val s = if ('\r' in text) text.replace("\r\n", "\n").replace('\r', '\n') else text
        fun ok(c: Char) = (c >= ' ' && c != '\uFFFE' && c != '\uFFFF') || c == '\n' || c == '\t'
        return if (s.all(::ok)) s else s.filter(::ok)
    }

    // ------------------------------------------------------------------ writing text

    /** One atom of the new paragraph: a kept one, or a typed character formatted as run [format]. */
    private class Piece(val atom: Atom?, val ch: Char, val format: Element? = null, val leave: Element? = null, val replaces: Boolean = false) {
        /** The run it goes in; null for a kept atom outside any run. */
        var host: Element? = atom?.run
    }

    /**
     * The paragraphs that [p] becomes with text [newText]: one, and one more for each line end typed in it.
     * Null when [p] cannot be edited, an empty list when the text is the same. [match], if given, says for
     * each character which of the old ones it is, or -1.
     */
    fun setText(p: Element, newText: String, match: IntArray? = null): List<Element>? {
        val copy = p.cloneNode(true) as Element
        val atoms = atoms(copy) ?: return null
        val shown = atoms.indices.filter { atoms[it].ch != NONE }
        val old = CharArray(shown.size) { atoms[shown[it]].ch }
        val text = normalize(newText)
        if (String(old) == text) return emptyList()
        val pieces = pieces(atoms, shown, text, match ?: TextDiff.diff(old, text))
        if (pieces.size == atoms.size && pieces.indices.all { pieces[it].atom === atoms[it] }) return emptyList()
        placeTyped(copy, pieces)
        val splits = rewriteRuns(copy, atoms, pieces)

        val out = arrayListOf(copy)
        for ((mark, _) in splits) out.add(splitAt(out.last(), mark))
        // A paragraph left empty takes the formatting of the text it came from, for what is typed next.
        splits.forEachIndexed { i, (_, format) ->
            val rPr = format?.let { XmlDom.firstChild(it, "rPr") } ?: return@forEachIndexed
            for (q in listOf(out[i], out[i + 1])) if (isEmpty(q)) setMarkFormat(q, rPr)
        }
        return out
    }

    private fun pieces(atoms: List<Atom>, shown: List<Int>, text: String, match: IntArray): List<Piece> {
        val kept = HashSet<Int>()
        for (m in match) if (m >= 0) kept.add(shown[m])
        val out = ArrayList<Piece>(text.length + 8)
        var next = 0
        fun keep(i: Int) = out.add(Piece(atoms[i], atoms[i].ch))

        /** Passes the atoms before [end]: deleted text is left out, all else stays. */
        fun passTo(end: Int) {
            while (next < end) {
                if (atoms[next].ch == NONE || atoms[next].ch == OBJECT) keep(next)
                next++
            }
        }
        for (j in text.indices) {
            if (match[j] >= 0) {
                val i = shown[match[j]]
                passTo(i)
                keep(i)
                next = i + 1
                while (next < atoms.size && atoms[next].glued) keep(next++)
            } else if (text[j] != OBJECT) {
                val last = out.lastOrNull()
                if (last != null && last.atom == null) {
                    out.add(Piece(null, text[j], last.format, last.leave, last.replaces))
                } else {
                    // Typed over deleted text goes where that was, past any mark before it.
                    val after = (next until atoms.size).firstOrNull { atoms[it].ch != NONE }
                    if (after != null && atoms[after].text && after !in kept) passTo(after)
                    out.add(typed(atoms, kept, next, text[j]))
                }
            }
        }
        passTo(atoms.size)
        return out
    }

    /** A character typed before atom [at], with the formatting it takes. */
    private fun typed(atoms: List<Atom>, kept: Set<Int>, at: Int, ch: Char): Piece {
        var i = at
        while (i < atoms.size && atoms[i].ch == NONE) i++
        val after = atoms.getOrNull(i)
        // Typed over deleted text: like what it replaces.
        if (after != null && after.text && i !in kept) return Piece(null, ch, after.run, replaces = true)
        val before = (at - 1 downTo 0).firstOrNull { atoms[it].text }?.let { atoms[it].run }
        val link = before?.let { linkOf(it) }
        // Typing goes on in a link only inside it, not after its last character.
        if (before != null && (link == null || after?.run?.let { linkOf(it) } === link)) return Piece(null, ch, before)
        val plain = (at - 1 downTo 0).firstOrNull { atoms[it].text && linkOf(atoms[it].run!!) == null }
            ?: (at until atoms.size).firstOrNull { atoms[it].text && linkOf(atoms[it].run!!) == null }
        return Piece(null, ch, plain?.let { atoms[it].run }, leave = link)
    }

    private fun linkOf(run: Element): Element? {
        var n: Node? = run.parentNode
        while (n is Element) {
            if (XmlDom.localNameOf(n) == "hyperlink") return n
            if (XmlDom.localNameOf(n) == "p") return null
            n = n.parentNode
        }
        return null
    }

    /** Gives each typed piece a run to go in: the one it is formatted as when that is beside it, else a new one. */
    private fun placeTyped(p: Element, pieces: List<Piece>) {
        val used = IdentityHashMap<Element, Boolean>()
        for (x in pieces) x.atom?.run?.let { used[it] = true }
        for ((k, x) in pieces.withIndex()) {
            if (x.atom != null) continue
            val last = pieces.getOrNull(k - 1)
            if (last != null && last.atom == null) {
                x.host = last.host
                continue
            }
            val following = (k + 1 until pieces.size).firstOrNull { pieces[it].atom != null }?.let { pieces[it].host }
            val lastRun = last?.host
            x.host = when {
                lastRun != null && (lastRun === x.format || lastRun === following) -> lastRun
                x.format != null && following != null && looksLike(following, x.format) -> following
                x.format != null && x.replaces && used[x.format] == null -> x.format
                else -> newRun(p, x, last)
            }
            used[x.host!!] = true
        }
    }

    /** Whether text formatted as [format] can go in [run]: the same run, or one formatted alike in the same link. */
    private fun looksLike(run: Element, format: Element): Boolean {
        if (run === format) return true
        if (linkOf(run) !== linkOf(format)) return false
        val a = XmlDom.firstChild(run, "rPr")
        val b = XmlDom.firstChild(format, "rPr")
        return if (a == null || b == null) a === b else a.isEqualNode(b)
    }

    private fun newRun(p: Element, x: Piece, last: Piece?): Element {
        val r = create(p, "r")
        val rPr = x.format?.let { f -> XmlDom.firstChild(f, "rPr")?.cloneNode(true) as Element? }
            ?: if (x.format == null) markFormat(p) else null
        // What is typed never looked otherwise.
        rPr?.let { XmlDom.removeChildren(it, "rPrChange") }
        rPr?.takeIf { it.firstChild != null }?.let { r.appendChild(it) }
        var ref: Node? = last?.let { it.host ?: it.atom!!.node }
        if (ref == null) {
            val pPr = XmlDom.firstChild(p, "pPr")
            p.insertBefore(r, if (pPr != null) pPr.nextSibling else p.firstChild)
            return r
        }
        if (x.leave != null) {
            var n: Node? = ref
            while (n != null && n !== p) {
                if (n === x.leave) ref = n
                n = n.parentNode
            }
        }
        ref!!.parentNode.insertBefore(r, ref.nextSibling)
        return r
    }

    /** Writes the runs whose content changed; returns the marks left where the paragraph splits, with their format. */
    private fun rewriteRuns(p: Element, atoms: List<Atom>, pieces: List<Piece>): List<Pair<Element, Element?>> {
        val splits = ArrayList<Pair<Element, Element?>>()
        val before = IdentityHashMap<Element, ArrayList<Atom>>()
        val order = ArrayList<Element>()
        for (a in atoms) a.run?.let { r -> before.getOrPut(r) { ArrayList<Atom>().also { order.add(r) } }.add(a) }
        val after = IdentityHashMap<Element, ArrayList<Piece>>()
        for (x in pieces) x.host?.let { r ->
            if (r !in before && r !in after) order.add(r)
            after.getOrPut(r) { ArrayList() }.add(x)
        }
        for (r in order) {
            val was = before[r].orEmpty()
            val now = after[r]
            if (now == null) {
                removeEmpty(r, p)
                continue
            }
            if (was.size == now.size && was.indices.all { was[it] === now[it].atom }) continue
            var c = r.firstChild
            while (c != null) {
                val following = c.nextSibling
                if (c !is Element || XmlDom.localNameOf(c) != "rPr") r.removeChild(c)
                c = following
            }
            val sb = StringBuilder()
            fun flush() {
                if (sb.isEmpty()) return
                val t = create(p, "t")
                t.appendChild(p.ownerDocument.createTextNode(sb.toString()))
                XmlDom.setXmlSpacePreserve(t)
                r.appendChild(t)
                sb.setLength(0)
            }
            for (x in now) {
                when {
                    x.atom != null && !x.atom.text -> {
                        flush()
                        r.appendChild(x.atom.node)
                    }
                    x.atom != null -> sb.append(x.ch)
                    x.ch == '\t' -> {
                        flush()
                        r.appendChild(create(p, "tab"))
                    }
                    x.ch == '\n' -> {
                        flush()
                        val mark = p.ownerDocument.createElement(SPLIT)
                        r.appendChild(mark)
                        splits.add(mark to x.format)
                    }
                    else -> sb.append(x.ch)
                }
            }
            flush()
        }
        // Typed text is contiguous per run, but runs made last come last in [order]: sort by the text.
        if (splits.size > 1) {
            val rank = IdentityHashMap<Element, Int>()
            fun visit(e: Element) {
                for (c in XmlDom.childElements(e)) if (c.nodeName == SPLIT) rank[c] = rank.size else visit(c)
            }
            visit(p)
            splits.sortBy { rank[it.first] }
        }
        return splits
    }

    /** Removes [e], and the links and other wrappers in [p] it leaves empty. */
    fun removeEmpty(e: Element, p: Element) {
        var n = e
        while (true) {
            val parent = n.parentNode as? Element ?: return
            parent.removeChild(n)
            if (parent === p || XmlDom.localNameOf(parent) == "sdtContent" || hasContent(parent)) return
            n = parent
        }
    }

    private fun hasContent(e: Element) = XmlDom.childElements(e).any { XmlDom.localNameOf(it) !in PROPERTIES }

    // ------------------------------------------------------------------ splitting and joining

    /** Moves what follows [mark] in [p] to a new paragraph like it, and removes the mark. */
    private fun splitAt(p: Element, mark: Element): Element {
        val run = mark.parentNode as Element
        var left: Element = mark
        var right: Element? = null
        while (true) {
            val parent = left.parentNode as Element
            val clone = parent.cloneNode(false) as Element
            for (c in XmlDom.childElements(parent)) {
                if (XmlDom.localNameOf(c) !in PROPERTIES) continue
                val pr = c.cloneNode(true) as Element
                // Two content controls may not have the same id; Word gives one without a new one.
                if (XmlDom.localNameOf(pr) == "sdtPr") XmlDom.removeChildren(pr, "id")
                clone.appendChild(pr)
            }
            right?.let { clone.appendChild(it) }
            var c = left.nextSibling
            while (c != null) {
                val following = c.nextSibling
                if (c !is Element || XmlDom.localNameOf(c) !in PROPERTIES) clone.appendChild(c)
                c = following
            }
            if (left === mark) parent.removeChild(mark)
            if (parent === p) {
                if (!hasContent(run)) removeEmpty(run, p)
                dropUniqueIds(clone)
                // The section ends with its last paragraph, and the page break stays before the first.
                XmlDom.firstChild(p, "pPr")?.let { XmlDom.removeChildren(it, "sectPr") }
                XmlDom.firstChild(clone, "pPr")?.let { XmlDom.removeChildren(it, "pageBreakBefore") }
                return clone
            }
            left = parent
            right = clone.takeIf { hasContent(it) }
        }
    }

    /** Removes `w14:paraId` and `w14:textId`, which no two paragraphs may share. */
    private fun dropUniqueIds(p: Element) {
        val attrs = p.attributes
        (0 until attrs.length).map { attrs.item(it) as org.w3c.dom.Attr }
            .filter { XmlDom.localNameOf(it) == "paraId" || XmlDom.localNameOf(it) == "textId" }
            .forEach { p.removeAttributeNode(it) }
    }

    /**
     * Paragraph [first] with [between] and the content of [second] added. It keeps the look of
     * [first], or of [second] when [first] is empty, and the section that ends with [second].
     */
    fun join(first: Element, between: List<Element>, second: Element): Element {
        val out = first.cloneNode(true) as Element
        val tail = second.cloneNode(true) as Element
        val tailPr = XmlDom.firstChild(tail, "pPr")
        val section = tailPr?.let { XmlDom.firstChild(it, "sectPr") }
        if (isEmpty(first)) {
            XmlDom.removeChildren(out, "pPr")
            tailPr?.let { out.insertBefore(it, out.firstChild) }
        } else if (section != null) {
            setSection(out, section)
        }
        for (b in between) out.appendChild(b.cloneNode(true))
        for (c in XmlDom.childElements(tail)) if (XmlDom.localNameOf(c) != "pPr") out.appendChild(c)
        return out
    }

    /** The section (`w:sectPr`) that ends with paragraph [p], if any. */
    fun sectionOf(p: Element): Element? = XmlDom.firstChild(p, "pPr")?.let { XmlDom.firstChild(it, "sectPr") }

    /** A copy of [p] that also ends section [section]. */
    fun withSection(p: Element, section: Element): Element =
        (p.cloneNode(true) as Element).also { setSection(it, section.cloneNode(true) as Element) }

    /** A copy of [p] with its properties only. */
    fun emptied(p: Element): Element = (p.cloneNode(true) as Element).also { q ->
        for (c in XmlDom.childElements(q)) if (XmlDom.localNameOf(c) != "pPr") q.removeChild(c)
    }

    /** Copies of the ends of ranges (bookmarks, comments…) in [p] whose other end is outside it. */
    fun openRanges(p: Element): List<Element> {
        val ends = LinkedHashMap<String, ArrayList<Element>>()
        fun visit(e: Element) {
            for (c in XmlDom.childElements(e)) {
                val name = XmlDom.localNameOf(c)
                if (name in RANGE_ENDS) {
                    val kind = name.removeSuffix("Start").removeSuffix("End")
                    ends.getOrPut(kind + " " + c.getAttributeNS(W_NS, "id")) { ArrayList() }.add(c)
                } else {
                    visit(c)
                }
            }
        }
        visit(p)
        return ends.values.filter { it.size == 1 }.map { it[0].cloneNode(true) as Element }
    }

    private fun properties(p: Element): Element =
        XmlDom.firstChild(p, "pPr") ?: create(p, "pPr").also { p.insertBefore(it, p.firstChild) }

    /** CT_PPr ends with rPr, sectPr, pPrChange, in this order. */
    private fun setSection(p: Element, section: Element) {
        val pPr = properties(p)
        XmlDom.removeChildren(pPr, "sectPr")
        pPr.insertBefore(section, XmlDom.firstChild(pPr, "pPrChange"))
    }

    /** The run formatting of [p]'s mark, as properties for a run. */
    private fun markFormat(p: Element): Element? {
        val mark = XmlDom.firstChild(p, "pPr")?.let { XmlDom.firstChild(it, "rPr") } ?: return null
        val rPr = mark.cloneNode(true) as Element
        for (name in REVISIONS) XmlDom.removeChildren(rPr, name)
        return rPr.takeIf { XmlDom.childElements(it).isNotEmpty() }
    }

    private fun setMarkFormat(p: Element, rPr: Element) {
        val pPr = properties(p)
        // What tells of the line end itself stays.
        val (changed, marks) = XmlDom.firstChild(pPr, "rPr")?.let { XmlDom.childElements(it) }.orEmpty()
            .filter { XmlDom.localNameOf(it) in REVISIONS }.partition { XmlDom.localNameOf(it) == "rPrChange" }
        XmlDom.removeChildren(pPr, "rPr")
        val mark = rPr.cloneNode(true) as Element
        for (name in REVISIONS) XmlDom.removeChildren(mark, name)
        val first = mark.firstChild
        for (e in marks) mark.insertBefore(e, first)
        for (e in changed) mark.appendChild(e)
        pPr.insertBefore(mark, XmlDom.firstChild(pPr, "sectPr") ?: XmlDom.firstChild(pPr, "pPrChange"))
    }

    /** A new `w:`[local] with the prefix of [like]. */
    fun create(like: Element, local: String): Element =
        like.ownerDocument.createElementNS(W_NS, like.prefix?.takeIf { it.isNotEmpty() }?.let { "$it:$local" } ?: local)

    private val PROPERTIES = setOf("pPr", "rPr", "sdtPr", "sdtEndPr", "smartTagPr", "customXmlPr")
    private val REVISIONS = listOf("ins", "del", "moveFrom", "moveTo", "rPrChange")

    val RANGE_ENDS = setOf(
        "bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd", "permStart", "permEnd",
        "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd",
    )
}
