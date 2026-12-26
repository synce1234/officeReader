package com.officeviewer.internal.docx

import com.officeviewer.internal.docx.DocxTextPatcher.W_NS
import com.officeviewer.internal.edit.WordFormat
import com.officeviewer.internal.edit.XmlDom
import com.officeviewer.model.RunProps
import org.w3c.dom.Element

/**
 * Formats and marks part of a paragraph's text, named by offsets into [DocxTextPatcher.textOf]. A run
 * the range cuts through is split into runs with the same properties; all other runs stay as they are.
 * As in [DocxTextPatcher], the elements given are not changed: new ones are returned.
 */
internal object DocxRangePatcher {

    /** Characters [start] until [end] of a paragraph's text, in a run with properties [rPr] and in the ranges of [comments]; [insertedBy] is the author of the tracked insertion it is in. */
    class Span(val start: Int, val end: Int, val rPr: Element?, val comments: Set<String>, val insertedBy: String? = null)

    /** How the text of [p] is divided; [open] are the comments whose ranges begin before it. */
    fun spans(p: Element, open: Set<String> = emptySet()): List<Span> {
        val out = ArrayList<Span>()
        var at = 0
        var run: Element? = null
        var comments = open
        for (a in DocxTextPatcher.atoms(p) ?: return emptyList()) {
            comments = inRange(comments, a.node)
            if (a.ch == DocxTextPatcher.NONE) continue
            val last = out.lastOrNull()
            if (last != null && a.run === run && last.comments == comments) {
                out[out.size - 1] = Span(last.start, at + 1, last.rPr, comments, last.insertedBy)
            } else {
                run = a.run
                out.add(Span(at, at + 1, run?.let { XmlDom.firstChild(it, "rPr") }, comments, run?.let { DocxRevisions.insertedBy(it, p) }))
            }
            at++
        }
        return out
    }

    /** The comments whose ranges hold the start of [p]. */
    fun commentsBefore(p: Element): Set<String> {
        var open = emptySet<String>()
        fun visit(e: Element): Boolean {
            if (e === p) return true
            open = inRange(open, e)
            return XmlDom.childElements(e).any { visit(it) }
        }
        visit(p.ownerDocument.documentElement)
        return open
    }

    private fun inRange(open: Set<String>, e: Element): Set<String> = when (XmlDom.localNameOf(e)) {
        "commentRangeStart" -> open + e.getAttributeNS(W_NS, "id")
        "commentRangeEnd" -> open - e.getAttributeNS(W_NS, "id")
        else -> open
    }

    /**
     * [p] with [format] on characters [from] until [to], or null when they look so already.
     * [inherited] gives how a run with the given properties looks by its styles alone. The change is tracked
     * when it is made [by] someone.
     */
    fun format(p: Element, from: Int, to: Int, format: WordFormat, by: Reviser?, inherited: (Element?) -> RunProps): Element? {
        val copy = p.cloneNode(true) as Element
        var changed = false
        for (run in cut(copy, from, to) ?: return null) {
            if (XmlDom.localNameOf(run) != "r") continue
            val was = XmlDom.firstChild(run, "rPr")
            val now = was?.cloneNode(true) as Element? ?: create(p, "rPr")
            apply(now, format, inherited(was))
            val empty = now.firstChild == null
            if (if (was == null) empty else was.isEqualNode(now)) continue
            changed = true
            was?.let { run.removeChild(it) }
            if (!empty) run.insertBefore(now, run.firstChild)
            DocxFormatChanges.run(run, was, copy, by)
        }
        return copy.takeIf { changed }
    }

    /**
     * [p] with comment [id] on characters [from] until [to]; on a point at the end when there are none.
     * [referenceStyle] is the character style of the comment's mark, if the file has one.
     */
    fun comment(p: Element, from: Int, to: Int, id: String, referenceStyle: String?): Element? {
        val copy = p.cloneNode(true) as Element
        val hosts = cut(copy, from, to) ?: return null
        fun marker(name: String) = create(p, name).also { setVal(it, "id", id) }
        val start = marker("commentRangeStart")
        val end = marker("commentRangeEnd")
        val reference = create(p, "r")
        if (referenceStyle != null) {
            val rPr = create(p, "rPr")
            rPr.appendChild(create(p, "rStyle").also { setVal(it, "val", referenceStyle) })
            reference.appendChild(rPr)
        }
        reference.appendChild(marker("commentReference"))
        if (hosts.isEmpty()) {
            copy.appendChild(start)
            copy.appendChild(end)
        } else {
            hosts.first().let { it.parentNode.insertBefore(start, it) }
            hosts.last().let { it.parentNode.insertBefore(end, it.nextSibling) }
        }
        end.parentNode.insertBefore(reference, end.nextSibling)
        return copy
    }

    /** The marks in [root] (itself included) of the comments [ids]. */
    fun commentMarks(root: Element, ids: Set<String>): List<Element> {
        val out = ArrayList<Element>()
        fun visit(e: Element) {
            if (XmlDom.localNameOf(e) in COMMENT_MARKS && e.getAttributeNS(W_NS, "id") in ids) out.add(e)
            for (c in XmlDom.childElements(e)) visit(c)
        }
        visit(root)
        return out
    }

    /** A copy of [e] without the marks of comments [ids]. */
    fun withoutComments(e: Element, ids: Set<String>): Element {
        val copy = e.cloneNode(true) as Element
        for (mark in commentMarks(copy, ids)) {
            val run = mark.parentNode as Element
            run.removeChild(mark)
            if (XmlDom.localNameOf(run) == "r" && XmlDom.childElements(run).all { XmlDom.localNameOf(it) == "rPr" }) {
                run.parentNode.removeChild(run)
            }
        }
        return copy
    }

    /**
     * Splits runs of [p], in place, so that each is wholly in or out of [from] until [to]; returns the
     * runs, and the elements outside runs, that are in. Null when the paragraph cannot be edited.
     */
    fun cut(p: Element, from: Int, to: Int): List<Element>? {
        val atoms = DocxTextPatcher.atoms(p) ?: return null
        val inside = BooleanArray(atoms.size)
        var at = 0
        for ((i, a) in atoms.withIndex()) {
            if (a.glued) inside[i] = i > 0 && inside[i - 1]
            else if (a.ch != DocxTextPatcher.NONE) inside[i] = at++ in from until to
        }
        // What takes no place goes with its neighbour in the run, so it never splits one.
        for ((i, a) in atoms.withIndex()) {
            if (a.glued || a.ch != DocxTextPatcher.NONE || a.run == null) continue
            if (i > 0 && atoms[i - 1].run === a.run) {
                inside[i] = inside[i - 1]
            } else {
                var j = i + 1
                while (j < atoms.size && atoms[j].run === a.run && atoms[j].ch == DocxTextPatcher.NONE) j++
                inside[i] = j < atoms.size && atoms[j].run === a.run && inside[j]
            }
        }
        val out = ArrayList<Element>()
        var i = 0
        while (i < atoms.size) {
            val run = atoms[i].run
            if (run == null) {
                if (inside[i] && out.lastOrNull() !== atoms[i].node) out.add(atoms[i].node)
                i++
                continue
            }
            // Stretches of the run that are in or out.
            val parts = ArrayList<IntRange>()
            var start = i
            while (i < atoms.size && atoms[i].run === run) {
                if (inside[i] != inside[start]) {
                    parts.add(start until i)
                    start = i
                }
                i++
            }
            parts.add(start until i)
            if (parts.size == 1) {
                if (inside[start]) out.add(run)
                continue
            }
            val rPr = XmlDom.firstChild(run, "rPr")
            var before: Element = run
            for ((n, part) in parts.withIndex()) {
                val r = if (n == 0) run else run.cloneNode(false) as Element
                if (n == 0) {
                    for (c in XmlDom.childElements(run)) if (c !== rPr) run.removeChild(c)
                } else {
                    rPr?.let { r.appendChild(it.cloneNode(true)) }
                    before.parentNode.insertBefore(r, before.nextSibling)
                }
                fill(r, atoms.subList(part.first, part.last + 1))
                if (inside[part.first]) out.add(r)
                before = r
            }
        }
        return out
    }

    private fun fill(run: Element, atoms: List<DocxTextPatcher.Atom>) {
        val sb = StringBuilder()
        fun flush() {
            if (sb.isEmpty()) return
            val t = create(run, "t")
            t.appendChild(run.ownerDocument.createTextNode(sb.toString()))
            XmlDom.setXmlSpacePreserve(t)
            run.appendChild(t)
            sb.setLength(0)
        }
        for (a in atoms) {
            if (a.text) {
                sb.append(a.ch)
            } else {
                flush()
                run.appendChild(a.node)
            }
        }
        flush()
    }

    // ------------------------------------------------------------------ run properties

    private fun apply(rPr: Element, f: WordFormat, style: RunProps) {
        f.bold?.let { toggle(rPr, "b", "bCs", it, style.bold) }
        f.italic?.let { toggle(rPr, "i", "iCs", it, style.italic) }
        f.underline?.let { on ->
            val direct = XmlDom.firstChild(rPr, "u")?.getAttributeNS(W_NS, "val")
            val isOn = if (direct == null) style.underline else direct.isNotEmpty() && direct != "none"
            // An underline already there keeps its kind (double, dotted...).
            if (on && !isOn) set(rPr, "u", "single")
            if (!on) if (style.underline) set(rPr, "u", "none") else XmlDom.removeChildren(rPr, "u")
        }
        f.color?.let { c ->
            // Word draws its own text fill, when there is one, over the colour.
            XmlDom.removeChildren(rPr, "textFill")
            when {
                c != WordFormat.CLEAR_COLOR -> set(rPr, "color", "%06X".format(java.util.Locale.ROOT, c and 0xFFFFFF))
                style.color != null -> set(rPr, "color", "auto")
                else -> XmlDom.removeChildren(rPr, "color")
            }
        }
        f.sizePt?.let { pt ->
            val half = Math.round(pt * 2).coerceIn(2, 3276).toString()
            set(rPr, "sz", half)
            set(rPr, "szCs", half)
        }
    }

    /** Turning off what a style turns on needs an explicit 0; otherwise nothing is written. */
    private fun toggle(rPr: Element, name: String, complex: String, on: Boolean, inStyle: Boolean) {
        val direct = XmlDom.firstChild(rPr, name)
        val isOn = if (direct == null) inStyle else DocxTextPatcher.isOn(direct)
        if (on == isOn) return
        for (n in listOf(name, complex)) {
            when {
                on -> set(rPr, n, null)
                inStyle -> set(rPr, n, "0")
                else -> XmlDom.removeChildren(rPr, n)
            }
        }
    }

    /** Puts property [name] in [rPr], where the schema wants it. */
    private fun set(rPr: Element, name: String, value: String?) {
        XmlDom.removeChildren(rPr, name)
        val e = create(rPr, name)
        value?.let { setVal(e, "val", it) }
        val rank = ORDER.indexOf(name)
        val next = XmlDom.childElements(rPr).firstOrNull { c ->
            val r = if (c.namespaceURI == W_NS || c.namespaceURI == rPr.namespaceURI) ORDER.indexOf(XmlDom.localNameOf(c)) else -1
            r < 0 || r > rank
        }
        rPr.insertBefore(e, next)
    }

    private fun create(like: Element, local: String): Element = DocxTextPatcher.create(like, local)

    private fun setVal(e: Element, name: String, value: String) =
        e.setAttributeNS(W_NS, "${e.prefix?.takeIf { it.isNotEmpty() } ?: "w"}:$name", value)

    private val COMMENT_MARKS = setOf("commentRangeStart", "commentRangeEnd", "commentReference")

    /** The children of CT_RPr, in the order of the schema; what is not here goes last. */
    private val ORDER = listOf(
        "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow",
        "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern",
        "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs",
        "em", "lang", "eastAsianLayout", "specVanish", "oMath",
    )
}
