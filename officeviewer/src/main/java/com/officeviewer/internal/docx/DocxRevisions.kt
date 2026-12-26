package com.officeviewer.internal.docx

import com.officeviewer.internal.docx.DocxTextPatcher.OBJECT
import com.officeviewer.internal.docx.DocxTextPatcher.W_NS
import com.officeviewer.internal.edit.TextDiff
import com.officeviewer.internal.edit.XmlDom
import org.w3c.dom.Element
import org.w3c.dom.Node

/** Who makes tracked changes, and when; [newId] gives ids no other annotation of the document has. */
internal class Reviser(val author: String, val date: String, val newId: () -> String)

/**
 * Tracked changes: writes edits as `w:ins` and `w:del` instead of making them, and accepts or rejects
 * those there are; [DocxFormatChanges] does so for formatting. Text that the same author added and then deletes is simply removed, as in Word.
 * As in [DocxTextPatcher], functions that return elements do not change those they are given.
 */
internal object DocxRevisions {
    val INSERTED = setOf("ins", "moveTo")
    val DELETED = setOf("del", "moveFrom")

    // ------------------------------------------------------------------ writing changes

    /** [DocxTextPatcher.setText], with what is typed and deleted kept as changes by [by]. */
    fun setText(p: Element, newText: String, by: Reviser): List<Element>? {
        val atoms = DocxTextPatcher.atoms(p) ?: return null
        val old = atoms.filter { it.ch != DocxTextPatcher.NONE }.map { it.ch }.toCharArray()
        val text = DocxTextPatcher.normalize(newText)
        if (String(old) == text) return emptyList()
        val match = TextDiff.diff(old, text)
        dropCrumbs(old, text, match)

        // The text with both: what is deleted, followed by what was typed for it.
        val both = StringBuilder()
        val from = ArrayList<Int>()
        val inserted = ArrayList<Boolean>()
        val deleted = ArrayList<Boolean>()
        fun put(ch: Char, source: Int, ins: Boolean, del: Boolean) {
            both.append(ch)
            from.add(source)
            inserted.add(ins)
            deleted.add(del)
        }
        var next = 0
        fun passTo(end: Int) {
            while (next < end) {
                // What is not text is never deleted by typing.
                put(old[next], next, ins = false, del = old[next] != OBJECT)
                next++
            }
        }
        for (j in text.indices) {
            if (match[j] >= 0) {
                passTo(match[j])
                put(text[j], next++, ins = false, del = false)
            } else if (text[j] != OBJECT) {
                passTo((j until text.length).firstOrNull { match[it] >= 0 }?.let { match[it] } ?: old.size)
                put(text[j], -1, ins = true, del = false)
            }
        }
        passTo(old.size)
        if (true !in inserted && true !in deleted) return emptyList()

        val out = if (true !in inserted) listOf(p.cloneNode(true) as Element)
        else DocxTextPatcher.setText(p, both.toString(), from.toIntArray()) ?: return null
        var at = 0
        for ((n, q) in out.withIndex()) {
            val length = DocxTextPatcher.textOf(q)?.length ?: return null
            for (r in ranges(inserted, at, at + length)) insert(q, r.first, r.last + 1, by)
            for (r in ranges(deleted, at, at + length).asReversed()) delete(q, r.first, r.last + 1, by)
            // The typed line end is the mark of the paragraph before it; the last one has the old mark.
            if (n < out.size - 1) setMark(q, "ins", by)
            at += length + 1
        }
        // Splitting may have changed the look of the paragraph the others are joined to again when it is rejected.
        if (out.size > 1) DocxFormatChanges.paragraph(p, out[survivor(out)], by)
        return out
    }

    /** Which of [paragraphs], that one was split into, gives its look to the whole when the splits are rejected. */
    fun survivor(paragraphs: List<Element>): Int = paragraphs.indexOfFirst { survives(it) }.let { if (it < 0) paragraphs.size - 1 else it }

    /** Whether anything is left in [p] once all changes in it are rejected. */
    fun survives(p: Element): Boolean {
        val changes = HashSet<Element>()
        fun visit(e: Element) {
            if (XmlDom.localNameOf(e).let { it in INSERTED || it in DELETED }) changes.add(e)
            for (c in XmlDom.childElements(e)) visit(c)
        }
        visit(p)
        return !DocxTextPatcher.isEmpty(if (changes.isEmpty()) p else resolve(p, changes, accept = false).paragraph)
    }

    /** Takes one or two letters that happen to be the same between two replaced stretches as replaced too. */
    private fun dropCrumbs(old: CharArray, text: String, match: IntArray) {
        var j = 0
        var lastOld = 0
        var replacedBefore = false
        while (j < text.length) {
            val typedFrom = j
            while (j < text.length && match[j] < 0) j++
            if (j == text.length) return
            val replaced = j > typedFrom && match[j] > lastOld
            val start = j
            do j++ while (j < text.length && match[j] == match[j - 1] + 1)
            val end = match[j - 1] + 1
            val nextMatch = (j until text.length).firstOrNull { match[it] >= 0 }
            val replacedAfter = (nextMatch ?: text.length) > j && (nextMatch?.let { match[it] } ?: old.size) > end
            if ((replaced || replacedBefore) && replacedAfter && j - start <= 2 && (start until j).all { text[it].isLetterOrDigit() }) {
                for (k in start until j) match[k] = -1
                replacedBefore = true
            } else {
                replacedBefore = false
            }
            lastOld = end
        }
    }

    /** Stretches of true in [flags] from [start] until [end], counted from [start]. */
    private fun ranges(flags: List<Boolean>, start: Int, end: Int): List<IntRange> {
        val out = ArrayList<IntRange>()
        var i = start
        while (i < end) {
            if (!flags[i]) {
                i++
                continue
            }
            val from = i
            while (i < end && flags[i]) i++
            out.add(from - start until i - start)
        }
        return out
    }

    /** Marks characters [from] until [to] of [p], in place, as added by [by]. */
    fun insert(p: Element, from: Int, to: Int, by: Reviser) {
        for (run in DocxRangePatcher.cut(p, from, to).orEmpty()) {
            if (XmlDom.localNameOf(run) != "r" || insertedBy(run, p) == by.author) continue
            val parent = run.parentNode as Element
            if (XmlDom.localNameOf(parent) == "ins") {
                // Typed amid what someone else added: theirs goes on after it.
                val head = parent.cloneNode(false) as Element
                setId(head, by.newId())
                while (parent.firstChild !== run) head.appendChild(parent.firstChild)
                if (head.firstChild != null) parent.parentNode.insertBefore(head, parent)
                parent.parentNode.insertBefore(run, parent)
                if (XmlDom.childElements(parent).isEmpty()) parent.parentNode.removeChild(parent)
            }
            // It is new, so it has no other look from before.
            XmlDom.firstChild(run, "rPr")?.let { rPr ->
                XmlDom.removeChildren(rPr, "rPrChange")
                if (XmlDom.childElements(rPr).isEmpty()) run.removeChild(rPr)
            }
            wrap(run, "ins", by)
        }
    }

    /** Marks characters [from] until [to] of [p], in place, as deleted by [by]; returns whether anything was. */
    fun delete(p: Element, from: Int, to: Int, by: Reviser): Boolean {
        val runs = DocxRangePatcher.cut(p, from, to).orEmpty().filter { XmlDom.localNameOf(it) == "r" }
        for (run in runs) {
            if (insertedBy(run, p) == by.author) {
                DocxTextPatcher.removeEmpty(run, p)
                continue
            }
            rename(run, "t", "delText")
            rename(run, "instrText", "delInstrText")
            wrap(run, "del", by)
        }
        return runs.isNotEmpty()
    }

    /** The author of the insertion [run] is in, or null when it is in none. */
    fun insertedBy(run: Element, p: Element): String? {
        var n: Node? = run.parentNode
        while (n is Element && n !== p) {
            if (XmlDom.localNameOf(n) == "ins") return authorOf(n)
            n = n.parentNode
        }
        return null
    }

    fun authorOf(change: Element): String = change.getAttributeNS(W_NS, "author")

    /** Puts [run] in a change [name] by [by]: one of theirs right beside it, else a new one. */
    private fun wrap(run: Element, name: String, by: Reviser) {
        fun mine(n: Node?) = (n as? Element)?.takeIf { XmlDom.localNameOf(it) == name && authorOf(it) == by.author }
        val before = mine(run.previousSibling)
        val after = mine(run.nextSibling)
        when {
            before != null -> before.appendChild(run)
            after != null -> after.insertBefore(run, after.firstChild)
            else -> {
                val change = change(run, name, by)
                run.parentNode.insertBefore(change, run)
                change.appendChild(run)
            }
        }
    }

    /** An empty change [name] by [by], with id [id] or a new one. */
    fun change(like: Element, name: String, by: Reviser, id: String? = null): Element {
        val e = DocxTextPatcher.create(like, name)
        setId(e, id?.takeIf { it.isNotEmpty() } ?: by.newId())
        set(e, "author", by.author)
        set(e, "date", by.date)
        return e
    }

    private fun setId(e: Element, id: String) = set(e, "id", id)

    private fun set(e: Element, name: String, value: String) =
        e.setAttributeNS(W_NS, "${e.prefix?.takeIf { it.isNotEmpty() } ?: "w"}:$name", value)

    /** Turns the [from] elements of [run] into [to]. */
    private fun rename(run: Element, from: String, to: String) {
        for (c in XmlDom.childElements(run, from)) {
            val e = DocxTextPatcher.create(c, to)
            while (c.firstChild != null) e.appendChild(c.firstChild)
            XmlDom.setXmlSpacePreserve(e)
            run.replaceChild(e, c)
        }
    }

    /** Gives changes in [paragraphs], in place, that have the same id as one before them another. */
    fun distinctIds(paragraphs: List<Element>, newId: () -> String) {
        val seen = HashSet<String>()
        fun visit(e: Element) {
            if (XmlDom.localNameOf(e).let { it in INSERTED || it in DELETED || it == "cellIns" || it == "cellDel" || it.endsWith("PrChange") }) {
                if (!seen.add(e.getAttributeNS(W_NS, "id"))) setId(e, newId())
            }
            for (c in XmlDom.childElements(e)) visit(c)
        }
        paragraphs.forEach { visit(it) }
    }

    // ------------------------------------------------------------------ paragraph marks

    private fun markProperties(p: Element): Element? = XmlDom.firstChild(p, "pPr")?.let { XmlDom.firstChild(it, "rPr") }

    /** The change [names] of the line end that closes [p], or null. */
    fun markChange(p: Element, names: Set<String>): Element? =
        markProperties(p)?.let { r -> XmlDom.childElements(r).firstOrNull { XmlDom.localNameOf(it) in names } }

    /** Marks the line end of [p], in place, as added or deleted by [by]. One that is deleted stays marked as added, if it was. */
    fun setMark(p: Element, name: String, by: Reviser) =
        putMark(p, listOfNotNull(markChange(p, INSERTED)?.takeIf { name in DELETED }, change(p, name, by)))

    private fun putMark(p: Element, changes: List<Element>) {
        var pPr = XmlDom.firstChild(p, "pPr")
        var rPr = markProperties(p)
        rPr?.let { r -> for (c in XmlDom.childElements(r)) if (XmlDom.localNameOf(c).let { it in INSERTED || it in DELETED }) r.removeChild(c) }
        if (changes.isNotEmpty()) {
            if (pPr == null) pPr = DocxTextPatcher.create(p, "pPr").also { p.insertBefore(it, p.firstChild) }
            if (rPr == null) {
                rPr = DocxTextPatcher.create(p, "rPr")
                pPr.insertBefore(rPr, XmlDom.firstChild(pPr, "sectPr") ?: XmlDom.firstChild(pPr, "pPrChange"))
            }
            val first = rPr.firstChild
            for (c in changes) rPr.insertBefore(c, first)
        }
        rPr?.let { DocxFormatChanges.dropEmpty(it) }
        pPr?.let { DocxFormatChanges.dropEmpty(it) }
    }

    /** [DocxTextPatcher.join]: the line end that is left is that of [second], with how it was marked. */
    fun join(first: Element, between: List<Element>, second: Element): Element {
        val out = DocxTextPatcher.join(first, between, second)
        val marks = markProperties(second)?.let { r ->
            XmlDom.childElements(r).filter { XmlDom.localNameOf(it).let { n -> n in INSERTED || n in DELETED } }.map { it.cloneNode(true) as Element }
        }
        putMark(out, marks.orEmpty())
        return out
    }

    /** Whether [p] holds nothing at all, deleted text included. */
    fun isBare(p: Element): Boolean =
        XmlDom.childElements(p).all { XmlDom.localNameOf(it).let { n -> n == "pPr" || n == "proofErr" || n in DocxTextPatcher.RANGE_ENDS } }

    // ------------------------------------------------------------------ accepting and rejecting

    /** A paragraph after its changes were resolved; it [joins] the next one when its line end is gone. */
    class Resolved(val paragraph: Element, val joins: Boolean)

    /** A copy of [p] with those of [changes] that are in it accepted, or rejected. */
    fun resolve(p: Element, changes: Set<Element>, accept: Boolean): Resolved {
        val copy = p.cloneNode(true) as Element
        val found = ArrayList<Element>()
        fun visit(a: Element, b: Element) {
            if (a in changes) found.add(b)
            val from = XmlDom.childElements(a)
            val to = XmlDom.childElements(b)
            for (i in from.indices) visit(from[i], to[i])
        }
        visit(p, copy)
        var joins = false
        // From the last, so that a change within another is done before it.
        for (e in found.asReversed()) {
            if (XmlDom.localNameOf(e) in DocxFormatChanges.NAMES) {
                DocxFormatChanges.resolve(e, accept)
                continue
            }
            val inserted = XmlDom.localNameOf(e) in INSERTED
            val stays = inserted == accept
            // What was in it may have been all there was, and have taken it along.
            val parent = e.parentNode as? Element ?: continue
            if (XmlDom.localNameOf(parent) == "rPr") {
                parent.removeChild(e)
                val pPr = parent.parentNode as Element
                DocxFormatChanges.dropEmpty(parent)
                DocxFormatChanges.dropEmpty(pPr)
                if (!stays) joins = true
            } else if (stays) {
                if (!inserted) restore(e)
                while (e.firstChild != null) parent.insertBefore(e.firstChild, e)
                parent.removeChild(e)
            } else {
                for (end in DocxTextPatcher.openRanges(e)) parent.insertBefore(end, e)
                DocxTextPatcher.removeEmpty(e, copy)
            }
        }
        return Resolved(copy, joins)
    }

    private fun restore(e: Element) {
        if (XmlDom.localNameOf(e) == "r") {
            rename(e, "delText", "t")
            rename(e, "delInstrText", "instrText")
        }
        for (c in XmlDom.childElements(e)) restore(c)
    }
}
