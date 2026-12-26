package com.officeviewer.internal.docx

import com.officeviewer.internal.edit.XmlDom
import org.w3c.dom.Element

/**
 * Tracked changes of formatting: properties (`w:rPr`, `w:pPr`) keep what they were in a `w:rPrChange` or
 * `w:pPrChange`. There is one for each run or paragraph, so it holds what there was before the first of
 * several changes, and names who made the last one. It goes when all is again as it was.
 *
 * Unlike most of [DocxTextPatcher], functions here change the elements they are given.
 */
internal object DocxFormatChanges {
    val NAMES = setOf("rPrChange", "pPrChange")

    /** What is in properties but is not formatting, or has changes of its own. */
    private val APART = mapOf(
        "rPrChange" to setOf("rPrChange", "ins", "del", "moveFrom", "moveTo"),
        "pPrChange" to setOf("pPrChange", "rPr", "sectPr"),
        "tblPrChange" to setOf("tblPrChange"),
        "tblPrExChange" to setOf("tblPrExChange"),
        "trPrChange" to setOf("trPrChange", "ins", "del"),
        "tcPrChange" to setOf("tcPrChange", "cellIns", "cellDel", "cellMerge"),
    )

    /** Keeps the look [run], in paragraph [p], had with properties [was]. What the author added themselves is new as a whole. */
    fun run(run: Element, was: Element?, p: Element, by: Reviser?) {
        if (was == null && XmlDom.firstChild(run, "rPr") == null) return
        val rPr = XmlDom.firstChild(run, "rPr") ?: DocxTextPatcher.create(run, "rPr").also { run.insertBefore(it, run.firstChild) }
        record(rPr, was, "rPrChange", by.takeIf { it == null || DocxRevisions.insertedBy(run, p) != it.author })
        dropEmpty(rPr)
    }

    /** Keeps how paragraph [was], and its text, looked in [now], the same one with other formatting. */
    fun look(was: Element, now: Element, by: Reviser?) {
        val before = runs(was)
        val after = runs(now)
        if (before.size == after.size) for (i in after.indices) run(after[i], XmlDom.firstChild(before[i], "rPr"), now, by)
        paragraph(was, now, by)
    }

    /** Keeps the properties of [was], and those of its mark, in paragraph [now]. */
    fun paragraph(was: Element, now: Element, by: Reviser?) {
        val before = XmlDom.firstChild(was, "pPr")
        val pPr = XmlDom.firstChild(now, "pPr")
            ?: if (before == null) return else DocxTextPatcher.create(now, "pPr").also { now.insertBefore(it, now.firstChild) }
        val markBefore = before?.let { XmlDom.firstChild(it, "rPr") }
        val mark = XmlDom.firstChild(pPr, "rPr") ?: markBefore?.let {
            DocxTextPatcher.create(pPr, "rPr").also { pPr.insertBefore(it, XmlDom.firstChild(pPr, "sectPr") ?: XmlDom.firstChild(pPr, "pPrChange")) }
        }
        if (mark != null) {
            record(mark, markBefore, "rPrChange", by)
            dropEmpty(mark)
        }
        record(pPr, before, "pPrChange", by)
        dropEmpty(pPr)
    }

    /** Makes the properties that rejecting gives [joined] back those that it gives [origin] back. */
    fun rebase(joined: Element, origin: Element, by: Reviser) {
        val from = original(origin)
        val now = original(joined)
        fun properties(p: Element) = XmlDom.firstChild(p, "pPr")
        fun mark(p: Element) = properties(p)?.let { XmlDom.firstChild(it, "rPr") }
        if (same(content(properties(from), "pPrChange"), content(properties(now), "pPrChange")) &&
            same(content(mark(from), "rPrChange"), content(mark(now), "rPrChange"))
        ) return
        properties(joined)?.let { XmlDom.removeChildren(it, "pPrChange") }
        mark(joined)?.let { XmlDom.removeChildren(it, "rPrChange") }
        paragraph(from, joined, by)
    }

    /** The properties of [p] alone, as they were before any change. */
    private fun original(p: Element): Element = DocxTextPatcher.emptied(p).also { q ->
        val pPr = XmlDom.firstChild(q, "pPr") ?: return@also
        XmlDom.firstChild(pPr, "pPrChange")?.let { resolve(it, accept = false) }
        XmlDom.firstChild(pPr, "rPr")?.let { XmlDom.firstChild(it, "rPrChange") }?.let { resolve(it, accept = false) }
    }

    /** Takes [change] out of the properties it is in; unless [accept], they are again what it kept. */
    fun resolve(change: Element, accept: Boolean) {
        val properties = change.parentNode as Element
        if (!accept) restore(properties, content(kept(change), XmlDom.localNameOf(change)), XmlDom.localNameOf(change))
        val around = properties.parentNode as? Element
        properties.removeChild(change)
        dropEmpty(properties)
        if (around != null && XmlDom.localNameOf(around) == "pPr") dropEmpty(around)
    }

    private fun record(now: Element, was: Element?, name: String, by: Reviser?) {
        val present = content(now, name)
        val before = content(was, name)
        if (same(before, present)) return
        val earlier = XmlDom.firstChild(now, name)
        if (earlier == null && by == null) return
        val original = if (earlier == null) before else content(kept(earlier), name)
        if (same(original.filter(::counts), present.filter(::counts))) {
            restore(now, original, name)
            earlier?.let { now.removeChild(it) }
            return
        }
        if (by == null) return
        val change = DocxRevisions.change(now, name, by, earlier?.getAttributeNS(DocxTextPatcher.W_NS, "id"))
        val old = DocxTextPatcher.create(now, name.removeSuffix("Change"))
        for (e in original) old.appendChild(e.cloneNode(true))
        change.appendChild(old)
        earlier?.let { now.removeChild(it) }
        now.appendChild(change)
    }

    private fun kept(change: Element) = XmlDom.firstChild(change, XmlDom.localNameOf(change).removeSuffix("Change"))

    private fun content(properties: Element?, name: String): List<Element> =
        properties?.let { XmlDom.childElements(it) }.orEmpty().filter { XmlDom.localNameOf(it) !in APART.getValue(name) }

    /** Bold and italic for complex scripts are only ever set along with the others. */
    private fun counts(e: Element) = XmlDom.localNameOf(e).let { it != "bCs" && it != "iCs" }

    private fun same(a: List<Element>, b: List<Element>) = a.size == b.size && a.all { x -> b.any { it.isEqualNode(x) } }

    private fun restore(properties: Element, original: List<Element>, name: String) {
        for (e in content(properties, name)) properties.removeChild(e)
        // The marks of a line end come before its formatting; all else that is apart comes after it.
        val next = XmlDom.childElements(properties).firstOrNull { name != "rPrChange" || XmlDom.localNameOf(it) == name }
        for (e in original) properties.insertBefore(e.cloneNode(true), next)
    }

    /** Removes [properties] when they say nothing; a table has to have them. */
    fun dropEmpty(properties: Element) {
        if (XmlDom.localNameOf(properties) != "tblPr" && XmlDom.childElements(properties).isEmpty()) properties.parentNode?.removeChild(properties)
    }

    private fun runs(p: Element): List<Element> {
        val out = ArrayList<Element>()
        fun visit(e: Element) {
            for (c in XmlDom.childElements(e)) if (XmlDom.localNameOf(c) == "r") out.add(c) else visit(c)
        }
        visit(p)
        return out
    }
}
