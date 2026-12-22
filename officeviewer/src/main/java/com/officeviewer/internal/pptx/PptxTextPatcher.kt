package com.officeviewer.internal.pptx

import com.officeviewer.internal.edit.XmlDom
import com.officeviewer.internal.xml.Xml
import org.w3c.dom.Attr
import org.w3c.dom.Document
import org.w3c.dom.Element
import org.w3c.dom.Node

/**
 * Surgical text editor for DrawingML text bodies (`p:txBody` of shapes, `a:txBody` of table cells).
 *
 * Text is exchanged as plain text: paragraphs are separated by `\n`, and a line break (`a:br`) also
 * reads as `\n`. A new text is applied by a character diff against the old one, so every kept
 * character stays in its own run with its `a:rPr`, typed characters take the formatting of the run
 * next to them, a new paragraph copies the `a:pPr` and `a:endParaRPr` of the paragraph it was typed in,
 * and paragraphs whose text did not change are kept as the very same elements. `a:bodyPr`, `a:lstStyle`
 * and anything that is not text are left alone.
 */
internal object PptxTextPatcher {
    const val A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
    const val P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"

    /** Above this many cells the diff of the changed middle gives up and replaces it whole. */
    private const val MAX_DIFF_CELLS = 1_000_000

    // ------------------------------------------------------------------ finding text bodies

    /** Element children as the reader sees them: `mc:AlternateContent` replaced by its chosen branch. */
    fun visibleChildren(parent: Element): List<Element> {
        val out = ArrayList<Element>()
        for (c in XmlDom.childElements(parent)) {
            if (XmlDom.localNameOf(c) == "AlternateContent") out.addAll(alternate(c)) else out.add(c)
        }
        return out
    }

    private fun alternate(ac: Element): List<Element> {
        for (c in XmlDom.childElements(ac, "Choice")) {
            val req = c.getAttribute("Requires").split(' ').filter { it.isNotBlank() }
            if (req.all { it in Xml.understood }) return visibleChildren(c)
        }
        return XmlDom.firstChild(ac, "Fallback")?.let { visibleChildren(it) } ?: emptyList()
    }

    private fun visibleChild(parent: Element?, name: String): Element? =
        parent?.let { p -> visibleChildren(p).firstOrNull { XmlDom.localNameOf(it) == name } }

    /** `p:cSld/p:spTree` of a slide or notes page. */
    fun spTree(doc: Document): Element? = visibleChild(visibleChild(doc.documentElement, "cSld"), "spTree")

    /** The element at [path] (see [com.officeviewer.model.SlideSource]) in the slide's shape tree. */
    fun locate(doc: Document, path: List<Int>): Element? {
        var cur = spTree(doc) ?: return null
        for (i in path) cur = visibleChildren(cur).getOrNull(i) ?: return null
        return cur
    }

    /** The `a:tc` at ([row], [col]) of the table in graphic frame [frame]. */
    fun tableCell(frame: Element, row: Int, col: Int): Element? {
        val tbl = visibleChild(visibleChild(visibleChild(frame, "graphic"), "graphicData"), "tbl") ?: return null
        val tr = visibleChildren(tbl).filter { XmlDom.localNameOf(it) == "tr" }.getOrNull(row) ?: return null
        return visibleChildren(tr).filter { XmlDom.localNameOf(it) == "tc" }.getOrNull(col)
    }

    /** The text body of a shape (`p:sp`) or table cell (`a:tc`), if it has one. */
    fun txBodyOf(owner: Element): Element? = visibleChild(owner, "txBody")

    /** The text body of [owner], made (empty) when it has none: `p:txBody` for a shape, `a:txBody` for a cell. */
    fun ensureTxBody(owner: Element): Element {
        txBodyOf(owner)?.let { return it }
        val doc = owner.ownerDocument
        val a = prefixOf(doc, A_NS, "a")
        val body = if (XmlDom.localNameOf(owner) == "tc") {
            doc.createElementNS(A_NS, "$a:txBody").also { owner.insertBefore(it, owner.firstChild) }
        } else {
            doc.createElementNS(owner.namespaceURI ?: P_NS, qualified(owner, "txBody")).also { tx ->
                // CT_Shape: nvSpPr, spPr, style?, txBody?, extLst?
                owner.insertBefore(tx, XmlDom.firstChild(owner, "extLst"))
            }
        }
        body.appendChild(doc.createElementNS(A_NS, "$a:bodyPr"))
        body.appendChild(doc.createElementNS(A_NS, "$a:lstStyle"))
        body.appendChild(doc.createElementNS(A_NS, "$a:p"))
        return body
    }

    /** The prefix [ns] is declared with on the root element, or [fallback]. */
    fun prefixOf(doc: Document, ns: String, fallback: String): String =
        doc.documentElement?.lookupPrefix(ns)?.takeIf { it.isNotEmpty() } ?: fallback

    // ------------------------------------------------------------------ reading

    private fun paragraphs(txBody: Element): List<Element> = XmlDom.childElements(txBody, "p")

    private fun runText(r: Element): String = XmlDom.firstChild(r, "t")?.textContent ?: ""

    /** The text of [txBody] as the editor shows it; "" for none. */
    fun textOf(txBody: Element?): String {
        txBody ?: return ""
        val sb = StringBuilder()
        paragraphs(txBody).forEachIndexed { i, p ->
            if (i > 0) sb.append('\n')
            for (c in XmlDom.childElements(p)) {
                when (XmlDom.localNameOf(c)) {
                    "r", "fld" -> sb.append(runText(c))
                    "br" -> sb.append('\n')
                }
            }
        }
        return sb.toString()
    }

    /** [text] with CR line ends made LF and control characters XML cannot hold removed. */
    fun normalize(text: String): String {
        val s = if ('\r' in text) text.replace("\r\n", "\n").replace('\r', '\n') else text
        return if (s.none { it < ' ' && it != '\n' && it != '\t' }) s else s.filter { it >= ' ' || it == '\n' || it == '\t' }
    }

    // ------------------------------------------------------------------ writing

    private const val TEXT = 0
    private const val BR = 1
    private const val PARA = 2

    /** One character of the old text: who holds it ([owner]: `a:r`, `a:fld` or `a:br`) and its paragraph. */
    private class Atom(val ch: Char, val kind: Int, val owner: Element?, val para: Int)

    /** A child of a paragraph that holds no text (math, ink…), kept before the atom at [anchor]. */
    private class Extra(val el: Element, val para: Int, val anchor: Int) {
        var placed = false
    }

    /** A character of the new text and the old atom it keeps (-1 when typed); [pos] is its place in the old text. */
    private class NewChar(val ch: Char, val src: Int, val pos: Int)

    private class NewPara(val chars: List<NewChar>, val terminator: NewChar?)

    /** Replaces the text of [txBody] with [newText] (see the class comment). */
    fun setText(txBody: Element, newText: String) {
        val text = normalize(newText)
        val oldParas = paragraphs(txBody)
        val atoms = ArrayList<Atom>()
        val extras = ArrayList<Extra>()
        val paraStart = IntArray(oldParas.size)
        val paraEnd = IntArray(oldParas.size)
        oldParas.forEachIndexed { pi, p ->
            paraStart[pi] = atoms.size
            for (c in XmlDom.childElements(p)) {
                when (XmlDom.localNameOf(c)) {
                    "pPr", "endParaRPr" -> Unit
                    "r", "fld" -> for (ch in runText(c)) atoms.add(Atom(ch, TEXT, c, pi))
                    "br" -> atoms.add(Atom('\n', BR, c, pi))
                    else -> extras.add(Extra(c, pi, atoms.size))
                }
            }
            paraEnd[pi] = atoms.size
            if (pi < oldParas.size - 1) atoms.add(Atom('\n', PARA, null, pi))
        }
        val old = CharArray(atoms.size) { atoms[it].ch }
        if (oldParas.isNotEmpty() && String(old) == text) return
        val match = diff(old, text)
        val kept = BooleanArray(atoms.size)
        for (src in match) if (src >= 0) kept[src] = true

        // Split the new text into paragraphs: at kept paragraph ends and at typed line ends.
        val newParas = ArrayList<NewPara>()
        var cur = ArrayList<NewChar>()
        var oldPos = 0
        for (j in text.indices) {
            val src = match[j]
            val nc = NewChar(text[j], src, if (src >= 0) src else oldPos)
            if (src >= 0) oldPos = src + 1
            val breaks = text[j] == '\n' && (src < 0 || atoms[src].kind == PARA)
            if (breaks) {
                newParas.add(NewPara(cur, nc))
                cur = ArrayList()
            } else {
                cur.add(nc)
            }
        }
        newParas.add(NewPara(cur, null))
        val endPos = oldPos

        fun paraAt(pos: Int): Int = when {
            oldParas.isEmpty() -> -1
            pos >= atoms.size -> oldParas.size - 1
            else -> atoms[pos].para
        }

        val doc = txBody.ownerDocument
        val reused = BooleanArray(oldParas.size)
        val built = ArrayList<Element>(newParas.size)
        val templates = IntArray(newParas.size)
        newParas.forEachIndexed { ni, np ->
            // Only the last paragraph can be empty with no line end: it starts after the last kept character.
            val start = (np.chars.firstOrNull() ?: np.terminator)?.pos ?: endPos
            val t = paraAt(start)
            templates[ni] = t
            // Unchanged: exactly the characters of old paragraph t, all kept.
            val unchanged = t >= 0 && !reused[t] && np.chars.size == paraEnd[t] - paraStart[t] &&
                np.chars.withIndex().all { (k, c) -> c.src == paraStart[t] + k } &&
                extras.none { it.para == t && it.placed }
            if (unchanged) {
                reused[t] = true
                extras.filter { it.para == t }.forEach { it.placed = true }
                built.add(oldParas[t])
            } else {
                built.add(buildParagraph(doc, np, t, oldParas, atoms, kept, extras, paraStart, paraEnd))
            }
        }
        // Children without text whose place was deleted go to the end of a paragraph made from theirs.
        for (x in extras) {
            if (x.placed) continue
            val target = built[templates.indexOfLast { it == x.para }.takeIf { it >= 0 } ?: (built.size - 1)]
            target.insertBefore(x.el.cloneNode(true), XmlDom.firstChild(target, "endParaRPr"))
            x.placed = true
        }

        val after = oldParas.lastOrNull()?.nextSibling
        for (p in oldParas) txBody.removeChild(p)
        for (p in built) txBody.insertBefore(p, after)
    }

    private fun buildParagraph(
        doc: Document,
        np: NewPara,
        t: Int,
        oldParas: List<Element>,
        atoms: List<Atom>,
        kept: BooleanArray,
        extras: List<Extra>,
        paraStart: IntArray,
        paraEnd: IntArray,
    ): Element {
        val template = oldParas.getOrNull(t)
        val qName = template?.nodeName ?: "${prefixOf(doc, A_NS, "a")}:p"
        val p = doc.createElementNS(A_NS, qName)
        template?.let { XmlDom.firstChild(it, "pPr") }?.let { p.appendChild(it.cloneNode(true)) }
        val endRPr = template?.let { XmlDom.firstChild(it, "endParaRPr") }

        // Who gives each typed character its formatting.
        val chars = np.chars
        val owners = arrayOfNulls<Element>(chars.size)
        for ((k, c) in chars.withIndex()) {
            if (c.src >= 0) owners[k] = atoms[c.src].owner
        }
        fun oldTextOwner(pos: Int): Element? {
            if (t < 0) return null
            val here = atoms.getOrNull(pos)
            if (here != null && here.kind == TEXT && here.para == t) return here.owner
            val before = atoms.getOrNull(pos - 1)
            if (before != null && before.kind == TEXT && before.para == t) return before.owner
            for (i in paraStart[t] until paraEnd[t]) if (atoms[i].kind == TEXT) return atoms[i].owner
            return null
        }
        for ((k, c) in chars.withIndex()) {
            if (c.src >= 0) continue
            // Typed over deleted text: take the formatting of what it replaces.
            val replaced = atoms.getOrNull(c.pos)?.takeIf { !kept[c.pos] && it.kind == TEXT && it.para == t }
            var owner: Element? = replaced?.owner
            if (owner == null) for (b in k - 1 downTo 0) {
                val prev = chars[b]
                if (prev.src >= 0 && atoms[prev.src].kind == BR) continue
                owner = owners[b]
                break
            }
            if (owner == null) {
                for (f in k + 1 until chars.size) {
                    val next = chars[f]
                    if (next.src >= 0 && atoms[next.src].kind == TEXT) {
                        owner = atoms[next.src].owner
                        break
                    }
                }
            }
            owners[k] = owner ?: oldTextOwner(c.pos)
        }

        fun placeExtras(beforeAtom: Int) {
            val para = atoms[beforeAtom].para
            for (x in extras) {
                if (!x.placed && x.para == para && x.anchor <= beforeAtom) {
                    p.appendChild(x.el.cloneNode(true))
                    x.placed = true
                }
            }
        }

        var k = 0
        while (k < chars.size) {
            val c = chars[k]
            if (c.src >= 0 && atoms[c.src].kind == BR) {
                placeExtras(c.src)
                p.appendChild(atoms[c.src].owner!!.cloneNode(true))
                k++
                continue
            }
            val owner = owners[k]
            val sb = StringBuilder()
            var e = k
            var firstKept = -1
            while (e < chars.size) {
                val ce = chars[e]
                if (ce.src >= 0 && atoms[ce.src].kind == BR) break
                if (owners[e] !== owner) break
                if (ce.src >= 0 && firstKept < 0) firstKept = ce.src
                sb.append(ce.ch)
                e++
            }
            if (firstKept >= 0) placeExtras(firstKept)
            p.appendChild(run(doc, owner, sb.toString(), endRPr))
            k = e
        }
        if (t >= 0 && chars.isNotEmpty()) {
            for (x in extras) {
                if (!x.placed && x.para == t && x.anchor <= paraEnd[t]) {
                    p.appendChild(x.el.cloneNode(true))
                    x.placed = true
                }
            }
        }
        endRPr?.let { p.appendChild(it.cloneNode(true)) }
        return p
    }

    /** A run holding [text], formatted as [owner] (an `a:r` or `a:fld`), or as [endRPr] when there is none. */
    private fun run(doc: Document, owner: Element?, text: String, endRPr: Element?): Element {
        if (owner != null && XmlDom.localNameOf(owner) == "r") {
            val r = owner.cloneNode(true) as Element
            val t = XmlDom.firstChild(r, "t") ?: doc.createElementNS(A_NS, qualified(r, "t")).also { r.appendChild(it) }
            t.textContent = text
            return r
        }
        if (owner != null && runText(owner) == text) return owner.cloneNode(true) as Element
        // A field whose text changed, or typed text with no run nearby, becomes a plain run.
        val proto = owner ?: endRPr
        val r = doc.createElementNS(A_NS, proto?.let { qualified(it, "r") } ?: "${prefixOf(doc, A_NS, "a")}:r")
        val rPrSource = if (owner != null) XmlDom.firstChild(owner, "rPr") else endRPr
        rPrSource?.let { src -> r.appendChild(copyAs(doc, src, qualified(r, "rPr"))) }
        r.appendChild(doc.createElementNS(A_NS, qualified(r, "t")).also { it.textContent = text })
        return r
    }

    /** [local] in the namespace prefix of [like]. */
    private fun qualified(like: Element, local: String): String =
        like.prefix?.takeIf { it.isNotEmpty() }?.let { "$it:$local" } ?: local

    /** A deep copy of [src] under the name [qName] (same namespace), attributes and children kept. */
    private fun copyAs(doc: Document, src: Element, qName: String): Element {
        val out = doc.createElementNS(src.namespaceURI ?: A_NS, qName)
        val attrs = src.attributes
        for (i in 0 until attrs.length) out.setAttributeNodeNS(attrs.item(i).cloneNode(true) as Attr)
        var c: Node? = src.firstChild
        while (c != null) {
            out.appendChild(c.cloneNode(true))
            c = c.nextSibling
        }
        return out
    }

    /**
     * For each character of [b], the index of the character of [a] it keeps, or -1 when it is new: a
     * longest common subsequence of the middle left once the common start and end are taken off.
     */
    internal fun diff(a: CharArray, b: String): IntArray {
        val n = a.size
        val m = b.length
        val out = IntArray(m) { -1 }
        var pre = 0
        while (pre < n && pre < m && a[pre] == b[pre]) {
            out[pre] = pre
            pre++
        }
        var suf = 0
        while (suf < n - pre && suf < m - pre && a[n - 1 - suf] == b[m - 1 - suf]) {
            out[m - 1 - suf] = n - 1 - suf
            suf++
        }
        val an = n - pre - suf
        val bm = m - pre - suf
        if (an == 0 || bm == 0 || an.toLong() * bm > MAX_DIFF_CELLS) return out
        // lcs[i * w + j]: longest common subsequence of a[pre + i ..] and b[pre + j ..] within the middle.
        val w = bm + 1
        val lcs = IntArray((an + 1) * w)
        for (i in an - 1 downTo 0) {
            for (j in bm - 1 downTo 0) {
                lcs[i * w + j] = if (a[pre + i] == b[pre + j]) {
                    lcs[(i + 1) * w + j + 1] + 1
                } else {
                    maxOf(lcs[(i + 1) * w + j], lcs[i * w + j + 1])
                }
            }
        }
        var i = 0
        var j = 0
        while (i < an && j < bm) {
            when {
                a[pre + i] == b[pre + j] -> {
                    out[pre + j] = pre + i
                    i++
                    j++
                }
                lcs[(i + 1) * w + j] >= lcs[i * w + j + 1] -> i++
                else -> j++
            }
        }
        return out
    }
}
