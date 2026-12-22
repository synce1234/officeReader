package com.officeviewer.internal.xlsx

import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.SheetBuilder
import com.officeviewer.internal.edit.OpcPatcher
import com.officeviewer.internal.edit.XmlDom
import org.w3c.dom.Document
import org.w3c.dom.Element

/** A comment change on one cell in final visual coordinates; a null [text] deletes the cell's comments. */
internal data class CommentChange(val text: String?, val author: String)

/**
 * Shared, lazily loaded package-level documents that several sheet patches may touch in one save
 * (`[Content_Types].xml`), plus the part names already handed out in this save.
 */
internal class PackageEdits(private val pkg: OpcPackage) {
    private var contentTypes: Document? = null
    var contentTypesChanged = false
    private val allocated = HashSet<String>()

    fun contentTypes(): Document? {
        if (contentTypes == null) contentTypes = pkg.bytes(CONTENT_TYPES)?.let { XmlDom.parse(it) }
        return contentTypes
    }

    fun serializedContentTypes(): ByteArray? = if (contentTypesChanged) contentTypes?.let { XmlDom.serialize(it) } else null

    /** First `prefix{n}suffix` (n >= 1) not present in the package nor handed out earlier in this save. */
    fun allocate(prefix: String, suffix: String): String {
        var n = 1
        while (true) {
            val name = "$prefix$n$suffix"
            if (!pkg.has(name) && allocated.add(name.lowercase())) return name
            n++
        }
    }

    /** Highest VML `o:idmap` block number used by any VML part of the package (or allocated in this save). */
    var maxIdMapBlock: Int = -1
        get() {
            if (field < 0) {
                field = 0
                for (name in pkg.partNames()) {
                    if (!name.endsWith(".vml", ignoreCase = true)) continue
                    val vml = pkg.bytes(name)?.toString(Charsets.UTF_8) ?: continue
                    field = maxOf(field, XlsxCommentsPatcher.maxIdMap(vml))
                }
            }
            return field
        }

    companion object {
        const val CONTENT_TYPES = "[Content_Types].xml"
    }
}

/** Result of patching one sheet's comment parts. */
internal class CommentsPatchResult(
    val parts: Map<String, ByteArray>,
    /** Relationship id of a newly created VML part that the worksheet must reference via `<legacyDrawing>`. */
    val legacyDrawingRelId: String?,
)

/**
 * Surgical editor for a worksheet's comment parts: classic notes (`xl/commentsN.xml`), Excel 365
 * threaded comments (`xl/threadedComments/threadedCommentN.xml`) and the VML note shapes (`xl/drawings/vmlDrawingN.vml`)
 * Excel needs to show a note. Only the entries of changed cells are touched; on a sheet without
 * comments the parts are created and registered in the sheet `.rels` and `[Content_Types].xml`.
 */
internal object XlsxCommentsPatcher {
    private const val REL_COMMENTS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
    private const val REL_VML = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing"
    private const val CT_COMMENTS = "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"
    private const val CT_VML = "application/vnd.openxmlformats-officedocument.vmlDrawing"
    private const val XMLNS_NS = "http://www.w3.org/2000/xmlns/"

    fun patch(
        pkg: OpcPackage,
        mainPart: String,
        sheetPart: String,
        rowOps: List<RowOp>,
        changes: Map<Long, CommentChange>,
        edits: PackageEdits,
    ): CommentsPatchResult {
        val out = LinkedHashMap<String, ByteArray>()
        var commentsPart = pkg.relByType(sheetPart, "/comments")
        val threadedPart = pkg.relByType(sheetPart, "/threadedComment")
        var vmlPart = pkg.relByType(sheetPart, "/vmlDrawing")

        var commentsDoc = commentsPart?.let { p -> pkg.bytes(p)?.let { XmlDom.parse(it) } }
        val threadedDoc = threadedPart?.let { p -> pkg.bytes(p)?.let { XmlDom.parse(it) } }
        var vml = vmlPart?.let { p -> pkg.bytes(p)?.toString(Charsets.UTF_8) }
        var commentsTouched = false
        var threadedTouched = false
        var vmlTouched = false

        if (rowOps.isNotEmpty()) {
            commentsDoc?.let { doc ->
                XmlDom.firstChild(doc.documentElement, "commentList")?.let { shiftRefs(it, "comment", rowOps) }
                commentsTouched = true
            }
            threadedDoc?.let { doc ->
                shiftRefs(doc.documentElement, "threadedComment", rowOps)
                threadedTouched = true
            }
            vml?.let { v ->
                val shifted = shiftVmlNotes(v, rowOps)
                if (shifted != v) {
                    vml = shifted
                    vmlTouched = true
                }
            }
        }

        var legacyRelId: String? = null
        if (changes.isNotEmpty()) {
            val needsNewNotes = changes.any { (k, ch) ->
                ch.text != null && !hasLegacy(commentsDoc, k) && !hasThreaded(threadedDoc, k)
            }
            var relsDoc: Document? = null
            fun sheetRels(): Document = relsDoc ?: run {
                val relsPath = OpcPatcher.relsPathFor(sheetPart)
                (pkg.bytes(relsPath)?.let { XmlDom.parse(it) } ?: newRelsDoc()).also { relsDoc = it }
            }
            val mainDir = mainPart.substringBeforeLast('/', "")
            val partsDir = if (mainDir.isEmpty()) "" else "$mainDir/"
            if (needsNewNotes && commentsDoc == null) {
                val name = edits.allocate("${partsDir}comments", ".xml")
                commentsPart = name
                commentsDoc = newCommentsDoc()
                addRelationship(sheetRels(), sheetPart, REL_COMMENTS, name)
                edits.contentTypes()?.let { ct ->
                    addOverride(ct, name, CT_COMMENTS)
                    edits.contentTypesChanged = true
                }
            }
            if (needsNewNotes && vml == null) {
                val name = edits.allocate("${partsDir}drawings/vmlDrawing", ".vml")
                vmlPart = name
                val block = edits.maxIdMapBlock + 1
                edits.maxIdMapBlock = block
                vml = newVml(block)
                legacyRelId = addRelationship(sheetRels(), sheetPart, REL_VML, name)
                edits.contentTypes()?.let { ct ->
                    if (ensureVmlDefault(ct, name)) edits.contentTypesChanged = true
                }
            }
            relsDoc?.let { out[OpcPatcher.relsPathFor(sheetPart)] = XmlDom.serialize(it) }

            for ((k, ch) in changes.toSortedMap()) {
                val row = XlsxSheetPatcher.keyRow(k)
                val col = XlsxSheetPatcher.keyCol(k)
                val ref = XlsxSheetPatcher.cellRef(row, col)
                val threadedItems = threadedDoc?.let { items(it.documentElement, "threadedComment", ref) }.orEmpty()
                val legacy = commentsDoc?.let { d -> XmlDom.firstChild(d.documentElement, "commentList")?.let { items(it, "comment", ref).firstOrNull() } }
                if (ch.text == null) {
                    for (t in threadedItems) t.parentNode.removeChild(t)
                    if (threadedItems.isNotEmpty()) threadedTouched = true
                    if (legacy != null) {
                        legacy.parentNode.removeChild(legacy)
                        commentsTouched = true
                    }
                    vml?.let { v ->
                        val removed = removeNoteShape(v, row, col)
                        if (removed != v) {
                            vml = removed
                            vmlTouched = true
                        }
                    }
                    continue
                }
                if (threadedItems.isNotEmpty()) {
                    val root = threadedItems.firstOrNull { !it.hasAttribute("parentId") } ?: threadedItems.first()
                    val textEl = XmlDom.firstChild(root, "text")
                        ?: XmlDom.createElement(root.ownerDocument, root.namespaceURI, root.prefix, "text").also { root.appendChild(it) }
                    textEl.textContent = ch.text
                    threadedTouched = true
                    if (legacy != null) {
                        setNoteText(legacy, authorOf(commentsDoc!!, legacy), ch.text)
                        commentsTouched = true
                    }
                    continue
                }
                if (legacy != null) {
                    setNoteText(legacy, authorOf(commentsDoc!!, legacy), ch.text)
                    commentsTouched = true
                    continue
                }
                val doc = commentsDoc ?: continue
                addNote(doc, ref, row, col, ch.author, ch.text)
                commentsTouched = true
                vml?.let {
                    vml = addNoteShape(it, row, col)
                    vmlTouched = true
                }
            }
        }

        if (commentsTouched) commentsPart?.let { p -> commentsDoc?.let { out[p] = XmlDom.serialize(it) } }
        if (threadedTouched) threadedPart?.let { p -> threadedDoc?.let { out[p] = XmlDom.serialize(it) } }
        if (vmlTouched || (legacyRelId != null && vml != null)) vmlPart?.let { p -> vml?.let { out[p] = it.toByteArray(Charsets.UTF_8) } }
        return CommentsPatchResult(out, legacyRelId)
    }

    // ---------------------------------------------------------------------- comments.xml

    private fun items(container: Element, tag: String, ref: String): List<Element> =
        XmlDom.childElements(container, tag).filter { it.getAttribute("ref").equals(ref, ignoreCase = true) }

    private fun hasLegacy(doc: Document?, key: Long): Boolean {
        val list = doc?.let { XmlDom.firstChild(it.documentElement, "commentList") } ?: return false
        return items(list, "comment", refOf(key)).isNotEmpty()
    }

    private fun hasThreaded(doc: Document?, key: Long): Boolean =
        doc != null && items(doc.documentElement, "threadedComment", refOf(key)).isNotEmpty()

    private fun refOf(key: Long) = XlsxSheetPatcher.cellRef(XlsxSheetPatcher.keyRow(key), XlsxSheetPatcher.keyCol(key))

    private fun shiftRefs(container: Element, tag: String, rowOps: List<RowOp>) {
        for (op in rowOps) {
            for (item in XmlDom.childElements(container, tag)) {
                val (r, c) = SheetBuilder.parseRef(item.getAttribute("ref")) ?: continue
                val nr = XlsxSheetPatcher.shiftPointRow(r, op.at, op.delta)
                if (nr == null) container.removeChild(item) else item.setAttribute("ref", XlsxSheetPatcher.cellRef(nr, c))
            }
        }
    }

    private fun newCommentsDoc(): Document = XmlDom.parse(
        """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<comments xmlns="${XmlDom.SSML_NS}"><authors/><commentList/></comments>""".toByteArray(),
    )

    private fun newRelsDoc(): Document = XmlDom.parse(
        """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${XmlDom.PKG_REL_NS}"/>""".toByteArray(),
    )

    private fun authorOf(doc: Document, comment: Element): String {
        val id = comment.getAttribute("authorId").toIntOrNull() ?: return ""
        val authors = XmlDom.firstChild(doc.documentElement, "authors") ?: return ""
        return XmlDom.childElements(authors, "author").getOrNull(id)?.textContent.orEmpty()
    }

    private fun authorIndex(doc: Document, author: String): Int {
        val root = doc.documentElement
        val authors = XmlDom.firstChild(root, "authors")
            ?: XmlDom.createElement(doc, root.namespaceURI, root.prefix, "authors").also { root.insertBefore(it, root.firstChild) }
        val list = XmlDom.childElements(authors, "author")
        val found = list.indexOfFirst { it.textContent == author }
        if (found >= 0) return found
        val el = XmlDom.createElement(doc, root.namespaceURI, root.prefix, "author")
        el.textContent = author
        authors.appendChild(el)
        return list.size
    }

    private fun addNote(doc: Document, ref: String, row: Int, col: Int, author: String, text: String) {
        val root = doc.documentElement
        val list = XmlDom.firstChild(root, "commentList")
            ?: XmlDom.createElement(doc, root.namespaceURI, root.prefix, "commentList").also { el ->
                val after = XmlDom.firstChild(root, "authors")
                root.insertBefore(el, after?.nextSibling)
            }
        val authorId = authorIndex(doc, author)
        val comment = XmlDom.createElement(doc, root.namespaceURI, root.prefix, "comment")
        comment.setAttribute("ref", ref)
        comment.setAttribute("authorId", authorId.toString())
        // Keep the list in row-major order like Excel writes it.
        val before = XmlDom.childElements(list, "comment").firstOrNull { other ->
            val (r, c) = SheetBuilder.parseRef(other.getAttribute("ref")) ?: return@firstOrNull false
            r > row || (r == row && c > col)
        }
        list.insertBefore(comment, before)
        setNoteText(comment, author, text)
    }

    /** Replaces a note's rich text with Excel's layout: a bold "Author:" run, then the body. */
    private fun setNoteText(comment: Element, author: String, text: String) {
        val doc = comment.ownerDocument
        val ns = comment.namespaceURI
        val prefix = comment.prefix
        val textEl = XmlDom.firstChild(comment, "text")
            ?: XmlDom.createElement(doc, ns, prefix, "text").also { comment.insertBefore(it, comment.firstChild) }
        while (textEl.firstChild != null) textEl.removeChild(textEl.firstChild)
        fun run(value: String, bold: Boolean) {
            val r = XmlDom.createElement(doc, ns, prefix, "r")
            val rPr = XmlDom.createElement(doc, ns, prefix, "rPr")
            if (bold) rPr.appendChild(XmlDom.createElement(doc, ns, prefix, "b"))
            rPr.appendChild(XmlDom.createElement(doc, ns, prefix, "sz").apply { setAttribute("val", "9") })
            rPr.appendChild(XmlDom.createElement(doc, ns, prefix, "color").apply { setAttribute("indexed", "81") })
            rPr.appendChild(XmlDom.createElement(doc, ns, prefix, "rFont").apply { setAttribute("val", "Tahoma") })
            rPr.appendChild(XmlDom.createElement(doc, ns, prefix, "family").apply { setAttribute("val", "2") })
            r.appendChild(rPr)
            val t = XmlDom.createElement(doc, ns, prefix, "t")
            t.textContent = value
            XmlDom.setXmlSpacePreserve(t)
            r.appendChild(t)
            textEl.appendChild(r)
        }
        if (author.isNotBlank()) {
            run("$author:", bold = true)
            run("\n$text", bold = false)
        } else {
            run(text, bold = false)
        }
    }

    // ---------------------------------------------------------------------- rels & content types

    /** Adds a relationship from [ownerPart] to [targetPart] and returns its new unique id. */
    private fun addRelationship(relsDoc: Document, ownerPart: String, type: String, targetPart: String): String {
        val root = relsDoc.documentElement
        val used = XmlDom.childElements(root, "Relationship").mapTo(HashSet()) { it.getAttribute("Id") }
        var n = used.size + 1
        while ("rId$n" in used) n++
        val id = "rId$n"
        val el = relsDoc.createElementNS(root.namespaceURI ?: XmlDom.PKG_REL_NS, if (root.prefix.isNullOrEmpty()) "Relationship" else "${root.prefix}:Relationship")
        el.setAttribute("Id", id)
        el.setAttribute("Type", type)
        el.setAttribute("Target", relativeTarget(ownerPart.substringBeforeLast('/', ""), targetPart))
        root.appendChild(el)
        return id
    }

    /** Relative path from [fromDir] to [target], both package paths without a leading slash. */
    internal fun relativeTarget(fromDir: String, target: String): String {
        val from = fromDir.split('/').filter { it.isNotEmpty() }
        val to = target.trimStart('/').split('/').filter { it.isNotEmpty() }
        var common = 0
        while (common < from.size && common < to.size - 1 && from[common] == to[common]) common++
        val sb = StringBuilder()
        repeat(from.size - common) { sb.append("../") }
        sb.append(to.drop(common).joinToString("/"))
        return sb.toString()
    }

    private fun addOverride(ct: Document, part: String, contentType: String) {
        val root = ct.documentElement
        val name = "/" + part.trimStart('/')
        if (XmlDom.childElements(root, "Override").any { it.getAttribute("PartName").equals(name, ignoreCase = true) }) return
        val el = ct.createElementNS(root.namespaceURI ?: XmlDom.CONTENT_TYPES_NS, if (root.prefix.isNullOrEmpty()) "Override" else "${root.prefix}:Override")
        el.setAttribute("PartName", name)
        el.setAttribute("ContentType", contentType)
        root.appendChild(el)
    }

    /** Makes sure [part] resolves to the VML content type; returns true if `[Content_Types].xml` changed. */
    private fun ensureVmlDefault(ct: Document, part: String): Boolean {
        val root = ct.documentElement
        val name = "/" + part.trimStart('/')
        if (XmlDom.childElements(root, "Override").any { it.getAttribute("PartName").equals(name, ignoreCase = true) }) return false
        if (XmlDom.childElements(root, "Default").any { it.getAttribute("Extension").equals("vml", ignoreCase = true) }) return false
        val el = ct.createElementNS(root.namespaceURI ?: XmlDom.CONTENT_TYPES_NS, if (root.prefix.isNullOrEmpty()) "Default" else "${root.prefix}:Default")
        el.setAttribute("Extension", "vml")
        el.setAttribute("ContentType", CT_VML)
        // Defaults precede Overrides by convention.
        root.insertBefore(el, XmlDom.childElements(root, "Override").firstOrNull())
        return true
    }

    // ---------------------------------------------------------------------- worksheet <legacyDrawing>

    private val AFTER_LEGACY_DRAWING = setOf(
        "legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst",
    )

    /** Adds `<legacyDrawing r:id="[relId]"/>` at its schema position unless the worksheet already has one. */
    fun ensureLegacyDrawing(sheetBytes: ByteArray, relId: String): ByteArray {
        val doc = XmlDom.parse(sheetBytes)
        val root = doc.documentElement ?: return sheetBytes
        if (XmlDom.firstChild(root, "legacyDrawing") != null) return sheetBytes
        var prefix = root.lookupPrefix(XmlDom.REL_NS)
        if (prefix == null) {
            prefix = "r"
            root.setAttributeNS(XMLNS_NS, "xmlns:r", XmlDom.REL_NS)
        }
        val el = XmlDom.createElement(doc, root.namespaceURI, root.prefix, "legacyDrawing")
        el.setAttributeNS(XmlDom.REL_NS, "$prefix:id", relId)
        val before = XmlDom.childElements(root).firstOrNull { XmlDom.localNameOf(it) in AFTER_LEGACY_DRAWING }
        root.insertBefore(el, before)
        return XmlDom.serialize(doc)
    }

    // ---------------------------------------------------------------------- VML (edited as text: Excel's VML is not always well-formed XML)

    private val SHAPE = Regex("<v:shape\\b[\\s\\S]*?</v:shape>")
    private val NOTE = Regex("ObjectType\\s*=\\s*[\"']Note[\"']")
    private val ROW = Regex("(<x:Row>)\\s*(\\d+)\\s*(</x:Row>)")
    private val COLUMN = Regex("<x:Column>\\s*(\\d+)\\s*</x:Column>")
    private val ANCHOR = Regex("(<x:Anchor>)([^<]*)(</x:Anchor>)")
    private val SHAPE_ID = Regex("id\\s*=\\s*[\"']_x0000_s(\\d+)[\"']")
    private val IDMAP = Regex("<o:idmap\\b[^>]*\\bdata\\s*=\\s*[\"']([^\"']*)[\"']")

    internal fun maxIdMap(vml: String): Int =
        IDMAP.findAll(vml).flatMap { m -> m.groupValues[1].split(',').mapNotNull { it.trim().toIntOrNull() } }.maxOrNull() ?: 0

    private fun noteCell(shape: String): Pair<Int, Int>? {
        if (!NOTE.containsMatchIn(shape)) return null
        val r = ROW.find(shape)?.groupValues?.get(2)?.toIntOrNull() ?: return null
        val c = COLUMN.find(shape)?.groupValues?.get(1)?.toIntOrNull() ?: return null
        return r to c
    }

    /** Moves note shapes with their cells; a note on a deleted row is dropped along with its comment. */
    internal fun shiftVmlNotes(vml: String, rowOps: List<RowOp>): String = SHAPE.replace(vml) { m ->
        val shape = m.value
        val (row0, _) = noteCell(shape) ?: return@replace shape
        var row: Int? = row0
        for (op in rowOps) row = row?.let { XlsxSheetPatcher.shiftPointRow(it, op.at, op.delta) }
        if (row == null) return@replace ""
        val withRow = ROW.replace(shape) { r -> "${r.groupValues[1]}$row${r.groupValues[3]}" }
        ANCHOR.replace(withRow) { a ->
            val raw = a.groupValues[2]
            val nums = raw.split(',').map { it.trim().toIntOrNull() }
            if (nums.size != 8 || nums.any { it == null }) return@replace a.value
            val v = nums.map { it!! }.toMutableList()
            for (op in rowOps) {
                val top = XlsxSheetPatcher.shiftAnchorRow(v[2], op.at, op.delta)
                v[6] = maxOf(top, XlsxSheetPatcher.shiftAnchorRow(v[6], op.at, op.delta))
                v[2] = top
            }
            val lead = raw.substring(0, raw.length - raw.trimStart().length)
            "${a.groupValues[1]}$lead${v.joinToString(", ")}${a.groupValues[3]}"
        }
    }

    private fun removeNoteShape(vml: String, row: Int, col: Int): String =
        SHAPE.replace(vml) { m -> if (noteCell(m.value) == (row to col)) "" else m.value }

    private const val NOTE_SHAPETYPE = """<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">
  <v:stroke joinstyle="miter"/>
  <v:path gradientshapeok="t" o:connecttype="rect"/>
 </v:shapetype>"""

    private fun newVml(block: Int): String = """<xml xmlns:v="urn:schemas-microsoft-com:vml"
 xmlns:o="urn:schemas-microsoft-com:office:office"
 xmlns:x="urn:schemas-microsoft-com:office:excel">
 <o:shapelayout v:ext="edit">
  <o:idmap v:ext="edit" data="$block"/>
 </o:shapelayout>$NOTE_SHAPETYPE
</xml>"""

    private fun addNoteShape(vml: String, row: Int, col: Int): String {
        var doc = vml
        if (!doc.contains("_x0000_t202")) doc = insertBeforeClose(doc, NOTE_SHAPETYPE)
        val maxId = SHAPE_ID.findAll(doc).mapNotNull { it.groupValues[1].toIntOrNull() }.maxOrNull()
        val id = maxId?.plus(1) ?: (maxIdMap(doc) * 1024 + 1)
        val z = SHAPE.findAll(doc).count() + 1
        val top = maxOf(0, row - 1)
        val shape = """<v:shape id="_x0000_s$id" type="#_x0000_t202" style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:$z;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">
  <v:fill color2="#ffffe1"/>
  <v:shadow on="t" color="black" obscured="t"/>
  <v:path o:connecttype="none"/>
  <v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>
  <x:ClientData ObjectType="Note">
   <x:MoveWithCells/>
   <x:SizeWithCells/>
   <x:Anchor>${col + 1}, 15, $top, 10, ${col + 3}, 15, ${top + 4}, 4</x:Anchor>
   <x:AutoFill>False</x:AutoFill>
   <x:Row>$row</x:Row>
   <x:Column>$col</x:Column>
  </x:ClientData>
 </v:shape>"""
        return insertBeforeClose(doc, shape)
    }

    private fun insertBeforeClose(vml: String, fragment: String): String {
        val close = vml.lastIndexOf("</xml>")
        return if (close < 0) vml + fragment else vml.substring(0, close) + fragment + "\n" + vml.substring(close)
    }
}
