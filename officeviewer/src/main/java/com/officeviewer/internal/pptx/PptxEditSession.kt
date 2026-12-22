package com.officeviewer.internal.pptx

import com.officeviewer.OfficeReadException
import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.edit.EditCommand
import com.officeviewer.internal.edit.OpcPatcher
import com.officeviewer.internal.edit.SlideEditSession
import com.officeviewer.internal.edit.XmlDom
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.Presentation
import com.officeviewer.model.SlideSource
import org.w3c.dom.Document
import org.w3c.dom.Element
import java.io.File

/**
 * Surgical PPTX editing session backed by an immutable baseline copy ([workingFile]) of the source.
 *
 * Edits are kept as the new text of each changed text body (shapes and table cells of the slides'
 * own shape trees, and speaker's notes). Each change rebuilds the patched parts from the baseline,
 * lays them over the package (see [OpcPackage.setOverlay]) and reads the changed slide again, so the
 * viewer shows what will be saved. On save only those parts are written; every other part, and
 * every untouched element of a changed part, stays as it was.
 */
internal class PptxEditSession(private val workingFile: File) : SlideEditSession {

    override val format: OfficeFormat = OfficeFormat.PPTX

    override val suggestedMimeType: String = "application/vnd.openxmlformats-officedocument.presentationml.presentation"

    private val pkg = OpcPackage(workingFile)
    private val main: String
    private val parser: PptxParser

    override var document: Presentation
        private set

    init {
        try {
            main = pkg.mainPart() ?: throw OfficeReadException("Missing presentation part")
            parser = PptxParser(pkg, main)
            document = parser.parse()
        } catch (e: Throwable) {
            pkg.close()
            throw e
        }
    }

    /** A text body: of a shape at [path] ([row] < 0) or of the cell ([row], [col]) of the table there. */
    private data class TextKey(val slide: Int, val path: List<Int>, val row: Int, val col: Int)

    private val textEdits = LinkedHashMap<TextKey, String>()
    private val notesEdits = LinkedHashMap<Int, String>()
    private val baseTexts = HashMap<TextKey, String?>()
    private val baseNotes = HashMap<Int, String?>()

    // ------------------------------------------------------------------ text of shapes and cells

    override fun shapeText(slide: Int, source: SlideSource, row: Int, col: Int): String? {
        val key = keyOf(slide, source, row, col) ?: return null
        val base = baseText(key) ?: return null
        return textEdits[key] ?: base
    }

    override fun setShapeText(slide: Int, source: SlideSource, row: Int, col: Int, text: String): EditCommand? {
        val key = keyOf(slide, source, row, col) ?: return null
        val base = baseText(key) ?: return null
        val clean = PptxTextPatcher.normalize(text)
        val before = textEdits[key]
        if ((before ?: base) == clean) return null
        fun put(value: String?) {
            if (value == null || value == base) textEdits.remove(key) else textEdits[key] = value
            refresh(slide)
        }
        put(clean)
        return object : EditCommand {
            override fun undo() = put(before)
            override fun redo() = put(clean)
        }
    }

    private fun keyOf(slide: Int, source: SlideSource, row: Int, col: Int): TextKey? {
        val path = source.path
        if (!source.editable || path == null || slide !in document.slides.indices) return null
        val cell = row >= 0 && col >= 0
        return TextKey(slide, path, if (cell) row else -1, if (cell) col else -1)
    }

    private fun baseText(key: TextKey): String? {
        if (baseTexts.containsKey(key)) return baseTexts[key]
        val text = parser.slidePart(key.slide)?.let { originalDoc(it) }?.let { doc ->
            target(doc, key)?.let { PptxTextPatcher.textOf(PptxTextPatcher.txBodyOf(it)) }
        }
        baseTexts[key] = text
        return text
    }

    /** The element whose text body [key] names: a `p:sp`, or an `a:tc` of a table's graphic frame. */
    private fun target(doc: Document, key: TextKey): Element? {
        val el = PptxTextPatcher.locate(doc, key.path) ?: return null
        val name = XmlDom.localNameOf(el)
        return when {
            key.row >= 0 -> if (name == "graphicFrame") PptxTextPatcher.tableCell(el, key.row, key.col) else null
            name == "sp" -> el
            else -> null
        }
    }

    // ------------------------------------------------------------------ speaker's notes

    override fun notesText(slide: Int): String? {
        if (slide !in document.slides.indices) return null
        val base = baseNotesText(slide) ?: return null
        return notesEdits[slide] ?: base
    }

    override fun setNotes(slide: Int, text: String): EditCommand? {
        if (slide !in document.slides.indices) return null
        val base = baseNotesText(slide) ?: return null
        val clean = PptxTextPatcher.normalize(text)
        val before = notesEdits[slide]
        if ((before ?: base) == clean) return null
        fun put(value: String?) {
            if (value == null || value == base) notesEdits.remove(slide) else notesEdits[slide] = value
            refresh(slide)
        }
        put(clean)
        return object : EditCommand {
            override fun undo() = put(before)
            override fun redo() = put(clean)
        }
    }

    private fun baseNotesText(slide: Int): String? {
        if (baseNotes.containsKey(slide)) return baseNotes[slide]
        val text = parser.slidePart(slide)?.let { part ->
            val notesPart = originalRelTarget(part, REL_NOTES_SLIDE)?.takeIf { pkg.hasOriginal(it) }
            if (notesPart == null) {
                ""
            } else {
                originalDoc(notesPart)?.let { doc -> PptxTextPatcher.textOf(notesBody(doc)?.let { PptxTextPatcher.txBodyOf(it) }) }
            }
        }
        baseNotes[slide] = text
        return text
    }

    /** The first body placeholder shape of a notes page, as the reader finds it. */
    private fun notesBody(doc: Document): Element? {
        fun find(parent: Element): Element? {
            for (c in PptxTextPatcher.visibleChildren(parent)) {
                if (XmlDom.localNameOf(c) == "sp" && placeholderType(c) == "body") return c
                find(c)?.let { return it }
            }
            return null
        }
        return PptxTextPatcher.spTree(doc)?.let { find(it) }
    }

    private fun placeholderType(sp: Element): String? {
        val nv = XmlDom.firstChild(sp, "nvSpPr") ?: return null
        val ph = XmlDom.firstChild(XmlDom.firstChild(nv, "nvPr") ?: return null, "ph") ?: return null
        return ph.getAttribute("type").ifEmpty { "body" }
    }

    // ------------------------------------------------------------------ building the patched parts

    /** Re-lays the patched parts over the package and reads [slide] again. */
    private fun refresh(slide: Int) {
        pkg.setOverlay(buildParts())
        val updated = parser.slide(slide) ?: return
        val slides = document.slides.toMutableList()
        slides[slide] = updated
        document = Presentation(document.format, document.widthEmu, document.heightEmu, slides)
    }

    override fun writeTo(target: File) {
        OpcPatcher.patch(workingFile, target, modifiedParts = buildParts())
    }

    override fun close() {
        pkg.close()
    }

    /** Every part the current edits change or add, built from the baseline. */
    internal fun buildParts(): Map<String, ByteArray> {
        val out = LinkedHashMap<String, ByteArray>()
        val b = Build()
        for ((slide, edits) in textEdits.entries.groupBy { it.key.slide }) {
            val part = parser.slidePart(slide) ?: continue
            val doc = originalDoc(part) ?: continue
            for ((key, text) in edits) {
                val owner = target(doc, key) ?: continue
                PptxTextPatcher.setText(PptxTextPatcher.ensureTxBody(owner), text)
            }
            out[part] = XmlDom.serialize(doc)
        }
        for ((slide, text) in notesEdits) {
            val slidePart = parser.slidePart(slide) ?: continue
            val notesPart = originalRelTarget(slidePart, REL_NOTES_SLIDE)?.takeIf { pkg.hasOriginal(it) }
            if (notesPart != null) {
                val doc = originalDoc(notesPart) ?: continue
                val sp = notesBody(doc) ?: addNotesBody(doc)
                PptxTextPatcher.setText(PptxTextPatcher.ensureTxBody(sp), text)
                out[notesPart] = XmlDom.serialize(doc)
            } else if (text.isNotEmpty()) {
                addNotesSlide(b, out, slidePart, text)
            }
        }
        b.flush(out)
        return out
    }

    /** Package-level documents and part names shared by one [buildParts]. */
    private inner class Build {
        private val rels = LinkedHashMap<String, Document>()
        private var contentTypes: Document? = null
        private var presentation: Document? = null
        private val allocated = HashSet<String>()
        var notesMaster: String? = null

        /** The `.rels` of [part] as the baseline has it (or empty), to be written by [flush]. */
        fun relsOf(part: String): Document = rels.getOrPut(part) {
            pkg.originalBytes(OpcPatcher.relsPathFor(part))?.let { XmlDom.parse(it) } ?: OpcPatcher.emptyRelationships()
        }

        fun contentTypes(): Document = contentTypes
            ?: (pkg.originalBytes(OpcPatcher.CONTENT_TYPES)?.let { XmlDom.parse(it) } ?: throw IllegalStateException("No [Content_Types].xml"))
                .also { contentTypes = it }

        fun presentation(): Document = presentation
            ?: (originalDoc(main) ?: throw IllegalStateException("No $main")).also { presentation = it }

        /** First `prefix{n}suffix` (n >= 1) the baseline does not hold and this build has not handed out. */
        fun allocate(prefix: String, suffix: String): String {
            var n = 1
            while (true) {
                val name = "$prefix$n$suffix"
                if (!pkg.hasOriginal(name) && allocated.add(name.lowercase())) return name
                n++
            }
        }

        fun flush(out: MutableMap<String, ByteArray>) {
            for ((part, doc) in rels) out[OpcPatcher.relsPathFor(part)] = XmlDom.serialize(doc)
            contentTypes?.let { out[OpcPatcher.CONTENT_TYPES] = XmlDom.serialize(it) }
            presentation?.let { out[main] = XmlDom.serialize(it) }
        }
    }

    /** Makes a notes page holding [text] for [slidePart], and the notes master if the file has none. */
    private fun addNotesSlide(b: Build, out: MutableMap<String, ByteArray>, slidePart: String, text: String) {
        val master = notesMaster(b, out)
        val notesPart = b.allocate("ppt/notesSlides/notesSlide", ".xml")
        val doc = XmlDom.parse(NOTES_SLIDE_XML.toByteArray())
        val sp = notesBody(doc) ?: return
        PptxTextPatcher.setText(PptxTextPatcher.ensureTxBody(sp), text)
        out[notesPart] = XmlDom.serialize(doc)
        val notesRels = b.relsOf(notesPart)
        OpcPatcher.addRelationship(notesRels, notesPart, REL_NOTES_MASTER, master)
        OpcPatcher.addRelationship(notesRels, notesPart, REL_SLIDE, slidePart)
        OpcPatcher.addRelationship(b.relsOf(slidePart), slidePart, REL_NOTES_SLIDE, notesPart)
        OpcPatcher.addContentTypeOverride(b.contentTypes(), notesPart, CT_NOTES_SLIDE)
    }

    /** The notes master part, made with its own copy of the slide master's theme when the file has none. */
    private fun notesMaster(b: Build, out: MutableMap<String, ByteArray>): String {
        b.notesMaster?.let { return it }
        originalRelTarget(main, REL_NOTES_MASTER)?.takeIf { pkg.hasOriginal(it) }?.let { existing ->
            b.notesMaster = existing
            return existing
        }

        val master = b.allocate("ppt/notesMasters/notesMaster", ".xml")
        b.notesMaster = master
        out[master] = NOTES_MASTER_XML.toByteArray()
        val ct = b.contentTypes()
        OpcPatcher.addContentTypeOverride(ct, master, CT_NOTES_MASTER)
        val themeSource = originalRelTarget(main, REL_SLIDE_MASTER)?.let { originalRelTarget(it, REL_THEME) }
            ?: originalRelTarget(main, REL_THEME)
        themeSource?.let { pkg.originalBytes(it) }?.let { bytes ->
            val theme = b.allocate("ppt/theme/theme", ".xml")
            out[theme] = bytes
            OpcPatcher.addRelationship(b.relsOf(master), master, REL_THEME, theme)
            OpcPatcher.addContentTypeOverride(ct, theme, CT_THEME)
        }
        val relId = OpcPatcher.addRelationship(b.relsOf(main), main, REL_NOTES_MASTER, master)
        addNotesMasterId(b.presentation(), relId)
        return master
    }

    /** Adds `p:notesMasterIdLst/p:notesMasterId` (just after `p:sldMasterIdLst`, as CT_Presentation orders them). */
    private fun addNotesMasterId(doc: Document, relId: String) {
        val root = doc.documentElement
        val p = root.prefix?.takeIf { it.isNotEmpty() }?.let { "$it:" } ?: ""
        val ns = root.namespaceURI ?: PptxTextPatcher.P_NS
        val list = XmlDom.firstChild(root, "notesMasterIdLst") ?: doc.createElementNS(ns, "${p}notesMasterIdLst").also { lst ->
            root.insertBefore(lst, XmlDom.firstChild(root, "sldMasterIdLst")?.nextSibling ?: root.firstChild)
        }
        val r = PptxTextPatcher.prefixOf(doc, XmlDom.REL_NS, "r")
        if (root.lookupNamespaceURI(r) == null) root.setAttributeNS(XMLNS_NS, "xmlns:$r", XmlDom.REL_NS)
        val id = doc.createElementNS(ns, "${p}notesMasterId")
        id.setAttributeNS(XmlDom.REL_NS, "$r:id", relId)
        list.appendChild(id)
    }

    /** Appends an empty body placeholder to a notes page that has none. */
    private fun addNotesBody(doc: Document): Element {
        val tree = PptxTextPatcher.spTree(doc) ?: throw IllegalStateException("Notes page without a shape tree")
        val fragment = XmlDom.parse(NOTES_BODY_XML.toByteArray()).documentElement
        val sp = doc.importNode(XmlDom.firstChild(fragment, "sp"), true) as Element
        var maxId = 0
        val all = doc.getElementsByTagNameNS(PptxTextPatcher.P_NS, "cNvPr")
        for (i in 0 until all.length) maxId = maxOf(maxId, (all.item(i) as Element).getAttribute("id").toIntOrNull() ?: 0)
        XmlDom.firstChild(XmlDom.firstChild(sp, "nvSpPr")!!, "cNvPr")!!.setAttribute("id", (maxId + 1).toString())
        tree.insertBefore(sp, XmlDom.firstChild(tree, "extLst"))
        return sp
    }

    // ------------------------------------------------------------------ baseline access

    private fun originalDoc(part: String): Document? = pkg.originalBytes(part)?.let { XmlDom.parse(it) }

    /** The baseline target of [part]'s first relationship of type [type], as a package path. */
    private fun originalRelTarget(part: String, type: String): String? {
        val doc = pkg.originalBytes(OpcPatcher.relsPathFor(part))?.let { XmlDom.parse(it) } ?: return null
        val rel = XmlDom.childElements(doc.documentElement, "Relationship").firstOrNull {
            it.getAttribute("Type") == type && !it.getAttribute("TargetMode").equals("External", ignoreCase = true)
        } ?: return null
        return OpcPackage.resolve(part.trimStart('/').substringBeforeLast('/', ""), rel.getAttribute("Target"))
    }

    private companion object {
        const val XMLNS_NS = "http://www.w3.org/2000/xmlns/"
        const val REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        const val REL_NOTES_SLIDE = "$REL/notesSlide"
        const val REL_NOTES_MASTER = "$REL/notesMaster"
        const val REL_SLIDE = "$REL/slide"
        const val REL_SLIDE_MASTER = "$REL/slideMaster"
        const val REL_THEME = "$REL/theme"
        const val CT_NOTES_SLIDE = "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"
        const val CT_NOTES_MASTER = "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"
        const val CT_THEME = "application/vnd.openxmlformats-officedocument.theme+xml"

        const val NS = """xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" """ +
            """xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" """ +
            """xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main""""

        const val GROUP = """<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>""" +
            """<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>"""

        const val NOTES_BODY_SP = """<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/>""" +
            """<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>""" +
            """<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>"""

        const val NOTES_BODY_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:notes $NS>$NOTES_BODY_SP</p:notes>"""

        /** A notes page with the slide image and an empty notes body, as PowerPoint makes them. */
        const val NOTES_SLIDE_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>""" +
            """<p:notes $NS><p:cSld><p:spTree>$GROUP""" +
            """<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/>""" +
            """<p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr>""" +
            """<p:spPr/></p:sp>$NOTES_BODY_SP""" +
            """</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>"""

        /** A minimal notes master for a portrait 7.5 x 10 inch notes page: slide image above, notes below. */
        const val NOTES_MASTER_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>""" +
            """<p:notesMaster $NS><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>$GROUP""" +
            """<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/>""" +
            """<p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr>""" +
            """<p:spPr><a:xfrm><a:off x="1143000" y="685800"/><a:ext cx="4572000" cy="3429000"/></a:xfrm>""" +
            """<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="12700"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln></p:spPr></p:sp>""" +
            """<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/>""" +
            """<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" sz="quarter" idx="3"/></p:nvPr></p:nvSpPr>""" +
            """<p:spPr><a:xfrm><a:off x="685800" y="4343400"/><a:ext cx="5486400" cy="4114800"/></a:xfrm>""" +
            """<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>""" +
            """<p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0"/><a:lstStyle/>""" +
            """<a:p><a:pPr lvl="0"/><a:r><a:rPr lang="en-US"/><a:t>Click to edit Master text styles</a:t></a:r></a:p></p:txBody></p:sp>""" +
            """</p:spTree></p:cSld>""" +
            """<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" """ +
            """accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>""" +
            """<p:notesStyle><a:lvl1pPr marL="0" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1">""" +
            """<a:defRPr sz="1200" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill>""" +
            """<a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl1pPr></p:notesStyle>""" +
            """</p:notesMaster>"""
    }
}
