package com.officeviewer.internal.pptx

import com.officeviewer.OfficeReadException
import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.edit.EditCommand
import com.officeviewer.internal.edit.NewImage
import com.officeviewer.internal.edit.OpcMedia
import com.officeviewer.internal.edit.OpcPatcher
import com.officeviewer.internal.edit.SlideEditSession
import com.officeviewer.internal.edit.SlidePicture
import com.officeviewer.internal.edit.XmlDom
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.Presentation
import com.officeviewer.model.SlideOrigin
import com.officeviewer.model.SlideSource
import com.officeviewer.model.Transform
import com.officeviewer.model.source
import org.w3c.dom.Document
import org.w3c.dom.Element
import java.io.File
import kotlin.math.roundToLong

/**
 * Surgical PPTX editing session backed by an immutable baseline copy ([workingFile]) of the source.
 *
 * Edits are kept per slide part: the new text of each changed text body (shapes and table cells of
 * the slide's own shape tree, and speaker's notes), the new box of each moved or resized item, and
 * the order of the slides, copies included. Each change rebuilds the patched parts from the
 * baseline, lays them over the package (see [OpcPackage.setOverlay]) and reads the changed slides
 * again, so the viewer shows what will be saved. On save only those parts are written (and the
 * parts deleted slides leave behind removed); every other part, and every untouched element of a
 * changed part, stays as it was.
 */
internal class PptxEditSession(private val workingFile: File) : SlideEditSession {

    override val format: OfficeFormat = OfficeFormat.PPTX

    private val pkg = OpcPackage(workingFile)

    override val suggestedMimeType: String = pkg.macroMimeType() ?: "application/vnd.openxmlformats-officedocument.presentationml.presentation"


    /** Baseline relationships by part (lowercase), read once: the baseline never changes. */
    private val baseRelsCache = HashMap<String, List<PptxRel>>()
    private val main: String
    private val parser: PptxParser

    override var document: Presentation
        private set

    /**
     * An entry of the slide list: a slide of the baseline ([origIndex] is its place in `p:sldIdLst`)
     * or a copy, which has a part of its own ([part]) made from the baseline slide [base].
     */
    private class SlideRef(
        val part: String,
        val base: String,
        val visible: Boolean,
        val origIndex: Int,
        val sldId: Long,
        /** The baseline slide's id this one comes from (itself for a baseline slide). */
        val rootId: Long,
    ) {
        val copy: Boolean get() = origIndex < 0
    }

    private val originalOrder: List<SlideRef>
    private var order: List<SlideRef>
    private var shownRefs: List<SlideRef>
    private val copyParts = LinkedHashSet<String>()
    private var nextSldId: Long

    init {
        try {
            main = pkg.mainPart() ?: throw OfficeReadException("Missing presentation part")
            parser = PptxParser(pkg, main)
            document = parser.parse()
            originalOrder = readSlideList()
            order = originalOrder
            shownRefs = order.filter { it.visible }
            nextSldId = maxOf(256L, (originalOrder.maxOfOrNull { it.sldId } ?: 0L) + 1)
        } catch (e: Throwable) {
            pkg.close()
            throw e
        }
    }

    private fun readSlideList(): List<SlideRef> {
        val doc = originalDoc(main) ?: return emptyList()
        val lst = XmlDom.firstChild(doc.documentElement, "sldIdLst") ?: return emptyList()
        val byId = baseRels(main).associateBy { it.id }
        return XmlDom.childElements(lst, "sldId").mapIndexed { i, el ->
            val rel = byId[el.getAttributeNS(XmlDom.REL_NS, "id")]?.takeIf { !it.external }
            val part = rel?.target?.takeIf { pkg.hasOriginal(it) }
            val id = el.getAttribute("id").toLongOrNull() ?: 0L
            val visible = part != null && pkg.xml(part)?.attr("show") != "0"
            SlideRef(part ?: "#missing$i", part ?: "#missing$i", visible, i, id, id)
        }
    }

    /** The text body of a shape at [path] ([row] < 0) or of the cell ([row], [col]) of the table there, on slide [part]. */
    private data class TextKey(val part: String, val path: List<Int>, val row: Int, val col: Int)

    /** The top-level item [item] of the shape tree of slide [part]. */
    private data class FrameKey(val part: String, val item: Int)

    private val textEdits = LinkedHashMap<TextKey, String>()
    private val notesEdits = LinkedHashMap<String, String>()
    private val frameEdits = LinkedHashMap<FrameKey, EmuFrame>()

    /** A picture put on a slide: its file's name, its place in the shape tree, and the box it was given. */
    private class Picture(val image: NewImage, val media: String, val item: Int, val frame: EmuFrame)

    /** Pictures added to each slide part, in the order they were. */
    private val pictures = HashMap<String, List<Picture>>()

    /** Names of picture files ever added; none is used twice, so what was read by name stays true through undo. */
    private val mediaNames = HashSet<String>()

    /** Baseline values, keyed by baseline slide part. */
    private val baseTexts = HashMap<TextKey, String?>()
    private val baseNotes = HashMap<String, String?>()
    private val baseFrames = HashMap<FrameKey, Transform?>()

    /** Copies' parts and the baseline slide each is made from. */
    private val bases = HashMap<String, String>()

    private fun baseOf(part: String) = bases[part] ?: part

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
            refresh(key.part)
        }
        put(clean)
        return object : EditCommand {
            override fun undo() = put(before)
            override fun redo() = put(clean)
        }
    }

    private fun keyOf(slide: Int, source: SlideSource, row: Int, col: Int): TextKey? {
        val path = source.path
        val ref = shownRefs.getOrNull(slide) ?: return null
        if (!source.editable || path == null) return null
        val cell = row >= 0 && col >= 0
        return TextKey(ref.part, path, if (cell) row else -1, if (cell) col else -1)
    }

    private fun baseText(key: TextKey): String? {
        val baseKey = key.copy(part = baseOf(key.part))
        if (baseTexts.containsKey(baseKey)) return baseTexts[baseKey]
        val text = originalDoc(baseKey.part)?.let { doc ->
            target(doc, key)?.let { PptxTextPatcher.textOf(PptxTextPatcher.txBodyOf(it)) }
        }
        baseTexts[baseKey] = text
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
        val ref = shownRefs.getOrNull(slide) ?: return null
        val base = baseNotesText(ref.base) ?: return null
        return notesEdits[ref.part] ?: base
    }

    override fun setNotes(slide: Int, text: String): EditCommand? {
        val ref = shownRefs.getOrNull(slide) ?: return null
        val base = baseNotesText(ref.base) ?: return null
        val clean = PptxTextPatcher.normalize(text)
        val before = notesEdits[ref.part]
        if ((before ?: base) == clean) return null
        fun put(value: String?) {
            if (value == null || value == base) notesEdits.remove(ref.part) else notesEdits[ref.part] = value
            refresh(ref.part)
        }
        put(clean)
        return object : EditCommand {
            override fun undo() = put(before)
            override fun redo() = put(clean)
        }
    }

    private fun baseNotesText(base: String): String? {
        if (baseNotes.containsKey(base)) return baseNotes[base]
        val notesPart = notesPartOf(base)
        val text = if (notesPart == null) {
            ""
        } else {
            originalDoc(notesPart)?.let { doc -> PptxTextPatcher.textOf(notesBody(doc)?.let { PptxTextPatcher.txBodyOf(it) }) }
        }
        baseNotes[base] = text
        return text
    }

    /** The baseline notes page of the baseline slide [base], if it has one. */
    private fun notesPartOf(base: String): String? =
        baseRels(base).firstOrNull { !it.external && it.type == REL_NOTES_SLIDE }?.target?.takeIf { pkg.hasOriginal(it) }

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

    // ------------------------------------------------------------------ position and size of items

    override fun itemFrame(slide: Int, item: Int): Transform? {
        val ref = shownRefs.getOrNull(slide) ?: return null
        val base = baseFrame(ref, slide, item) ?: return null
        val e = frameEdits[FrameKey(ref.part, item)] ?: return base
        return base.copy(x = e.x.toFloat(), y = e.y.toFloat(), w = e.cx.toFloat(), h = e.cy.toFloat())
    }

    override fun setItemFrame(slide: Int, item: Int, x: Float, y: Float, w: Float, h: Float): EditCommand? {
        val ref = shownRefs.getOrNull(slide) ?: return null
        val base = baseFrame(ref, slide, item) ?: return null
        val key = FrameKey(ref.part, item)
        val baseEmu = base.emu()
        val clean = EmuFrame(x.roundToLong(), y.roundToLong(), w.roundToLong().coerceAtLeast(0), h.roundToLong().coerceAtLeast(0))
        val before = frameEdits[key]
        if ((before ?: baseEmu) == clean) return null
        fun put(value: EmuFrame?) {
            if (value == null || value == baseEmu) frameEdits.remove(key) else frameEdits[key] = value
            refresh(ref.part)
        }
        put(clean)
        return object : EditCommand {
            override fun undo() = put(before)
            override fun redo() = put(clean)
        }
    }

    private fun Transform.emu() = EmuFrame(x.roundToLong(), y.roundToLong(), w.roundToLong(), h.roundToLong())

    /**
     * The box of [item] in the baseline slide [ref] comes from: its own transform, or, for a
     * placeholder that has none, the place it takes from the layout, as the slide shows it.
     */
    private fun baseFrame(ref: SlideRef, slide: Int, item: Int): Transform? {
        pictures[ref.part]?.firstOrNull { it.item == item }?.frame?.let {
            return Transform(it.x.toFloat(), it.y.toFloat(), it.cx.toFloat(), it.cy.toFloat())
        }
        val key = FrameKey(ref.base, item)
        if (baseFrames.containsKey(key)) return baseFrames[key]
        val el = originalDoc(ref.base)?.let { PptxTextPatcher.locate(it, listOf(item)) }
        val frame = when {
            el == null || !PptxFramePatcher.movable(el) -> null
            else -> PptxFramePatcher.xfrmOf(el)?.let { PptxFramePatcher.frameOf(it) }
                ?: if (XmlDom.localNameOf(el) == "grpSp") null else shownFrame(slide, item)
        }
        baseFrames[key] = frame
        return frame
    }

    /** The box the slide shows for the (ungrouped) item [item]. */
    private fun shownFrame(slide: Int, item: Int): Transform? =
        document.slides.getOrNull(slide)?.elements?.firstOrNull { el ->
            el.source?.let { it.origin == SlideOrigin.SLIDE && it.path == listOf(item) } == true
        }?.xf

    // ------------------------------------------------------------------ pictures

    override fun insertImage(slide: Int, image: NewImage): SlidePicture? {
        val ref = shownRefs.getOrNull(slide) ?: return null
        val before = pictures[ref.part].orEmpty()
        val tree = originalDoc(ref.base)?.let { PptxTextPatcher.spTree(it) } ?: return null
        val item = PptxTextPatcher.visibleChildren(tree).count { XmlDom.localNameOf(it) != "extLst" } + before.size
        val slideW = document.widthEmu / NewImage.EMU_PER_PT
        val slideH = document.heightEmu / NewImage.EMU_PER_PT
        val (w, h) = image.fit(slideW * PICTURE_SHARE, slideH * PICTURE_SHARE)
        fun emu(pt: Float) = (pt * NewImage.EMU_PER_PT).roundToLong()
        val frame = EmuFrame(emu((slideW - w) / 2), emu((slideH - h) / 2), emu(w), emu(h))
        val dir = main.substringBeforeLast('/', "").let { if (it.isEmpty()) "media" else "$it/media" }
        val after = before + Picture(image, OpcMedia.partName(pkg, dir, image, mediaNames), item, frame)
        fun put(list: List<Picture>) {
            if (list.isEmpty()) pictures.remove(ref.part) else pictures[ref.part] = list
            refresh(ref.part)
        }
        put(after)
        val command = object : EditCommand {
            override fun undo() = put(before)
            override fun redo() = put(after)
        }
        return SlidePicture(command, item)
    }

    /** Puts the pictures of slide [ref] in its shape tree, in front of what is there. */
    private fun addPictures(b: PptxPackageBuild, ref: SlideRef, doc: Document, list: List<Picture>) {
        val tree = PptxTextPatcher.spTree(doc) ?: return
        val used = HashSet<Long>()
        val all = doc.getElementsByTagNameNS("*", "cNvPr")
        for (i in 0 until all.length) (all.item(i) as Element).getAttribute("id").toLongOrNull()?.let { used.add(it) }
        val end = XmlDom.firstChild(tree, "extLst")
        for (p in list) {
            b.out[p.media] = p.image.bytes
            OpcMedia.declare(b.contentTypes(), p.media, p.image)
            val rel = OpcPatcher.addRelationship(b.relsOf(ref.part), ref.part, OpcMedia.IMAGE_REL, p.media)
            val id = OpcMedia.freeId(used).also { used.add(it) }
            val xml = OpcMedia.picture("p", id, rel, p.frame.x, p.frame.y, p.frame.cx, p.frame.cy).replaceFirst("<p:pic>", "<p:pic $NS>")
            tree.insertBefore(doc.importNode(XmlDom.parse(xml.toByteArray()).documentElement, true), end)
        }
    }

    // ------------------------------------------------------------------ the slide list

    override fun moveSlide(from: Int, to: Int): EditCommand? {
        val ref = shownRefs.getOrNull(from) ?: return null
        val anchor = shownRefs.getOrNull(to) ?: return null
        if (from == to) return null
        val list = order.toMutableList()
        list.remove(ref)
        list.add(list.indexOf(anchor) + if (to > from) 1 else 0, ref)
        return structural(list)
    }

    override fun duplicateSlide(slide: Int): EditCommand? {
        val src = shownRefs.getOrNull(slide) ?: return null
        val part = copyPartName(src.base)
        copyParts.add(part)
        bases[part] = src.base
        val copy = SlideRef(part, src.base, true, -1, nextSldId++, src.rootId)
        // The copy starts as the slide shows now.
        for ((k, v) in textEdits.entries.filter { it.key.part == src.part }) textEdits[k.copy(part = part)] = v
        for ((k, v) in frameEdits.entries.filter { it.key.part == src.part }) frameEdits[k.copy(part = part)] = v
        notesEdits[src.part]?.let { notesEdits[part] = it }
        pictures[src.part]?.let { pictures[part] = it }
        val list = order.toMutableList()
        list.add(list.indexOf(src) + 1, copy)
        return structural(list)
    }

    override fun deleteSlide(slide: Int): EditCommand? {
        val ref = shownRefs.getOrNull(slide) ?: return null
        if (shownRefs.size <= 1) return null
        return structural(order.filter { it !== ref })
    }

    /** A slide part name for a copy of [base], which no part of the baseline or other copy has. */
    private fun copyPartName(base: String): String {
        val dir = base.substringBeforeLast('/', "ppt/slides")
        var n = 1
        while (true) {
            val name = "$dir/slide$n.xml"
            if (!pkg.hasOriginal(name) && copyParts.none { it.equals(name, ignoreCase = true) }) return name
            n++
        }
    }

    private fun structural(after: List<SlideRef>): EditCommand {
        val before = order
        fun set(list: List<SlideRef>) {
            order = list
            shownRefs = list.filter { it.visible }
            pkg.setOverlay(buildPatch().modified)
            document = parser.parse()
        }
        set(after)
        return object : EditCommand {
            override fun undo() = set(before)
            override fun redo() = set(after)
        }
    }

    private val structureChanged: Boolean
        get() = order.size != originalOrder.size || order.indices.any { order[it] !== originalOrder[it] }

    // ------------------------------------------------------------------ building the patched parts

    /** Re-lays the patched parts over the package and reads slide [part] again. */
    private fun refresh(part: String) {
        pkg.setOverlay(buildPatch().modified)
        val index = shownRefs.indexOfFirst { it.part == part }
        val updated = parser.slide(index) ?: return
        val slides = document.slides.toMutableList()
        slides[index] = updated
        document = Presentation(document.format, document.widthEmu, document.heightEmu, slides)
    }

    override fun writeTo(target: File) {
        val patch = buildPatch()
        OpcPatcher.patch(workingFile, target, modifiedParts = patch.modified, deletedParts = patch.deleted)
    }

    override fun close() {
        pkg.close()
        workingFile.delete()
    }

    /** Every part the current edits change or add. */
    internal fun buildParts(): Map<String, ByteArray> = buildPatch().modified

    /** Every part the current edits change, add or remove, built from the baseline. */
    internal fun buildPatch(): PptxPatch {
        val b = PptxPackageBuild(pkg, main, copyParts, ::baseRels)
        val live = order.associateBy { it.part }
        val docs = LinkedHashMap<String, Document>()
        fun docOf(ref: SlideRef): Document? = docs[ref.part] ?: originalDoc(ref.base)?.also { docs[ref.part] = it }

        for (ref in order) if (ref.copy) {
            docOf(ref)
            copySlide(b, ref)
        }
        for (ref in order) {
            val list = pictures[ref.part] ?: continue
            addPictures(b, ref, docOf(ref) ?: continue, list)
        }
        for ((key, text) in textEdits) {
            val doc = docOf(live[key.part] ?: continue) ?: continue
            val owner = target(doc, key) ?: continue
            PptxTextPatcher.setText(PptxTextPatcher.ensureTxBody(owner), text)
        }
        for ((key, frame) in frameEdits) {
            val ref = live[key.part] ?: continue
            val doc = docOf(ref) ?: continue
            val item = PptxTextPatcher.locate(doc, listOf(key.item))?.takeIf { PptxFramePatcher.movable(it) } ?: continue
            PptxFramePatcher.setFrame(item, frame, baseFrames[FrameKey(ref.base, key.item)])
        }
        for (ref in order) if (!ref.copy) {
            val text = notesEdits[ref.part] ?: continue
            val notesPart = notesPartOf(ref.base)
            if (notesPart != null) {
                val doc = originalDoc(notesPart) ?: continue
                val sp = notesBody(doc) ?: addNotesBody(doc)
                PptxTextPatcher.setText(PptxTextPatcher.ensureTxBody(sp), text)
                b.out[notesPart] = XmlDom.serialize(doc)
            } else if (text.isNotEmpty()) {
                addNotesSlide(b, ref.part, text)
            }
        }

        val removed = originalOrder.filter { ref -> order.none { it === ref } && pkg.hasOriginal(ref.part) }
        if (removed.isNotEmpty()) {
            val gone = removed.mapTo(HashSet()) { it.part.lowercase() }
            for (ref in order) unlinkSlides(b, ref, gone) { docOf(ref) }
        }
        if (structureChanged) writeSlideList(b, removed)
        for ((part, doc) in docs) b.out[part] = XmlDom.serialize(doc)
        if (removed.isNotEmpty()) b.collectGarbage(baselineReachable)
        return b.finish()
    }

    /** Gives the copy [ref] its relationships, its own charts, diagrams and notes page, and its content type. */
    private fun copySlide(b: PptxPackageBuild, ref: SlideRef) {
        val copies = HashMap<String, String>()
        copies[ref.base] = ref.part
        val notesPart = notesPartOf(ref.base)
        b.copyRels(ref.base, ref.part, copies) { rel ->
            if (rel.type == REL_NOTES_SLIDE && notesPart != null && rel.target == notesPart) copyNotes(b, notesPart, ref, copies) else null
        }
        if (!b.copyContentType(ref.base, ref.part)) OpcPatcher.addContentTypeOverride(b.contentTypes(), ref.part, CT_SLIDE)
        if (notesPart == null) {
            notesEdits[ref.part]?.takeIf { it.isNotEmpty() }?.let { addNotesSlide(b, ref.part, it) }
        }
    }

    /** A notes page of the copy [ref], made from the baseline notes page [notesPart], with the copy's notes. */
    private fun copyNotes(b: PptxPackageBuild, notesPart: String, ref: SlideRef, copies: MutableMap<String, String>): String {
        copies[notesPart]?.let { return it }
        val dst = b.allocateLike(notesPart)
        copies[notesPart] = dst
        val doc = originalDoc(notesPart) ?: return notesPart
        notesEdits[ref.part]?.let { text ->
            val sp = notesBody(doc) ?: addNotesBody(doc)
            PptxTextPatcher.setText(PptxTextPatcher.ensureTxBody(sp), text)
        }
        b.out[dst] = XmlDom.serialize(doc)
        if (!b.copyContentType(notesPart, dst)) OpcPatcher.addContentTypeOverride(b.contentTypes(), dst, CT_NOTES_SLIDE)
        b.copyRels(notesPart, dst, copies) { rel -> if (rel.type == REL_SLIDE && rel.target == ref.base) ref.part else null }
        return dst
    }

    /**
     * Drops the links of slide [ref] to the slides in [gone] (lowercase parts): their relationships,
     * and the hyperlinks that use them, so no relationship points at a removed part.
     */
    private fun unlinkSlides(b: PptxPackageBuild, ref: SlideRef, gone: Set<String>, doc: () -> Document?) {
        val ids = b.relationships(ref.part)
            .filter { !it.external && it.type == REL_SLIDE && it.target.lowercase() in gone }
            .mapTo(HashSet()) { it.id }
        if (ids.isEmpty()) return
        val rels = b.relsOf(ref.part).documentElement
        for (el in XmlDom.childElements(rels, "Relationship")) if (el.getAttribute("Id") in ids) rels.removeChild(el)
        val d = doc() ?: return
        val all = d.getElementsByTagNameNS("*", "*")
        val users = (0 until all.length).map { all.item(it) as Element }.filter { el ->
            el.getAttributeNS(XmlDom.REL_NS, "id") in ids
        }
        for (el in users) {
            if (XmlDom.localNameOf(el).startsWith("hlink")) el.parentNode?.removeChild(el) else el.removeAttributeNS(XmlDom.REL_NS, "id")
        }
    }

    /**
     * Writes the slide list in its new order: baseline entries kept as they are, copies given new
     * entries and relationships; removed slides lose their relationship and their places in custom
     * shows, and sections follow the new order.
     */
    private fun writeSlideList(b: PptxPackageBuild, removed: List<SlideRef>) {
        val doc = b.presentation()
        val root = doc.documentElement
        val lst = XmlDom.firstChild(root, "sldIdLst") ?: return
        val entries = XmlDom.childElements(lst, "sldId")
        entries.forEach { lst.removeChild(it) }
        val r = PptxTextPatcher.prefixOf(doc, XmlDom.REL_NS, "r")
        if (root.lookupNamespaceURI(r) == null) root.setAttributeNS(XMLNS_NS, "xmlns:$r", XmlDom.REL_NS)
        for (ref in order) {
            if (!ref.copy) {
                entries.getOrNull(ref.origIndex)?.let { lst.appendChild(it) }
                continue
            }
            val relId = OpcPatcher.addRelationship(b.relsOf(main), main, REL_SLIDE, ref.part)
            val el = doc.createElementNS(lst.namespaceURI ?: PptxTextPatcher.P_NS, qualified(lst, "sldId"))
            el.setAttribute("id", ref.sldId.toString())
            el.setAttributeNS(XmlDom.REL_NS, "$r:id", relId)
            lst.appendChild(el)
        }
        val goneIds = removed.mapNotNullTo(HashSet()) { entries.getOrNull(it.origIndex)?.getAttributeNS(XmlDom.REL_NS, "id") }
        if (goneIds.isNotEmpty()) {
            val relsRoot = b.relsOf(main).documentElement
            for (el in XmlDom.childElements(relsRoot, "Relationship")) if (el.getAttribute("Id") in goneIds) relsRoot.removeChild(el)
            XmlDom.firstChild(root, "custShowLst")?.let { shows ->
                val all = shows.getElementsByTagNameNS("*", "sld")
                (0 until all.length).map { all.item(it) as Element }
                    .filter { it.getAttributeNS(XmlDom.REL_NS, "id") in goneIds }
                    .forEach { it.parentNode?.removeChild(it) }
            }
        }
        fixSections(doc)
    }

    /**
     * Makes the sections (`p14:sectionLst`) list the slides in their new order, copies in their
     * slide's section. When the new order splits a section, the sections are dropped rather than
     * left disagreeing with the slide list.
     */
    private fun fixSections(doc: Document) {
        val found = doc.getElementsByTagNameNS("*", "sectionLst")
        for (sl in (0 until found.length).map { found.item(it) as Element }) {
            val sections = XmlDom.childElements(sl, "section")
            val member = HashMap<Long, Int>()
            sections.forEachIndexed { si, s ->
                XmlDom.firstChild(s, "sldIdLst")?.let { ids ->
                    XmlDom.childElements(ids, "sldId").forEach { e -> e.getAttribute("id").toLongOrNull()?.let { member[it] = si } }
                }
            }
            val groups = List(sections.size) { ArrayList<Long>() }
            var ok = true
            for (ref in order) {
                val si = member[ref.sldId] ?: member[ref.rootId]
                if (si == null) {
                    ok = false
                    break
                }
                groups[si].add(ref.sldId)
            }
            if (!ok || groups.flatten() != order.map { it.sldId }) {
                val parent = sl.parentNode
                val drop = if (parent is Element && XmlDom.localNameOf(parent) == "ext") parent else sl
                drop.parentNode?.removeChild(drop)
                continue
            }
            sections.forEachIndexed { si, s ->
                val ids = XmlDom.firstChild(s, "sldIdLst")
                    ?: doc.createElementNS(s.namespaceURI, qualified(s, "sldIdLst")).also { s.insertBefore(it, s.firstChild) }
                XmlDom.childElements(ids, "sldId").forEach { ids.removeChild(it) }
                for (id in groups[si]) {
                    ids.appendChild(doc.createElementNS(ids.namespaceURI, qualified(ids, "sldId")).also { it.setAttribute("id", id.toString()) })
                }
            }
        }
    }

    /** Makes a notes page holding [text] for [slidePart], and the notes master if the file has none. */
    private fun addNotesSlide(b: PptxPackageBuild, slidePart: String, text: String) {
        val master = notesMaster(b)
        val notesPart = b.allocate("ppt/notesSlides/notesSlide", ".xml")
        val doc = XmlDom.parse(NOTES_SLIDE_XML.toByteArray())
        val sp = notesBody(doc) ?: return
        PptxTextPatcher.setText(PptxTextPatcher.ensureTxBody(sp), text)
        b.out[notesPart] = XmlDom.serialize(doc)
        val notesRels = b.relsOf(notesPart)
        OpcPatcher.addRelationship(notesRels, notesPart, REL_NOTES_MASTER, master)
        OpcPatcher.addRelationship(notesRels, notesPart, REL_SLIDE, slidePart)
        OpcPatcher.addRelationship(b.relsOf(slidePart), slidePart, REL_NOTES_SLIDE, notesPart)
        OpcPatcher.addContentTypeOverride(b.contentTypes(), notesPart, CT_NOTES_SLIDE)
    }

    /** The notes master part, made with its own copy of the slide master's theme when the file has none. */
    private fun notesMaster(b: PptxPackageBuild): String {
        b.notesMaster?.let { return it }
        originalRelTarget(main, REL_NOTES_MASTER)?.takeIf { pkg.hasOriginal(it) }?.let { existing ->
            b.notesMaster = existing
            return existing
        }

        val master = b.allocate("ppt/notesMasters/notesMaster", ".xml")
        b.notesMaster = master
        b.out[master] = NOTES_MASTER_XML.toByteArray()
        val ct = b.contentTypes()
        OpcPatcher.addContentTypeOverride(ct, master, CT_NOTES_MASTER)
        val themeSource = originalRelTarget(main, REL_SLIDE_MASTER)?.let { originalRelTarget(it, REL_THEME) }
            ?: originalRelTarget(main, REL_THEME)
        themeSource?.let { pkg.originalBytes(it) }?.let { bytes ->
            val theme = b.allocate("ppt/theme/theme", ".xml")
            b.out[theme] = bytes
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

    private fun qualified(owner: Element, local: String): String =
        owner.prefix?.takeIf { it.isNotEmpty() }?.let { "$it:$local" } ?: local

    // ------------------------------------------------------------------ baseline access

    private fun originalDoc(part: String): Document? = pkg.originalBytes(part)?.let { XmlDom.parse(it) }

    /** Relationships of [part] in the baseline package. */
    private fun baseRels(part: String): List<PptxRel> = baseRelsCache.getOrPut(part.lowercase()) {
        pkg.originalBytes(OpcPatcher.relsPathFor(part))?.let { PptxPackageBuild.readRels(part, XmlDom.parse(it)) } ?: emptyList()
    }

    /** Parts the baseline package reaches through its relationships (lowercase). */
    private val baselineReachable: Set<String> by lazy { PptxPackageBuild.reachableFrom(::baseRels) }

    /** The baseline target of [part]'s first relationship of type [type], as a package path. */
    private fun originalRelTarget(part: String, type: String): String? =
        baseRels(part).firstOrNull { it.type == type && !it.external }?.target

    internal companion object {
        /** A picture put on a slide takes up to this much of its width and height. */
        const val PICTURE_SHARE = 0.6f

        const val XMLNS_NS = "http://www.w3.org/2000/xmlns/"
        const val REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        const val REL_NOTES_SLIDE = "$REL/notesSlide"
        const val REL_NOTES_MASTER = "$REL/notesMaster"
        const val REL_SLIDE = "$REL/slide"
        const val REL_SLIDE_MASTER = "$REL/slideMaster"
        const val REL_THEME = "$REL/theme"
        const val CT_SLIDE = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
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
