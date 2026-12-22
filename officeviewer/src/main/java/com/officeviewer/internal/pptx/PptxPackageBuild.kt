package com.officeviewer.internal.pptx

import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.edit.OpcPatcher
import com.officeviewer.internal.edit.XmlDom
import org.w3c.dom.Document

/** A relationship, with its target resolved to a package path (when not external). */
internal data class PptxRel(val id: String, val type: String, val target: String, val external: Boolean)

/** What one build of a PPTX edit session changes: parts written (new or replaced) and parts removed. */
internal class PptxPatch(val modified: Map<String, ByteArray>, val deleted: Set<String>)

/**
 * The package-level state of one build of a [PptxEditSession]: relationships, content types and
 * the presentation part as the build changes them, the parts it writes, and the names it hands out.
 * Everything starts from the baseline package and is written by [finish].
 */
internal class PptxPackageBuild(
    private val pkg: OpcPackage,
    private val main: String,
    /** Part names to keep clear of, such as the slides copies already own. */
    reserved: Collection<String>,
    /** Relationships of a part in the baseline package. */
    private val baseRels: (String) -> List<PptxRel>,
) {
    /** Parts this build writes, other than relationships, content types and the presentation part. */
    val out = LinkedHashMap<String, ByteArray>()
    private val rels = LinkedHashMap<String, Document>()
    private var contentTypes: Document? = null
    private var presentation: Document? = null
    private val allocated = HashSet<String>()
    private val deleted = LinkedHashSet<String>()
    var notesMaster: String? = null

    init {
        reserved.forEach { allocated.add(it.lowercase()) }
    }

    /** The `.rels` of [part] as this build has it, from the baseline (or empty), written by [finish]. */
    fun relsOf(part: String): Document = rels.getOrPut(part) {
        pkg.originalBytes(OpcPatcher.relsPathFor(part))?.let { XmlDom.parse(it) } ?: OpcPatcher.emptyRelationships()
    }

    fun contentTypes(): Document = contentTypes
        ?: (pkg.originalBytes(OpcPatcher.CONTENT_TYPES)?.let { XmlDom.parse(it) } ?: throw IllegalStateException("No [Content_Types].xml"))
            .also { contentTypes = it }

    fun presentation(): Document = presentation
        ?: (pkg.originalBytes(main)?.let { XmlDom.parse(it) } ?: throw IllegalStateException("No $main")).also { presentation = it }

    /** First `prefix{n}suffix` (n >= 1) the baseline does not hold and no one has taken. */
    fun allocate(prefix: String, suffix: String): String {
        var n = 1
        while (true) {
            val name = "$prefix$n$suffix"
            if (!pkg.hasOriginal(name) && allocated.add(name.lowercase())) return name
            n++
        }
    }

    /** A new part name next to [part], numbered like it: `ppt/charts/chart3.xml` gives `ppt/charts/chartN.xml`. */
    fun allocateLike(part: String): String {
        val dir = part.substringBeforeLast('/', "")
        val name = part.substringAfterLast('/')
        val ext = name.substringAfterLast('.', "").let { if (it.isEmpty()) "" else ".$it" }
        val stem = name.removeSuffix(ext).trimEnd { it.isDigit() }.ifEmpty { "part" }
        return allocate(if (dir.isEmpty()) stem else "$dir/$stem", ext)
    }

    /** Relationships of [part] as this build has them. */
    fun relationships(part: String): List<PptxRel> {
        val doc = rels[part] ?: return baseRels(part)
        return readRels(part, doc)
    }

    /** Copies [part]'s `Override` content type to [copy]; false when [part] has none (its extension's default applies). */
    fun copyContentType(part: String, copy: String): Boolean {
        val name = "/" + part.trimStart('/')
        val type = XmlDom.childElements(contentTypes().documentElement, "Override")
            .firstOrNull { it.getAttribute("PartName").equals(name, ignoreCase = true) }?.getAttribute("ContentType")
            ?: return false
        OpcPatcher.addContentTypeOverride(contentTypes(), copy, type)
        return true
    }

    /**
     * Copies the baseline part [src] to a new part next to it, with its relationships: targets every
     * owner may share (layouts, pictures, media, other slides…) are kept, any other part is copied
     * in turn, so the copy owns its charts, diagrams and embeddings. [copies] maps the parts copied
     * so far (by this copy) to their copies. Returns the copy's name ([src] itself when it is missing).
     */
    fun clonePart(src: String, copies: MutableMap<String, String>): String {
        copies[src]?.let { return it }
        val bytes = pkg.originalBytes(src) ?: return src
        val dst = allocateLike(src)
        copies[src] = dst
        out[dst] = bytes
        copyContentType(src, dst)
        copyRels(src, dst, copies) { null }
        return dst
    }

    /**
     * Gives [dst] the baseline relationships of [src], with the same ids. [special] may give a
     * relationship's new target; otherwise shared targets are kept and owned ones copied.
     */
    fun copyRels(src: String, dst: String, copies: MutableMap<String, String>, special: (PptxRel) -> String?) {
        val bytes = pkg.originalBytes(OpcPatcher.relsPathFor(src)) ?: return
        val doc = XmlDom.parse(bytes)
        val srcDir = src.substringBeforeLast('/', "")
        val dstDir = dst.substringBeforeLast('/', "")
        for (el in XmlDom.childElements(doc.documentElement, "Relationship")) {
            if (el.getAttribute("TargetMode").equals("External", ignoreCase = true)) continue
            val raw = el.getAttribute("Target")
            if (raw.isEmpty()) continue
            val target = OpcPackage.resolve(srcDir, raw)
            val rel = PptxRel(el.getAttribute("Id"), el.getAttribute("Type"), target, false)
            val newTarget = special(rel) ?: if (shared(rel.type)) target else clonePart(target, copies)
            if (newTarget != target || srcDir != dstDir) el.setAttribute("Target", OpcPatcher.relativeTarget(dstDir, newTarget))
        }
        rels[dst] = doc
    }

    /** Parts reachable from the package's root relationships, as this build has them (lowercase). */
    fun reachable(): Set<String> = reachableFrom { relationships(it) }

    /**
     * Removes every part [before] could reach that this build no longer reaches, with its
     * relationships and content type.
     */
    fun collectGarbage(before: Set<String>) {
        val now = reachable()
        val gone = before.filter { it !in now && pkg.hasOriginal(it) }
        if (gone.isEmpty()) return
        for (part in gone) {
            deleted.add(part)
            val relsPath = OpcPatcher.relsPathFor(part)
            if (pkg.hasOriginal(relsPath)) deleted.add(relsPath.lowercase())
            OpcPatcher.removeContentTypeOverride(contentTypes(), part)
        }
        out.keys.removeAll { it.lowercase() in deleted }
        rels.keys.removeAll { it.lowercase() in deleted }
    }

    /** The parts and removals this build makes. */
    fun finish(): PptxPatch {
        val modified = LinkedHashMap(out)
        for ((part, doc) in rels) modified[OpcPatcher.relsPathFor(part)] = XmlDom.serialize(doc)
        contentTypes?.let { modified[OpcPatcher.CONTENT_TYPES] = XmlDom.serialize(it) }
        presentation?.let { modified[main] = XmlDom.serialize(it) }
        return PptxPatch(modified, deleted.toSet())
    }

    companion object {
        /** Relationship types whose targets several owners may share; anything else belongs to its owner. */
        private val SHARED = setOf(
            "slideLayout", "slideMaster", "notesMaster", "handoutMaster", "theme", "image", "media", "video",
            "audio", "hdphoto", "slide", "commentAuthors", "font", "presProps", "viewProps", "tableStyles",
        )

        fun shared(type: String): Boolean = type.substringAfterLast('/') in SHARED

        /** The relationships in [doc], the `.rels` of [part]. */
        fun readRels(part: String, doc: Document): List<PptxRel> {
            val dir = part.substringBeforeLast('/', "")
            return XmlDom.childElements(doc.documentElement, "Relationship").mapNotNull { el ->
                val raw = el.getAttribute("Target")
                if (raw.isEmpty()) return@mapNotNull null
                val external = el.getAttribute("TargetMode").equals("External", ignoreCase = true)
                PptxRel(el.getAttribute("Id"), el.getAttribute("Type"), if (external) raw else OpcPackage.resolve(dir, raw), external)
            }
        }

        /** Parts reachable from the root relationships (part ""), following [relsOf]; lowercase. */
        fun reachableFrom(relsOf: (String) -> List<PptxRel>): Set<String> {
            val seen = HashSet<String>()
            val queue = ArrayDeque<String>()
            queue.add("")
            while (queue.isNotEmpty()) {
                val part = queue.removeFirst()
                for (r in relsOf(part)) {
                    if (r.external) continue
                    if (seen.add(r.target.lowercase())) queue.add(r.target)
                }
            }
            return seen
        }
    }
}
