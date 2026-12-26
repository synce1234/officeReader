package com.officeviewer.internal.xlsx

import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.edit.OpcPatcher
import com.officeviewer.internal.edit.XmlDom
import org.w3c.dom.Document
import org.w3c.dom.Element

/**
 * The part (`xl/metadata.xml`) that tells the array formulas that spill from those entered for a fixed range:
 * the cell of one that spills has a `cm` attribute, which counts the entries of `<cellMetadata>` from 1.
 */
internal object XlsxMetadata {
    private const val TYPE = "XLDAPR"
    private const val REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata"
    private const val CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"
    private const val XDA_NS = "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"
    private const val TYPE_XML = """<metadataType name="$TYPE" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>"""
    private const val FUTURE_XML = """<futureMetadata name="$TYPE" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties xmlns:xda="$XDA_NS" fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>"""

    /** The `cm` values that mark a formula that spills. */
    fun dynamic(pkg: OpcPackage, mainPart: String): Set<Int> {
        val bytes = pkg.relByType(mainPart, "/sheetMetadata")?.let { pkg.bytes(it) } ?: return emptySet()
        return runCatching { dynamic(XmlDom.parse(bytes)) }.getOrDefault(emptySet())
    }

    private fun dynamic(doc: Document): Set<Int> {
        val types = XmlDom.firstChild(doc.documentElement, "metadataTypes")?.let { XmlDom.childElements(it, "metadataType") }.orEmpty()
        val type = types.indexOfFirst { it.getAttribute("name") == TYPE } + 1
        if (type == 0) return emptySet()
        val cells = XmlDom.firstChild(doc.documentElement, "cellMetadata")?.let { XmlDom.childElements(it, "bk") }.orEmpty()
        return cells.indices.filter { i -> XmlDom.childElements(cells[i], "rc").any { it.getAttribute("t") == type.toString() } }.mapTo(HashSet()) { it + 1 }
    }

    /** The `cm` value for a formula that spills, after adding what the workbook lacks for it to [modified]. */
    fun ensure(pkg: OpcPackage, mainPart: String, edits: PackageEdits, modified: MutableMap<String, ByteArray>): Int {
        val existing = pkg.relByType(mainPart, "/sheetMetadata")?.takeIf { pkg.has(it) }
        val doc = XmlDom.parse(existing?.let { pkg.bytes(it) } ?: """<metadata xmlns="${XmlDom.SSML_NS}" xmlns:xda="$XDA_NS"/>""".toByteArray())
        dynamic(doc).minOrNull()?.let { return it }

        val root = doc.documentElement
        fun made(xml: String): Element =
            doc.importNode(XmlDom.parse("""<x xmlns="${XmlDom.SSML_NS}" xmlns:xda="$XDA_NS">$xml</x>""".toByteArray()).documentElement, true).let { XmlDom.childElements(it as Element).first() }
        fun count(list: Element) = XmlDom.childElements(list).size.also { list.setAttribute("count", it.toString()) }
        /** The part's elements have a fixed order. */
        fun before(vararg later: String) = XmlDom.childElements(root).firstOrNull { XmlDom.localNameOf(it) in later }
        fun list(name: String, vararg later: String) = XmlDom.firstChild(root, name) ?: made("<$name/>").also { root.insertBefore(it, before(*later)) }

        val types = list("metadataTypes", "metadataStrings", "mdxMetadata", "futureMetadata", "cellMetadata", "valueMetadata", "extLst")
        types.appendChild(made(TYPE_XML))
        val type = count(types)
        root.insertBefore(made(FUTURE_XML), before("cellMetadata", "valueMetadata", "extLst"))
        val cells = list("cellMetadata", "valueMetadata", "extLst")
        cells.appendChild(made("""<bk><rc t="$type" v="0"/></bk>"""))
        val index = count(cells)

        val part = existing ?: (mainPart.substringBeforeLast('/', "").let { if (it.isEmpty()) "" else "$it/" } + "metadata.xml")
        modified[part] = XmlDom.serialize(doc)
        if (existing == null) {
            val relsPart = OpcPatcher.relsPathFor(mainPart)
            val rels = (modified[relsPart] ?: pkg.bytes(relsPart))?.let { XmlDom.parse(it) } ?: OpcPatcher.emptyRelationships()
            OpcPatcher.addRelationship(rels, mainPart, REL, part)
            modified[relsPart] = XmlDom.serialize(rels)
            edits.contentTypes()?.let { if (OpcPatcher.addContentTypeOverride(it, part, CONTENT_TYPE)) edits.contentTypesChanged = true }
        }
        return index
    }
}
