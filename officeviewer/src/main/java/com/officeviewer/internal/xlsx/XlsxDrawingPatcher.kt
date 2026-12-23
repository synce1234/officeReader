package com.officeviewer.internal.xlsx

import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.edit.NewImage
import com.officeviewer.internal.edit.OpcMedia
import com.officeviewer.internal.edit.OpcPatcher
import com.officeviewer.internal.edit.XmlDom
import org.w3c.dom.Element

/** A picture to add over a sheet, its top left corner at that of cell ([row], [col]). */
internal class SheetPicture(val image: NewImage, val row: Int, val col: Int, val widthPt: Float, val heightPt: Float)

/** Adds pictures to a worksheet's drawing part (`xl/drawings/drawingN.xml`), made when the sheet has none. */
internal object XlsxDrawingPatcher {
    private const val XDR_NS = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
    private const val DRAWING_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"
    private const val DRAWING_TYPE = "application/vnd.openxmlformats-officedocument.drawing+xml"

    /**
     * Puts [pictures] in front of what the drawing of [sheetPart] shows. Parts are read from [modified] first and
     * written there. Returns the id of the sheet's relationship to a drawing made here, for the worksheet to
     * name; null when it had one.
     */
    fun addPictures(
        pkg: OpcPackage,
        mainPart: String,
        sheetPart: String,
        pictures: List<SheetPicture>,
        edits: PackageEdits,
        modified: MutableMap<String, ByteArray>,
    ): String? {
        val dir = mainPart.substringBeforeLast('/', "").let { if (it.isEmpty()) "" else "$it/" }
        fun rels(part: String) = OpcPatcher.relsPathFor(part).let { modified[it] ?: pkg.bytes(it) }?.let { XmlDom.parse(it) } ?: OpcPatcher.emptyRelationships()

        val existing = pkg.relByType(sheetPart, "/drawing")?.takeIf { pkg.has(it) }
        val drawing = existing ?: edits.allocate("${dir}drawings/drawing", ".xml")
        var newRel: String? = null
        if (existing == null) {
            val sheetRels = rels(sheetPart)
            newRel = OpcPatcher.addRelationship(sheetRels, sheetPart, DRAWING_REL, drawing)
            modified[OpcPatcher.relsPathFor(sheetPart)] = XmlDom.serialize(sheetRels)
            edits.contentTypes()?.let { if (OpcPatcher.addContentTypeOverride(it, drawing, DRAWING_TYPE)) edits.contentTypesChanged = true }
        }
        val doc = XmlDom.parse(modified[drawing] ?: pkg.bytes(drawing) ?: """<xdr:wsDr xmlns:xdr="$XDR_NS" xmlns:a="${OpcMedia.A_NS}"/>""".toByteArray())
        val drawingRels = rels(drawing)
        val used = HashSet<Long>()
        val all = doc.getElementsByTagNameNS("*", "cNvPr")
        for (i in 0 until all.length) (all.item(i) as Element).getAttribute("id").toLongOrNull()?.let { used.add(it) }
        val taken = modified.keys.mapTo(HashSet()) { it.lowercase() }
        for (p in pictures) {
            val media = OpcMedia.partName(pkg, "${dir}media", p.image, taken)
            modified[media] = p.image.bytes
            edits.contentTypes()?.let { if (OpcMedia.declare(it, media, p.image)) edits.contentTypesChanged = true }
            val rel = OpcPatcher.addRelationship(drawingRels, drawing, OpcMedia.IMAGE_REL, media)
            val id = OpcMedia.freeId(used).also { used.add(it) }
            val cx = (p.widthPt * NewImage.EMU_PER_PT).toLong()
            val cy = (p.heightPt * NewImage.EMU_PER_PT).toLong()
            // Held by one corner, the picture moves with its cell but keeps its size when rows and columns change.
            val anchor = """<xdr:oneCellAnchor xmlns:xdr="$XDR_NS" xmlns:a="${OpcMedia.A_NS}" xmlns:r="${XmlDom.REL_NS}">""" +
                """<xdr:from><xdr:col>${p.col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${p.row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>""" +
                """<xdr:ext cx="$cx" cy="$cy"/>${OpcMedia.picture("xdr", id, rel, 0, 0, cx, cy)}<xdr:clientData/></xdr:oneCellAnchor>"""
            doc.documentElement.appendChild(doc.importNode(XmlDom.parse(anchor.toByteArray()).documentElement, true))
        }
        modified[drawing] = XmlDom.serialize(doc)
        modified[OpcPatcher.relsPathFor(drawing)] = XmlDom.serialize(drawingRels)
        return newRel
    }
}
