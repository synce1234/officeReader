package com.officeviewer.internal.xlsx

import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.SheetBuilder
import com.officeviewer.internal.edit.FormulaShifter
import com.officeviewer.internal.edit.OpcPatcher
import com.officeviewer.internal.edit.XmlDom
import com.officeviewer.internal.xml.Xml
import com.officeviewer.model.CellRange
import org.w3c.dom.Document
import org.w3c.dom.Element
import org.xmlpull.v1.XmlPullParser
import java.io.BufferedWriter
import java.io.File
import java.io.InputStream
import java.io.OutputStream
import java.io.OutputStreamWriter
import java.math.BigDecimal
import java.util.TreeMap
import kotlin.math.abs
import kotlin.math.max
import kotlin.math.min
import com.officeviewer.model.Sheet

/** Value to write into a single XLSX cell during surgical patching. */
internal sealed interface XlsxCellValue {
    data object Clear : XlsxCellValue
    data class Text(val text: String) : XlsxCellValue
    data class Number(val value: Double) : XlsxCellValue
    data class Bool(val value: Boolean) : XlsxCellValue
    data class Formula(val expr: String, val cached: CachedValue? = null, val array: ArrayRef? = null) : XlsxCellValue

    /** The value that an array formula in another cell gives this one; null when it is not known. */
    data class Filled(val value: CachedValue?) : XlsxCellValue
}

/** Optional freshly evaluated `<v>` cache for a formula cell; null omits `<v>` so Excel recalculates. */
internal sealed interface CachedValue {
    data class Num(val value: Double) : CachedValue
    data class Bool(val value: Boolean) : CachedValue
    data class Str(val value: String) : CachedValue
    data class Err(val code: String) : CachedValue
}

/** The cells an array formula fills; when [dynamic], they are as many as it has values. */
internal data class ArrayRef(val range: CellRange, val dynamic: Boolean)

/** A row, or else a column, inserted (`delta = +1`) or deleted (`-1`) at 0-based [at] of a sheet as it then was. */
internal data class SheetOp(
    val at: Int, val delta: Int, val isRow: Boolean = true,
    /** For one inserted, the row or column, counted before that, whose formatting it gets. */
    val like: Int? = null,
) {
    private val limit get() = if (isRow) SheetBuilder.MAX_ROWS else SheetBuilder.MAX_COLS

    /** Where row or column [i] is afterwards; null when it was deleted or pushed off the sheet. */
    private fun moved(i: Int): Int? = if (delta < 0 && i == at) null else (if (i >= at) i + delta else i).takeIf { it < limit }

    /** Where what is tied to row or column [i] goes; it stays when that is deleted. */
    private fun anchor(i: Int): Int = if (if (delta > 0) i >= at else i > at) (i + delta).coerceIn(0, limit - 1) else i

    fun cell(row: Int, col: Int): Pair<Int, Int>? = row(row)?.let { r -> col(col)?.let { r to it } }
    fun row(row: Int): Int? = if (isRow) moved(row) else row
    fun col(col: Int): Int? = if (isRow) col else moved(col)
    fun anchorRow(row: Int) = if (isRow) anchor(row) else row
    fun anchorCol(col: Int) = if (isRow) col else anchor(col)

    /** What becomes of [range], which grows and shrinks with what is in it; null when all of it is gone. */
    fun range(range: CellRange): CellRange? {
        val (first, last) = if (isRow) range.firstRow to range.lastRow else range.firstCol to range.lastCol
        if (delta < 0 && first == at && last == at) return null
        if (first == 0 && last == limit - 1) return range
        val a = if (if (delta > 0) first >= at else first > at) first + delta else first
        val b = min(if (last >= at) last + delta else last, limit - 1)
        if (a > b) return null
        return if (isRow) CellRange(a, range.firstCol, b, range.lastCol) else CellRange(range.firstRow, a, range.lastRow, b)
    }

    /** [range] for a merged area, which ends when only one cell of it is left. */
    fun merge(range: CellRange): CellRange? = range(range)?.takeIf { it.firstRow != it.lastRow || it.firstCol != it.lastCol }

    /** How many of the first [n] rows, or columns, are frozen afterwards; [rows] says which [n] counts. */
    fun frozen(n: Int, rows: Boolean): Int = if (rows == isRow && at < n) max(0, n + delta) else n

    /** [text], a formula without `=`, with its references to the sheet called [target]; [own] says that it is on that sheet. */
    fun formula(text: String, target: String?, own: Boolean): String =
        if (text.isEmpty()) text else FormulaShifter.shift("=$text", isRow, at, delta, target, own).substring(1)
}

/** Where the columns or rows of [sizes] begin, in points; those past them are [other] in size. */
internal class SheetEdges(private val sizes: FloatArray, private val other: Float) {
    private val starts = sizes.runningFold(0f, Float::plus)

    fun start(i: Int): Float = starts.getOrElse(i) { starts.last() + (i - sizes.size) * other }

    /** The column or row that [at] is in, and how far into it. */
    fun locate(at: Float): Pair<Int, Float> {
        var i = 0
        while (i < SheetBuilder.MAX_ROWS && start(i + 1) <= at) i++
        return i to (at - start(i)).coerceAtLeast(0f)
    }

    companion object {
        fun columns(sheet: Sheet) = SheetEdges(sheet.columnWidthsPt, SheetBuilder.charsToPt(8.43f + 0.71f))
        fun rows(sheet: Sheet) = SheetEdges(sheet.rowHeightsPt, 15f)
    }
}

/** Per-sheet surgical patch instructions. */
internal class SheetPatch(
    /** User-edited cells keyed by `(row shl 20) or col` in final visual coordinates. */
    val edits: Map<Long, XlsxCellValue>,
    /**
     * Unedited formula cells whose cached `<v>` should be updated (non-null) or cleared (null)
     * after cells in this sheet changed (in final visual coordinates).
     */
    val formulaCaches: Map<Long, CachedValue?>,
    /** Cells whose `s` style index should be updated to a newly allocated index in `styles.xml`. */
    val styleOverrides: Map<Long, Int> = emptyMap(),
    /** Rows and columns inserted and deleted, in order, before cell edits & style overrides. */
    val ops: List<SheetOp> = emptyList(),
    /** Comment adds/edits/deletes keyed by final visual `cellKey(row, col)`, applied after [ops]. */
    val comments: Map<Long, CommentChange> = emptyMap(),
    /** Pictures to add over the sheet, in final visual coordinates. */
    val pictures: List<SheetPicture> = emptyList(),
    /** All merged areas the sheet is to have, or null to leave them as [ops] move them. */
    val merges: List<CellRange>? = null,
    /** Widths of columns, in characters, in final visual coordinates. */
    val colWidths: Map<Int, Float> = emptyMap(),
    /** Heights of rows, in points, in final visual coordinates. */
    val rowHeights: Map<Int, Float> = emptyMap(),
    /** New text, without `=`, of formulas that were not edited but whose references moved, in final visual coordinates. */
    val formulaTexts: Map<Long, String> = emptyMap(),
    /** The sheet's name, by which formulas elsewhere refer to what [ops] move. */
    val name: String = "",
    /** The sheet as it is in the file and as it is to be, for objects that keep their size or place. */
    val before: Sheet? = null,
    val after: Sheet? = null,
) {
    /** The cell metadata of a formula that spills, known once the package has it. */
    var spillMetadata = 0

    val hasLayoutWork: Boolean
        get() = merges != null || colWidths.isNotEmpty() || rowHeights.isNotEmpty() || formulaTexts.isNotEmpty()

    val hasCellWork: Boolean
        get() = hasLayoutWork || edits.isNotEmpty() || formulaCaches.isNotEmpty() || styleOverrides.isNotEmpty() || ops.isNotEmpty()
}

/**
 * Surgically patches modified worksheets, `xl/workbook.xml` (`fullCalcOnLoad="1"`), and removes
 * `calcChain.xml` (+ its `.rels` and `[Content_Types].xml` Override) while copying all untouched
 * OOXML ZIP parts byte-for-byte.
 */
internal object XlsxSheetPatcher {
    private const val EMU_PER_PT = 12700f
    const val DEFAULT_STREAM_THRESHOLD_BYTES = 4L * 1024 * 1024

    fun cellKey(row: Int, col: Int): Long = (row.toLong() shl 20) or (col.toLong() and 0xFFFFFL)
    fun keyRow(k: Long): Int = (k ushr 20).toInt()
    fun keyCol(k: Long): Int = (k and 0xFFFFFL).toInt()

    fun cellRef(row: Int, col: Int): String {
        val sb = StringBuilder(8)
        var n = col + 1
        while (n > 0) {
            n--
            sb.append(('A'.code + (n % 26)).toChar())
            n /= 26
        }
        sb.reverse()
        sb.append(row + 1)
        return sb.toString()
    }

    fun formatRange(range: CellRange): String =
        if (range.firstRow == range.lastRow && range.firstCol == range.lastCol) {
            cellRef(range.firstRow, range.firstCol)
        } else {
            "${cellRef(range.firstRow, range.firstCol)}:${cellRef(range.lastRow, range.lastCol)}"
        }

    fun formatXmlNumber(v: Double): String {
        if (v == 0.0) return "0"
        val bd = BigDecimal.valueOf(v).stripTrailingZeros()
        val plain = bd.toPlainString()
        // Use plain notation for ordinary numbers, scientific for very large/small magnitudes.
        return if (plain.length <= 18) plain else v.toString()
    }

    fun save(
        sourceZip: File,
        targetZip: File,
        mainPart: String,
        sheetPatches: Map<String, SheetPatch>,
        streamThresholdBytes: Long = DEFAULT_STREAM_THRESHOLD_BYTES,
        extraModifiedParts: Map<String, ByteArray> = emptyMap(),
    ) {
        val modified = HashMap<String, ByteArray>(extraModifiedParts)
        val streamed = HashMap<String, (InputStream, OutputStream) -> Unit>()
        val deleted = HashSet<String>()
        var hasValueOrFormulaEdits = false

        OpcPackage(sourceZip).use { pkg ->
            val pkgEdits = PackageEdits(pkg)
            val spilling = sheetPatches.values.filter { p -> p.edits.values.any { it is XlsxCellValue.Formula && it.array?.dynamic == true } }
            if (spilling.isNotEmpty()) {
                val index = XlsxMetadata.ensure(pkg, mainPart, pkgEdits, modified)
                for (p in spilling) p.spillMetadata = index
            }
            // 1. Patch each modified worksheet (DOM for normal sheets or moved rows and columns, streaming for very large cell-only sheets).
            for ((part, patch) in sheetPatches) {
                if (!patch.hasCellWork && patch.comments.isEmpty() && patch.pictures.isEmpty()) continue
                if (patch.edits.isNotEmpty() || patch.formulaCaches.isNotEmpty() || patch.formulaTexts.isNotEmpty() || patch.ops.isNotEmpty()) hasValueOrFormulaEdits = true

                // Comments, threaded comments and their VML note shapes follow rows and columns, then take the comment edits.
                var legacyRelId: String? = null
                if (patch.ops.isNotEmpty() || patch.comments.isNotEmpty()) {
                    val result = XlsxCommentsPatcher.patch(pkg, mainPart, part, patch.ops, patch.comments, pkgEdits)
                    modified.putAll(result.parts)
                    legacyRelId = result.legacyDrawingRelId
                }
                if (patch.ops.isNotEmpty() || patch.colWidths.isNotEmpty() || patch.rowHeights.isNotEmpty()) {
                    pkg.relByType(part, "/drawing")?.let { dPart ->
                        pkg.bytes(dPart)?.let { dBytes ->
                            modified[dPart] = patchDrawingXml(dBytes, patch)
                        }
                    }
                }

                // Pictures go after the drawing's old anchors have moved. A new drawing has to be named in the worksheet.
                var drawingRelId: String? = null
                if (patch.pictures.isNotEmpty()) {
                    drawingRelId = XlsxDrawingPatcher.addPictures(pkg, mainPart, part, patch.pictures, pkgEdits, modified)
                }
                fun link(sheet: ByteArray): ByteArray {
                    val drawn = drawingRelId?.let { XlsxCommentsPatcher.ensureDrawing(sheet, it) } ?: sheet
                    return legacyRelId?.let { XlsxCommentsPatcher.ensureLegacyDrawing(drawn, it) } ?: drawn
                }

                if (patch.hasCellWork) {
                    if (patch.ops.isNotEmpty() || patch.hasLayoutWork || legacyRelId != null || drawingRelId != null || pkg.size(part) <= streamThresholdBytes) {
                        val bytes = pkg.bytes(part) ?: continue
                        val patched = patchSheetDom(bytes, patch)
                        modified[part] = link(patched)
                    } else {
                        streamed[part] = { input, output -> patchSheetStream(input, output, patch) }
                    }
                } else if (legacyRelId != null || drawingRelId != null) {
                    pkg.bytes(part)?.let { modified[part] = link(it) }
                }
            }

            for (patch in sheetPatches.values) if (patch.ops.isNotEmpty()) shiftElsewhere(pkg, mainPart, patch, sheetPatches, modified, streamed)

            if (hasValueOrFormulaEdits) {
                // 2. Force full recalculation on open in workbook.xml.
                (modified[mainPart] ?: pkg.bytes(mainPart))?.let { wbBytes ->
                    modified[mainPart] = setFullCalcOnLoad(wbBytes)
                }

                // 3. Remove calcChain.xml, its relationship in workbook.xml.rels, and its [Content_Types].xml override.
                val calcChain = pkg.relByType(mainPart, "/calcChain")
                    ?: if (pkg.has("xl/calcChain.xml")) "xl/calcChain.xml" else null
                if (calcChain != null) {
                    deleted.add(calcChain)
                    val wbRels = OpcPatcher.relsPathFor(mainPart)
                    (modified[wbRels] ?: pkg.bytes(wbRels))?.let { relsBytes ->
                        val relsDoc = XmlDom.parse(relsBytes)
                        if (OpcPatcher.removeRelationshipToPart(relsDoc, mainPart, calcChain)) {
                            modified[wbRels] = XmlDom.serialize(relsDoc)
                        }
                    }
                    pkgEdits.contentTypes()?.let { ctDoc ->
                        if (OpcPatcher.removeContentTypeOverride(ctDoc, calcChain)) pkgEdits.contentTypesChanged = true
                    }
                }
            }
            pkgEdits.serializedContentTypes()?.let { modified[PackageEdits.CONTENT_TYPES] = it }
        }

        OpcPatcher.patch(sourceZip, targetZip, modified, deleted, streamed)
    }

    /** Moves the references that charts, pivot tables and the rules of other sheets have to the sheet of [patch]. */
    private fun shiftElsewhere(
        pkg: OpcPackage,
        mainPart: String,
        patch: SheetPatch,
        sheetPatches: Map<String, SheetPatch>,
        modified: MutableMap<String, ByteArray>,
        streamed: MutableMap<String, (InputStream, OutputStream) -> Unit>,
    ) {
        fun edit(part: String, change: (Element) -> Boolean) {
            val doc = XmlDom.parse(modified[part] ?: pkg.bytes(part) ?: return)
            if (change(doc.documentElement ?: return)) modified[part] = XmlDom.serialize(doc)
        }
        fun formulas(e: Element, names: Set<String>): Boolean {
            var changed = false
            for (c in XmlDom.childElements(e)) {
                val name = XmlDom.localNameOf(c)
                if (name in names) {
                    val old = c.textContent.orEmpty()
                    val new = patch.ops.fold(old) { f, op -> op.formula(f, patch.name, own = false) }
                    if (new != old) {
                        c.textContent = new
                        changed = true
                    }
                } else if (name != "sheetData" && formulas(c, names)) changed = true
            }
            return changed
        }
        for (part in pkg.partNames()) {
            if (!part.endsWith(".xml", ignoreCase = true)) continue
            if ("/charts/chart" in part.lowercase()) edit(part) { formulas(it, setOf("f")) }
            if ("/pivotcache/pivotcachedefinition" in part.lowercase()) edit(part) { root ->
                val source = XmlDom.firstChild(root, "cacheSource")?.let { XmlDom.firstChild(it, "worksheetSource") }?.takeIf { it.getAttribute("sheet").equals(patch.name, ignoreCase = true) }
                source != null && shiftRef(source, "ref", patch.ops)
            }
        }
        val own = sheetPatches.entries.first { it.value === patch }.key
        for (rel in pkg.rels(own).values) if (!rel.external && rel.type.endsWith("/pivotTable")) {
            edit(rel.target) { root -> XmlDom.firstChild(root, "location")?.let { shiftRef(it, "ref", patch.ops) } == true }
        }
        val quoted = patch.name.replace("'", "''").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        for (rel in pkg.rels(mainPart).values) {
            if (rel.external || !rel.type.endsWith("/worksheet") || rel.target.equals(own, ignoreCase = true)) continue
            val bytes = pkg.bytes(rel.target) ?: continue
            // Rules come after the cells, whose own formulas have been seen to.
            if (!afterCells(bytes).contains(quoted, ignoreCase = true)) continue
            sheetPatches[rel.target]?.takeIf { rel.target in streamed }?.let {
                streamed.remove(rel.target)
                modified[rel.target] = patchSheetDom(bytes, it)
            }
            edit(rel.target) { formulas(it, setOf("formula", "formula1", "formula2", "f")) }
        }
    }

    private fun shiftRef(e: Element, attribute: String, ops: List<SheetOp>): Boolean {
        val old = SheetBuilder.parseRange(e.getAttribute(attribute)) ?: return false
        val new = ops.fold(old as CellRange?) { r, op -> r?.let { op.range(it) } } ?: return false
        if (new != old) e.setAttribute(attribute, formatRange(new))
        return new != old
    }

    private fun afterCells(sheet: ByteArray): String {
        val end = "sheetData>".toByteArray()
        for (i in sheet.size - end.size downTo 0) if (end.indices.all { sheet[i + it] == end[it] }) return String(sheet, i, sheet.size - i, Charsets.UTF_8)
        return sheet.toString(Charsets.UTF_8)
    }

    // ---------------------------------------------------------------------- workbook.xml

    private val AFTER_CALC_PR = setOf(
        "oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes",
        "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst",
    )

    /** Gives the workbook's defined names new text; null leaves one as it is. */
    internal fun setNames(wbBytes: ByteArray, texts: List<String?>): ByteArray {
        val doc = XmlDom.parse(wbBytes)
        val names = XmlDom.firstChild(doc.documentElement, "definedNames") ?: return wbBytes
        XmlDom.childElements(names, "definedName").forEachIndexed { i, e -> texts.getOrNull(i)?.let { e.textContent = it } }
        return XmlDom.serialize(doc)
    }

    internal fun setFullCalcOnLoad(wbBytes: ByteArray): ByteArray {
        val doc = XmlDom.parse(wbBytes)
        val root = doc.documentElement ?: return wbBytes
        val existing = XmlDom.firstChild(root, "calcPr")
        val calcPr = if (existing != null) {
            existing
        } else {
            val created = XmlDom.createElement(doc, root.namespaceURI, root.prefix, "calcPr")
            val before = XmlDom.childElements(root).firstOrNull { XmlDom.localNameOf(it) in AFTER_CALC_PR }
            if (before != null) root.insertBefore(created, before) else root.appendChild(created)
            created
        }
        calcPr.setAttribute("fullCalcOnLoad", "1")
        return XmlDom.serialize(doc)
    }

    // ---------------------------------------------------------------------- DOM worksheet patcher

    private class SharedMaster(val row: Int, val col: Int, val expr: String)

    internal fun patchSheetDom(sheetBytes: ByteArray, patch: SheetPatch): ByteArray {
        val doc = XmlDom.parse(sheetBytes)
        val root = doc.documentElement ?: return sheetBytes
        val ns = root.namespaceURI ?: XmlDom.SSML_NS
        val prefix = root.prefix
        val sheetData = XmlDom.firstChild(root, "sheetData") ?: run {
            val created = XmlDom.createElement(doc, ns, prefix, "sheetData")
            root.appendChild(created)
            created
        }

        // Pass 0: insert and delete rows and columns, with all that refers to them.
        if (patch.ops.isNotEmpty()) {
            expandAllSharedFormulas(sheetData)
            for (op in patch.ops) {
                applyOp(root, sheetData, op, patch.name)
            }
        }

        // Pass 1: index existing rows and detect any shared formula master that is being edited/cleared.
        val rowElements = TreeMap<Int, Element>()
        val masters = HashMap<String, SharedMaster>()
        val brokenGroups = HashSet<String>()
        var lastRowIdx = -1
        for (rowEl in XmlDom.childElements(sheetData, "row")) {
            val rIdx = (rowEl.getAttribute("r").toIntOrNull() ?: (lastRowIdx + 2)) - 1
            lastRowIdx = rIdx
            rowElements[rIdx] = rowEl
            var nextCol = 0
            for (cEl in XmlDom.childElements(rowEl, "c")) {
                val (cr, cc) = parseCellCoord(cEl, rIdx, nextCol)
                nextCol = cc + 1
                val fEl = XmlDom.firstChild(cEl, "f") ?: continue
                if (fEl.getAttribute("t") == "shared") {
                    val si = fEl.getAttribute("si")
                    val ref = fEl.getAttribute("ref")
                    val body = fEl.textContent.orEmpty()
                    if (si.isNotEmpty() && ref.isNotEmpty() && body.isNotEmpty()) {
                        masters[si] = SharedMaster(cr, cc, body)
                        if (cellKey(cr, cc) in patch.edits || patch.formulaTexts.isNotEmpty()) brokenGroups.add(si)
                    }
                }
            }
        }

        // Expand followers of any broken shared formula group so no downstream formulas are lost.
        if (brokenGroups.isNotEmpty()) {
            for ((rIdx, rowEl) in rowElements) {
                var nextCol = 0
                for (cEl in XmlDom.childElements(rowEl, "c")) {
                    val (cr, cc) = parseCellCoord(cEl, rIdx, nextCol)
                    nextCol = cc + 1
                    val key = cellKey(cr, cc)
                    if (key in patch.edits) continue
                    val fEl = XmlDom.firstChild(cEl, "f") ?: continue
                    if (fEl.getAttribute("t") != "shared") continue
                    val si = fEl.getAttribute("si")
                    if (si !in brokenGroups) continue
                    val master = masters[si] ?: continue
                    val expanded = FormulaShifter.offsetRelative(master.expr, cr - master.row, cc - master.col)
                    fEl.removeAttribute("t")
                    fEl.removeAttribute("si")
                    fEl.removeAttribute("ref")
                    fEl.textContent = expanded
                    if (needsXmlSpacePreserve(expanded)) XmlDom.setXmlSpacePreserve(fEl)
                }
            }
        }

        // References moved in formulas that were not edited: only their text changes.
        for ((rIdx, keys) in patch.formulaTexts.keys.groupBy { keyRow(it) }) {
            val cells = indexRowCells(rowElements[rIdx] ?: continue, rIdx)
            for (k in keys) {
                val fEl = cells[keyCol(k)]?.let { XmlDom.firstChild(it, "f") } ?: continue
                val text = patch.formulaTexts.getValue(k)
                if (fEl.getAttribute("t") == "shared") for (a in listOf("t", "si", "ref")) fEl.removeAttribute(a)
                fEl.textContent = text
                if (needsXmlSpacePreserve(text)) XmlDom.setXmlSpacePreserve(fEl)
            }
        }

        // Pass 2: update/clear stale cached <v> on untouched formula cells.
        if (patch.formulaCaches.isNotEmpty()) {
            val cacheByRow = HashMap<Int, ArrayList<Pair<Int, CachedValue?>>>()
            for ((k, cv) in patch.formulaCaches) {
                if (k in patch.edits) continue
                cacheByRow.getOrPut(keyRow(k)) { ArrayList() }.add(keyCol(k) to cv)
            }
            for ((rIdx, list) in cacheByRow) {
                val rowEl = rowElements[rIdx] ?: continue
                val cells = indexRowCells(rowEl, rIdx)
                for ((cIdx, cv) in list) {
                    val cEl = cells[cIdx] ?: continue
                    if (XmlDom.firstChild(cEl, "f") == null) continue
                    applyCachedValue(doc, cEl, cv, ns, prefix)
                }
            }
        }

        fun rowAt(rIdx: Int): Element = rowElements.getOrPut(rIdx) {
            XmlDom.createElement(doc, ns, prefix, "row").also { rowEl ->
                rowEl.setAttribute("r", (rIdx + 1).toString())
                sheetData.insertBefore(rowEl, rowElements.higherEntry(rIdx)?.value)
            }
        }

        // Pass 3: apply user cell edits and style overrides in sorted (row, col) order.
        val touchedRows = TreeMap<Int, TreeMap<Int, Pair<XlsxCellValue?, Int?>>>()
        for ((k, edit) in patch.edits) {
            touchedRows.getOrPut(keyRow(k)) { TreeMap() }[keyCol(k)] = edit to patch.styleOverrides[k]
        }
        for ((k, styleIdx) in patch.styleOverrides) {
            if (k !in patch.edits) {
                touchedRows.getOrPut(keyRow(k)) { TreeMap() }[keyCol(k)] = null to styleIdx
            }
        }
        for ((rIdx, colChanges) in touchedRows) {
            if (rowElements[rIdx] == null && colChanges.values.all { (ed, s) -> ed is XlsxCellValue.Clear && s == null }) continue
            val rowEl = rowAt(rIdx)
            val cells = indexRowCells(rowEl, rIdx)
            for ((cIdx, pair) in colChanges) {
                val (edit, styleOverride) = pair
                var cEl = cells[cIdx]
                if (cEl == null) {
                    if (edit is XlsxCellValue.Clear && styleOverride == null) continue
                    cEl = XmlDom.createElement(doc, ns, prefix, "c").apply {
                        setAttribute("r", cellRef(rIdx, cIdx))
                    }
                    val after = cells.higherEntry(cIdx)?.value
                    if (after != null) rowEl.insertBefore(cEl, after) else rowEl.appendChild(cEl)
                    cells[cIdx] = cEl
                }
                if (styleOverride != null) cEl.setAttribute("s", styleOverride.toString())
                if (edit != null) applyEditToCell(doc, rowEl, cEl, edit, ns, prefix, patch.spillMetadata)
            }
        }

        // Pass 4: sizes and merged areas.
        for ((rIdx, height) in patch.rowHeights.toSortedMap()) {
            val rowEl = rowAt(rIdx)
            rowEl.setAttribute("ht", formatXmlNumber(height.toDouble()))
            rowEl.setAttribute("customHeight", "1")
            rowEl.removeAttribute("hidden")
        }
        for ((col, width) in patch.colWidths.toSortedMap()) setColumnWidth(root, sheetData, col + 1, width)
        patch.merges?.let { setMerges(root, it) }

        if (patch.ops.isNotEmpty() || touchedRows.isNotEmpty()) {
            updateDimensionElement(root, rowElements)
        }

        return XmlDom.serialize(doc)
    }

    // ---------------------------------------------------------------------- column widths, merged areas

    /** Gives column [n] (from 1) its own `<col>` with [width], split off from the range of columns it was in. */
    private fun setColumnWidth(root: Element, sheetData: Element, n: Int, width: Float) {
        val doc = root.ownerDocument
        val cols = XmlDom.firstChild(root, "cols") ?: XmlDom.createElement(doc, root.namespaceURI, root.prefix, "cols").also { root.insertBefore(it, sheetData) }
        fun bounds(e: Element): IntRange {
            val min = e.getAttribute("min").toIntOrNull() ?: 1
            return min..(e.getAttribute("max").toIntOrNull() ?: min)
        }
        val all = XmlDom.childElements(cols, "col")
        val old = all.firstOrNull { n in bounds(it) }
        val own: Element
        if (old == null) {
            own = XmlDom.createElement(doc, root.namespaceURI, root.prefix, "col")
            cols.insertBefore(own, all.firstOrNull { bounds(it).first > n })
        } else {
            val range = bounds(old)
            own = old.cloneNode(true) as Element
            cols.insertBefore(own, old)
            if (range.first < n) {
                val head = old.cloneNode(true) as Element
                head.setAttribute("max", (n - 1).toString())
                cols.insertBefore(head, own)
            }
            if (range.last > n) old.setAttribute("min", (n + 1).toString()) else cols.removeChild(old)
        }
        own.setAttribute("min", n.toString())
        own.setAttribute("max", n.toString())
        own.setAttribute("width", formatXmlNumber(width.toDouble()))
        own.setAttribute("customWidth", "1")
        own.removeAttribute("hidden")
        own.removeAttribute("bestFit")
    }

    /** What the schema puts before `<mergeCells>`. */
    private val BEFORE_MERGE_CELLS = setOf(
        "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr", "sheetProtection",
        "protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate", "customSheetViews",
    )

    /** Makes [ranges] the merged areas; those there already stay as they are written. */
    private fun setMerges(root: Element, ranges: List<CellRange>) {
        val doc = root.ownerDocument
        val old = XmlDom.firstChild(root, "mergeCells")
        if (ranges.isEmpty()) {
            old?.let { root.removeChild(it) }
            return
        }
        val list = old ?: XmlDom.createElement(doc, root.namespaceURI, root.prefix, "mergeCells").also { e ->
            root.insertBefore(e, XmlDom.childElements(root).firstOrNull { XmlDom.localNameOf(it) !in BEFORE_MERGE_CELLS })
        }
        val missing = LinkedHashSet(ranges)
        for (m in XmlDom.childElements(list, "mergeCell")) {
            if (!missing.remove(SheetBuilder.parseRange(m.getAttribute("ref")))) list.removeChild(m)
        }
        for (r in missing) {
            list.appendChild(XmlDom.createElement(doc, root.namespaceURI, root.prefix, "mergeCell").also { it.setAttribute("ref", formatRange(r)) })
        }
        list.setAttribute("count", ranges.size.toString())
    }

    // ---------------------------------------------------------------------- rows and columns inserted and deleted

    private fun expandAllSharedFormulas(sheetData: Element) {
        val masters = HashMap<String, SharedMaster>()
        var lastRowIdx = -1
        for (rowEl in XmlDom.childElements(sheetData, "row")) {
            val rIdx = (rowEl.getAttribute("r").toIntOrNull() ?: (lastRowIdx + 2)) - 1
            lastRowIdx = rIdx
            var nextCol = 0
            for (cEl in XmlDom.childElements(rowEl, "c")) {
                val (cr, cc) = parseCellCoord(cEl, rIdx, nextCol)
                nextCol = cc + 1
                val fEl = XmlDom.firstChild(cEl, "f") ?: continue
                if (fEl.getAttribute("t") != "shared") continue
                val si = fEl.getAttribute("si")
                val ref = fEl.getAttribute("ref")
                val body = fEl.textContent.orEmpty()
                if (si.isNotEmpty() && ref.isNotEmpty() && body.isNotEmpty()) {
                    masters[si] = SharedMaster(cr, cc, body)
                    fEl.removeAttribute("t")
                    fEl.removeAttribute("si")
                    fEl.removeAttribute("ref")
                } else if (si.isNotEmpty()) {
                    val master = masters[si] ?: continue
                    val expanded = FormulaShifter.offsetRelative(master.expr, cr - master.row, cc - master.col)
                    fEl.removeAttribute("t")
                    fEl.removeAttribute("si")
                    fEl.removeAttribute("ref")
                    fEl.textContent = expanded
                    if (needsXmlSpacePreserve(expanded)) XmlDom.setXmlSpacePreserve(fEl)
                }
            }
        }
    }

    private fun applyOp(root: Element, sheetData: Element, op: SheetOp, sheet: String) {
        shiftCells(sheetData, op, sheet)
        op.like?.let { like -> if (op.isRow) formatRow(sheetData, op.at, op.row(like)!!) else formatColumn(sheetData, op.at, op.col(like)!!) }
        if (!op.isRow) XmlDom.firstChild(root, "cols")?.let { shiftColumns(it, op) }

        fun ranges(container: String, item: String, attribute: String = "ref", shift: (CellRange) -> CellRange? = op::range) {
            val list = XmlDom.firstChild(root, container) ?: return
            for (e in XmlDom.childElements(list, item)) {
                val next = shiftSqref(e.getAttribute(attribute), shift)
                if (next.isEmpty()) list.removeChild(e) else e.setAttribute(attribute, next)
            }
            val left = XmlDom.childElements(list, item).size
            if (left == 0) root.removeChild(list) else if (list.hasAttribute("count")) list.setAttribute("count", left.toString())
        }
        XmlDom.firstChild(root, "dimension")?.let { shiftRef(it, "ref", listOf(op)) }
        ranges("mergeCells", "mergeCell") { op.merge(it) }
        ranges("hyperlinks", "hyperlink")
        ranges("protectedRanges", "protectedRange", "sqref")
        ranges("ignoredErrors", "ignoredError", "sqref")
        ranges("cellWatches", "cellWatch", "r")
        for (name in listOf("autoFilter", "sortState")) XmlDom.firstChild(root, name)?.let { if (!shiftFilter(it, op)) root.removeChild(it) }
        for (cf in XmlDom.childElements(root, "conditionalFormatting")) if (!shiftRule(cf, op, sheet)) root.removeChild(cf)
        XmlDom.firstChild(root, "dataValidations")?.let { list ->
            for (e in XmlDom.childElements(list, "dataValidation")) if (!shiftRule(e, op, sheet)) list.removeChild(e)
            val left = XmlDom.childElements(list, "dataValidation").size
            if (left == 0) root.removeChild(list) else list.setAttribute("count", left.toString())
        }
        XmlDom.firstChild(root, "extLst")?.let { shiftExtensions(it, op, sheet) }
        XmlDom.firstChild(root, if (op.isRow) "rowBreaks" else "colBreaks")?.let { shiftBreaks(it, op) }
        XmlDom.firstChild(root, "sheetViews")?.let { views -> for (view in XmlDom.childElements(views, "sheetView")) shiftPane(view, op) }
    }

    /** Shifts rows, cells and the formulas in them. */
    private fun shiftCells(sheetData: Element, op: SheetOp, sheet: String) {
        var lastRowIdx = -1
        for (rowEl in XmlDom.childElements(sheetData, "row")) {
            val rIdx = (rowEl.getAttribute("r").toIntOrNull() ?: (lastRowIdx + 2)) - 1
            lastRowIdx = rIdx
            val newRow = op.row(rIdx)
            if (newRow == null) {
                sheetData.removeChild(rowEl)
                continue
            }
            if (newRow != rIdx) rowEl.setAttribute("r", (newRow + 1).toString())
            // Only tells readers which columns to expect.
            if (!op.isRow) rowEl.removeAttribute("spans")
            var nextCol = 0
            for (cEl in XmlDom.childElements(rowEl, "c")) {
                val (_, cc) = parseCellCoord(cEl, rIdx, nextCol)
                nextCol = cc + 1
                val at = op.cell(rIdx, cc)
                if (at == null) {
                    rowEl.removeChild(cEl)
                    continue
                }
                if (at != rIdx to cc || !cEl.hasAttribute("r")) cEl.setAttribute("r", cellRef(at.first, at.second))
                val fEl = XmlDom.firstChild(cEl, "f") ?: continue
                shiftRef(fEl, "ref", listOf(op))
                // The input cells of a data table.
                for (a in listOf("r1", "r2")) if (fEl.hasAttribute(a)) shiftRef(fEl, a, listOf(op))
                val body = fEl.textContent.orEmpty()
                val shifted = op.formula(body, sheet, own = true)
                if (shifted != body) {
                    fEl.textContent = shifted
                    if (needsXmlSpacePreserve(shifted)) XmlDom.setXmlSpacePreserve(fEl)
                }
            }
        }
    }

    /** Adds row [at] with the formatting of the row that now is [like], but none of its values. */
    private fun formatRow(sheetData: Element, at: Int, like: Int) {
        var last = -1
        var source: Element? = null
        var next: Element? = null
        for (e in XmlDom.childElements(sheetData, "row")) {
            last = (e.getAttribute("r").toIntOrNull() ?: (last + 2)) - 1
            if (last == like) source = e
            if (last > at && next == null) next = e
        }
        val from = source ?: return
        val row = from.cloneNode(false) as Element
        for (i in row.attributes.length - 1 downTo 0) row.attributes.item(i).nodeName.let { if (it != "s" && it != "customFormat") row.removeAttribute(it) }
        row.setAttribute("r", (at + 1).toString())
        for (c in XmlDom.childElements(from, "c")) {
            if (c.styled()) row.appendChild(formatOf(c, at, parseCellCoord(c, like, 0).second))
        }
        if (row.hasChildNodes() || row.hasAttribute("s")) sheetData.insertBefore(row, next)
    }

    /** Adds the cells of column [at] with the formatting of those in what now is column [like]. */
    private fun formatColumn(sheetData: Element, at: Int, like: Int) {
        var last = -1
        for (row in XmlDom.childElements(sheetData, "row")) {
            last = (row.getAttribute("r").toIntOrNull() ?: (last + 2)) - 1
            val cells = indexRowCells(row, last)
            val from = cells[like]?.takeIf { it.styled() } ?: continue
            row.insertBefore(formatOf(from, last, at), cells.higherEntry(at)?.value)
        }
    }

    private fun Element.styled() = getAttribute("s").let { it.isNotEmpty() && it != "0" }

    private fun formatOf(cell: Element, row: Int, col: Int): Element {
        val style = cell.getAttribute("s")
        return (cell.cloneNode(false) as Element).apply {
            for (i in attributes.length - 1 downTo 0) removeAttribute(attributes.item(i).nodeName)
            setAttribute("r", cellRef(row, col))
            setAttribute("s", style)
        }
    }

    /** As in Excel, a new column is as wide as the one on its left, unless that is hidden. */
    private fun shiftColumns(cols: Element, op: SheetOp) {
        val n = op.at + 1
        for (e in XmlDom.childElements(cols, "col")) {
            val first = e.getAttribute("min").toIntOrNull() ?: continue
            val last = e.getAttribute("max").toIntOrNull() ?: first
            fun put(on: Element, from: Int, to: Int) {
                on.setAttribute("min", from.toString())
                on.setAttribute("max", min(to, SheetBuilder.MAX_COLS).toString())
            }
            if (op.delta < 0) {
                if (first == n && last == n) cols.removeChild(e) else put(e, if (first > n) first - 1 else first, if (last >= n) last - 1 else last)
            } else if (first >= n) {
                if (first >= SheetBuilder.MAX_COLS) cols.removeChild(e) else put(e, first + 1, last + 1)
            } else if (last >= n - 1) {
                if (e.getAttribute("hidden") !in setOf("1", "true")) put(e, first, last + 1) else if (last >= n) {
                    val rest = e.cloneNode(true) as Element
                    put(e, first, n - 1)
                    if (n < SheetBuilder.MAX_COLS) {
                        put(rest, n + 1, last + 1)
                        cols.insertBefore(rest, e.nextSibling)
                    }
                }
            }
        }
        if (XmlDom.childElements(cols, "col").isEmpty()) cols.parentNode.removeChild(cols)
    }

    /** Shifts a filter or the state of a sort; false when nothing is left of its range. */
    private fun shiftFilter(e: Element, op: SheetOp): Boolean {
        val old = SheetBuilder.parseRange(e.getAttribute("ref")) ?: return true
        val new = op.range(old) ?: return false
        e.setAttribute("ref", formatRange(new))
        for (c in XmlDom.childElements(e)) when (XmlDom.localNameOf(c)) {
            "filterColumn" -> {
                val id = c.getAttribute("colId").toIntOrNull()?.takeIf { !op.isRow } ?: continue
                val col = op.col(old.firstCol + id)
                if (col == null) e.removeChild(c) else c.setAttribute("colId", (col - new.firstCol).toString())
            }
            "sortCondition", "sortState" -> if (!shiftFilter(c, op)) e.removeChild(c)
        }
        return XmlDom.localNameOf(e) != "sortState" || XmlDom.childElements(e, "sortCondition").isNotEmpty()
    }

    private fun shiftSqref(sqref: String, shift: (CellRange) -> CellRange?): String =
        sqref.split(' ', '\n', '\t', '\r').filter { it.isNotEmpty() }.mapNotNull { tok -> SheetBuilder.parseRange(tok).let { r -> if (r == null) tok else shift(r)?.let { formatRange(it) } } }.joinToString(" ")

    /**
     * Shifts a rule for the cells of a range: a conditional format or a validation. False when none of the cells are left.
     * Its formulas are as for the first cell, so that they change when another one becomes the first.
     */
    private fun shiftRule(rule: Element, op: SheetOp, sheet: String): Boolean {
        val inside = XmlDom.firstChild(rule, "sqref")
        val old = inside?.textContent ?: rule.getAttribute("sqref")
        val new = shiftSqref(old, op::range)
        if (new.isEmpty()) return old.isBlank()
        if (inside != null) inside.textContent = new else rule.setAttribute("sqref", new)
        fun first(sqref: String) = sqref.split(' ').mapNotNull { SheetBuilder.parseRange(it) }.minOfOrNull { if (op.isRow) it.firstRow else it.firstCol }
        val before = first(old)
        val after = first(new)?.let { if (op.delta < 0 && it >= op.at) it + 1 else if (op.delta > 0 && it > op.at) it - 1 else it }
        val by = if (before == null || after == null) 0 else after - before
        fun formulas(e: Element) {
            for (c in XmlDom.childElements(e)) {
                // Those of an extension have the formula itself one level further in.
                if (XmlDom.localNameOf(c) !in RULE_FORMULAS || XmlDom.childElements(c).isNotEmpty()) formulas(c) else {
                    val text = c.textContent.orEmpty()
                    val next = op.formula(FormulaShifter.offsetRelative(text, if (op.isRow) by else 0, if (op.isRow) 0 else by), sheet, own = true)
                    if (next != text) c.textContent = next
                }
            }
        }
        formulas(rule)
        return true
    }

    private val RULE_FORMULAS = setOf("formula", "formula1", "formula2", "f")

    /** Lists in extensions that are of no use, and not allowed, without anything in them. */
    private val RULE_LISTS = setOf("conditionalFormattings", "dataValidations", "sparklines", "sparklineGroup", "sparklineGroups", "ext", "extLst")

    /** Shifts what newer versions of Excel keep apart: more conditional formats and validations, and sparklines. */
    private fun shiftExtensions(node: Element, op: SheetOp, sheet: String) {
        for (child in XmlDom.childElements(node)) {
            if (XmlDom.firstChild(child, "sqref") != null) {
                if (!shiftRule(child, op, sheet)) node.removeChild(child)
            } else if (XmlDom.localNameOf(child) == "f") {
                child.textContent = op.formula(child.textContent.orEmpty(), sheet, own = true)
            } else {
                val some = XmlDom.childElements(child).isNotEmpty()
                shiftExtensions(child, op, sheet)
                if (some && XmlDom.localNameOf(child) in RULE_LISTS && XmlDom.childElements(child).none { it.localName !in RULE_FORMULAS && !it.localName.startsWith("color") }) node.removeChild(child)
            }
        }
        if (node.hasAttribute("count") && XmlDom.localNameOf(node) in RULE_LISTS) node.setAttribute("count", XmlDom.childElements(node).size.toString())
        if (XmlDom.localNameOf(node) == "extLst" && XmlDom.childElements(node).isEmpty()) node.parentNode?.removeChild(node)
    }

    /** Page breaks are before the row or column they are counted by. */
    private fun shiftBreaks(list: Element, op: SheetOp) {
        val seen = HashSet<Int>()
        for (e in XmlDom.childElements(list, "brk")) {
            val id = e.getAttribute("id").toIntOrNull() ?: continue
            val next = if (id > op.at) id + op.delta else id
            if (next > 0 && seen.add(next)) e.setAttribute("id", next.toString()) else list.removeChild(e)
        }
        val left = XmlDom.childElements(list, "brk")
        if (left.isEmpty()) list.parentNode.removeChild(list) else {
            list.setAttribute("count", left.size.toString())
            list.setAttribute("manualBreakCount", left.count { it.getAttribute("man") in setOf("1", "true") }.toString())
        }
    }

    /** Shifts which rows and columns are frozen. */
    private fun shiftPane(view: Element, op: SheetOp) {
        val pane = XmlDom.firstChild(view, "pane") ?: return
        // Otherwise it is split at a place, not after a number of rows and columns.
        if (!pane.getAttribute("state").startsWith("frozen")) return
        fun split(name: String, rows: Boolean): Boolean {
            val n = pane.getAttribute(name).toDoubleOrNull()?.toInt() ?: 0
            val next = op.frozen(n, rows)
            if (next == 0) pane.removeAttribute(name) else if (next != n) pane.setAttribute(name, next.toString())
            return n > 0 && next == 0
        }
        val lostRows = split("ySplit", rows = true)
        val lostCols = split("xSplit", rows = false)
        SheetBuilder.parseRef(pane.getAttribute("topLeftCell"))?.let { (r, c) -> pane.setAttribute("topLeftCell", cellRef(op.anchorRow(r), op.anchorCol(c))) }
        if (lostRows || lostCols) {
            XmlDom.removeChildren(view, "selection")
            when {
                pane.hasAttribute("ySplit") -> pane.setAttribute("activePane", "bottomLeft")
                pane.hasAttribute("xSplit") -> pane.setAttribute("activePane", "topRight")
                else -> view.removeChild(pane)
            }
        }
    }

    private fun updateDimensionElement(root: Element, rowElements: TreeMap<Int, Element>) {
        val dim = XmlDom.firstChild(root, "dimension") ?: return
        var minR = Int.MAX_VALUE
        var maxR = -1
        var minC = Int.MAX_VALUE
        var maxC = -1
        for ((rIdx, rowEl) in rowElements) {
            var nextCol = 0
            for (cEl in XmlDom.childElements(rowEl, "c")) {
                val (_, cc) = parseCellCoord(cEl, rIdx, nextCol)
                nextCol = cc + 1
                if (rIdx < minR) minR = rIdx
                if (rIdx > maxR) maxR = rIdx
                if (cc < minC) minC = cc
                if (cc > maxC) maxC = cc
            }
        }
        if (maxR >= 0 && maxC >= 0) {
            dim.setAttribute("ref", formatRange(CellRange(minR, minC, maxR, maxC)))
        }
    }

    /**
     * Shifts the rows and columns that the corners of `<xdr:from>` and `<xdr:to>` are in, in `xl/drawings/drawingN.xml`.
     * What is not to be sized or moved with its cells gets corners that leave it so.
     */
    private fun patchDrawingXml(bytes: ByteArray, patch: SheetPatch): ByteArray {
        val ops = patch.ops
        val doc = XmlDom.parse(bytes)
        val root = doc.documentElement ?: return bytes
        var changed = false
        fun set(e: Element, value: String) {
            if (e.textContent.trim() == value) return
            e.textContent = value
            changed = true
        }
        for (anchor in XmlDom.childElements(root)) {
            val name = XmlDom.localNameOf(anchor)
            if (name != "twoCellAnchor" && name != "oneCellAnchor") continue
            val editAs = anchor.getAttribute("editAs")
            for (side in listOf("row", "col")) {
                fun index(corner: String) = XmlDom.firstChild(anchor, corner)?.let { XmlDom.firstChild(it, side) }
                if (name == "twoCellAnchor" && (editAs == "oneCell" || editAs == "absolute") && patch.before != null && patch.after != null) {
                    val was = if (side == "row") SheetEdges.rows(patch.before) else SheetEdges.columns(patch.before)
                    val now = if (side == "row") SheetEdges.rows(patch.after) else SheetEdges.columns(patch.after)
                    val ends = listOf("from", "to").map { index(it) to XmlDom.firstChild(XmlDom.firstChild(anchor, it) ?: continue, side + "Off") }
                    val old = ends.map { (i, off) -> (i?.textContent?.trim()?.toIntOrNull() ?: continue) to (off?.textContent?.trim()?.toFloatOrNull() ?: 0f) / EMU_PER_PT }
                    val at = old.map { (i, off) -> was.start(i) + off }
                    val first = old[0].first
                    val moved = ops.fold(first) { i, op -> if (side == "row") op.anchorRow(i) else op.anchorCol(i) }
                    val start = if (editAs == "absolute") at[0] else now.start(moved) + old[0].second
                    for ((n, end) in ends.withIndex()) {
                        val place = start + at[n] - at[0]
                        // The cell it was in, moved along, is right as long as the cells between are as wide as they were.
                        val same = old[n].first + if (editAs == "absolute") 0 else moved - first
                        if (abs(now.start(same) + old[n].second - place) < 0.5f) {
                            set(end.first!!, same.toString())
                        } else {
                            val (i, off) = now.locate(place)
                            set(end.first!!, i.toString())
                            end.second?.let { set(it, (off * EMU_PER_PT).toLong().toString()) }
                        }
                    }
                    continue
                }
                var least = 0
                for (e in listOfNotNull(index("from"), index("to"))) {
                    val old = e.textContent.trim().toIntOrNull() ?: continue
                    val new = max(least, ops.fold(old) { i, op -> if (side == "row") op.anchorRow(i) else op.anchorCol(i) })
                    set(e, new.toString())
                    least = new
                }
            }
        }
        return if (changed) XmlDom.serialize(doc) else bytes
    }

    private fun parseCellCoord(cEl: Element, rowIdx: Int, fallbackCol: Int): Pair<Int, Int> {
        val ref = cEl.getAttribute("r")
        if (ref.isNotEmpty()) SheetBuilder.parseRef(ref)?.let { return it }
        return rowIdx to fallbackCol
    }

    private fun indexRowCells(rowEl: Element, rowIdx: Int): TreeMap<Int, Element> {
        val map = TreeMap<Int, Element>()
        var nextCol = 0
        for (cEl in XmlDom.childElements(rowEl, "c")) {
            val (_, cc) = parseCellCoord(cEl, rowIdx, nextCol)
            nextCol = cc + 1
            map[cc] = cEl
        }
        return map
    }

    private fun applyEditToCell(
        doc: Document,
        rowEl: Element,
        cEl: Element,
        edit: XlsxCellValue,
        ns: String,
        prefix: String?,
        spillMetadata: Int,
    ) {
        // Keep `s` (style index) and any unknown attributes completely intact, but not what is said of the old formula and value.
        cEl.removeAttribute("cm")
        cEl.removeAttribute("vm")
        XmlDom.removeChildren(cEl, "f")
        XmlDom.removeChildren(cEl, "v")
        XmlDom.removeChildren(cEl, "is")
        val extLst = XmlDom.firstChild(cEl, "extLst")
        fun insertChild(el: Element) {
            if (extLst != null) cEl.insertBefore(el, extLst) else cEl.appendChild(el)
        }

        when (edit) {
            XlsxCellValue.Clear -> {
                cEl.removeAttribute("t")
                if (!cEl.hasAttribute("s") && extLst == null) rowEl.removeChild(cEl)
            }
            is XlsxCellValue.Text -> {
                cEl.setAttribute("t", "inlineStr")
                val isEl = XmlDom.createElement(doc, ns, prefix, "is")
                val tEl = XmlDom.createElement(doc, ns, prefix, "t")
                XmlDom.setXmlSpacePreserve(tEl)
                tEl.textContent = edit.text
                isEl.appendChild(tEl)
                insertChild(isEl)
            }
            is XlsxCellValue.Number -> {
                cEl.removeAttribute("t")
                val vEl = XmlDom.createElement(doc, ns, prefix, "v")
                vEl.textContent = formatXmlNumber(edit.value)
                insertChild(vEl)
            }
            is XlsxCellValue.Bool -> {
                cEl.setAttribute("t", "b")
                val vEl = XmlDom.createElement(doc, ns, prefix, "v")
                vEl.textContent = if (edit.value) "1" else "0"
                insertChild(vEl)
            }
            is XlsxCellValue.Formula -> {
                val fEl = XmlDom.createElement(doc, ns, prefix, "f")
                val expr = edit.expr.removePrefix("=")
                if (needsXmlSpacePreserve(expr)) XmlDom.setXmlSpacePreserve(fEl)
                fEl.textContent = expr
                edit.array?.let {
                    fEl.setAttribute("t", "array")
                    fEl.setAttribute("ref", formatRange(it.range))
                    if (it.dynamic) cEl.setAttribute("cm", spillMetadata.toString())
                }
                insertChild(fEl)
                applyCachedValue(doc, cEl, edit.cached, ns, prefix)
            }
            is XlsxCellValue.Filled -> applyCachedValue(doc, cEl, edit.value, ns, prefix)
        }
    }

    private fun applyCachedValue(
        doc: Document,
        cEl: Element,
        cached: CachedValue?,
        ns: String,
        prefix: String?,
    ) {
        XmlDom.removeChildren(cEl, "v")
        XmlDom.removeChildren(cEl, "is")
        // What more there was to the old value, such as which error #VALUE! stands for.
        cEl.removeAttribute("vm")
        val extLst = XmlDom.firstChild(cEl, "extLst")
        fun insertV(text: String) {
            val vEl = XmlDom.createElement(doc, ns, prefix, "v")
            vEl.textContent = text
            if (extLst != null) cEl.insertBefore(vEl, extLst) else cEl.appendChild(vEl)
        }
        when (cached) {
            null -> cEl.removeAttribute("t")
            is CachedValue.Num -> {
                cEl.removeAttribute("t")
                insertV(formatXmlNumber(cached.value))
            }
            is CachedValue.Bool -> {
                cEl.setAttribute("t", "b")
                insertV(if (cached.value) "1" else "0")
            }
            is CachedValue.Str -> {
                cEl.setAttribute("t", "str")
                insertV(cached.value)
            }
            is CachedValue.Err -> {
                cEl.setAttribute("t", "e")
                insertV(cached.code)
            }
        }
    }

    // ---------------------------------------------------------------------- Streaming worksheet patcher (large sheets)

    /**
     * Streaming fallback for very large worksheets (>4 MB): streams XML pull events straight to
     * [output] without building a DOM tree, rewriting only edited/formula-affected cells and
     * inserting new rows in sorted `r` order.
     */
    internal fun patchSheetStream(input: InputStream, output: OutputStream, patch: SheetPatch) {
        val editsByRow = TreeMap<Int, TreeMap<Int, XlsxCellValue>>()
        for ((k, edit) in patch.edits) editsByRow.getOrPut(keyRow(k)) { TreeMap() }[keyCol(k)] = edit
        val stylesByRow = TreeMap<Int, TreeMap<Int, Int>>()
        for ((k, s) in patch.styleOverrides) stylesByRow.getOrPut(keyRow(k)) { TreeMap() }[keyCol(k)] = s
        val cachesByRow = HashMap<Int, HashMap<Int, CachedValue?>>()
        for ((k, cv) in patch.formulaCaches) {
            if (k !in patch.edits) cachesByRow.getOrPut(keyRow(k)) { HashMap() }[keyCol(k)] = cv
        }

        val masters = HashMap<String, SharedMaster>()
        val brokenGroups = HashSet<String>()
        val p = Xml.newParser(input)
        val w = BufferedWriter(OutputStreamWriter(output, Charsets.UTF_8), 32 * 1024)
        w.write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>")

        var inSheetData = false
        var currentRowIdx = -1
        var currentRowNextCol = 0
        var remainingRowEdits: TreeMap<Int, XlsxCellValue>? = null
        var remainingRowStyles: TreeMap<Int, Int>? = null
        var currentRowCaches: HashMap<Int, CachedValue?>? = null
        val allNewRowIndices = TreeMap<Int, Boolean>().apply {
            for (r in editsByRow.keys) put(r, true)
            for (r in stylesByRow.keys) put(r, true)
        }
        val pendingNewRows = ArrayDeque<Int>(allNewRowIndices.keys)

        // Track open cell state when inside a cell we might need to rewrite or expand.
        var inCell = false
        var cellRow = -1
        var cellCol = -1
        var cellRefStr = ""
        var cellAttrs: List<Pair<String, String>> = emptyList()
        var cellEdit: XlsxCellValue? = null
        var cellCacheUpdate: Pair<Boolean, CachedValue?> = false to null
        var cellHasSharedFormula = false
        var cellSharedSi = ""
        var cellSharedRef = ""
        var cellFormulaBuf: StringBuilder? = null
        var rawCellBuf: StringBuilder? = null
        var inF = false
        var skipDepth = 0

        fun withStyleOverride(attrs: List<Pair<String, String>>, styleOverride: Int?): List<Pair<String, String>> {
            if (styleOverride == null) return attrs
            val out = attrs.filter { it.first != "s" }.toMutableList()
            out.add("s" to styleOverride.toString())
            return out
        }

        fun flushNewRowsBefore(beforeRowIdx: Int) {
            while (pendingNewRows.isNotEmpty() && pendingNewRows.first() < beforeRowIdx) {
                val nr = pendingNewRows.removeFirst()
                val colEdits = editsByRow[nr]
                val colStyles = stylesByRow[nr]
                val cols = TreeMap<Int, Pair<XlsxCellValue?, Int?>>()
                colEdits?.forEach { (c, e) -> cols[c] = e to colStyles?.get(c) }
                colStyles?.forEach { (c, s) -> if (c !in cols) cols[c] = null to s }
                if (cols.values.all { (ed, s) -> ed is XlsxCellValue.Clear && s == null }) continue
                w.write("<row r=\"")
                w.write((nr + 1).toString())
                w.write("\">")
                for ((nc, pair) in cols) {
                    val (ed, s) = pair
                    if (ed is XlsxCellValue.Clear && s == null) continue
                    val attrs = if (s != null) listOf("s" to s.toString()) else emptyList()
                    writeStreamCell(w, cellRef(nr, nc), attrs, ed ?: XlsxCellValue.Clear, spillMetadata = patch.spillMetadata)
                }
                w.write("</row>")
            }
        }

        fun flushNewCellsBefore(beforeCol: Int) {
            val eMap = remainingRowEdits
            val sMap = remainingRowStyles
            if (eMap == null && sMap == null) return
            while (true) {
                val nextE = eMap?.takeIf { it.isNotEmpty() }?.firstKey()?.takeIf { it < beforeCol }
                val nextS = sMap?.takeIf { it.isNotEmpty() }?.firstKey()?.takeIf { it < beforeCol }
                val nc = when {
                    nextE != null && nextS != null -> minOf(nextE, nextS)
                    nextE != null -> nextE
                    nextS != null -> nextS
                    else -> break
                }
                val ed = eMap?.remove(nc)
                val s = sMap?.remove(nc)
                if (ed is XlsxCellValue.Clear && s == null) continue
                val attrs = if (s != null) listOf("s" to s.toString()) else emptyList()
                writeStreamCell(w, cellRef(currentRowIdx, nc), attrs, ed ?: XlsxCellValue.Clear, spillMetadata = patch.spillMetadata)
            }
        }

        var ev = p.eventType
        while (ev != XmlPullParser.END_DOCUMENT) {
            when (ev) {
                XmlPullParser.START_TAG -> {
                    val name = p.name
                    if (skipDepth > 0) {
                        if (cellEdit == null) appendStartTag(rawCellBuf!!, p)
                        if (inCell && name == "f") {
                            cellHasSharedFormula = p.getAttributeValue(null, "t") == "shared"
                            if (cellHasSharedFormula) {
                                cellSharedSi = p.getAttributeValue(null, "si").orEmpty()
                                cellSharedRef = p.getAttributeValue(null, "ref").orEmpty()
                            }
                            inF = true
                            cellFormulaBuf = StringBuilder()
                        }
                        skipDepth++
                    } else if (inSheetData && name == "row") {
                        val rIdx = (p.getAttributeValue(null, "r")?.toIntOrNull() ?: (currentRowIdx + 2)) - 1
                        flushNewRowsBefore(rIdx)
                        pendingNewRows.remove(rIdx)
                        currentRowIdx = rIdx
                        currentRowNextCol = 0
                        remainingRowEdits = editsByRow[rIdx]?.let { TreeMap(it) }
                        remainingRowStyles = stylesByRow[rIdx]?.let { TreeMap(it) }
                        currentRowCaches = cachesByRow[rIdx]
                        writeStartTag(w, p)
                    } else if (inSheetData && currentRowIdx >= 0 && name == "c") {
                        val rawRef = p.getAttributeValue(null, "r")
                        val coord = rawRef?.let { SheetBuilder.parseRef(it) } ?: (currentRowIdx to currentRowNextCol)
                        cellRow = coord.first
                        cellCol = coord.second
                        currentRowNextCol = cellCol + 1
                        cellRefStr = rawRef ?: cellRef(cellRow, cellCol)
                        flushNewCellsBefore(cellCol)
                        val ed = remainingRowEdits?.remove(cellCol)
                        val styleOv = remainingRowStyles?.remove(cellCol)
                        val hasCache = currentRowCaches?.containsKey(cellCol) == true
                        val cacheVal = currentRowCaches?.get(cellCol)
                        inCell = true
                        cellAttrs = withStyleOverride(collectAttrs(p), styleOv)
                        cellEdit = ed
                        cellCacheUpdate = hasCache to cacheVal
                        cellHasSharedFormula = false
                        cellSharedSi = ""
                        cellSharedRef = ""
                        cellFormulaBuf = null
                        rawCellBuf = null
                        inF = false
                        if (ed != null) {
                            skipDepth = 1
                        } else if (hasCache || brokenGroups.isNotEmpty()) {
                            rawCellBuf = StringBuilder(128).also { appendStartTagWithAttrs(it, p, cellAttrs) }
                            skipDepth = 1
                        } else if (styleOv != null) {
                            val sb = StringBuilder(64)
                            appendStartTagWithAttrs(sb, p, cellAttrs)
                            w.write(sb.toString())
                        } else {
                            // Fast verbatim copy of untouched cell (still watch for shared masters!).
                            writeStartTag(w, p)
                        }
                    } else if (inCell && name == "f") {
                        if (p.getAttributeValue(null, "t") == "shared") {
                            cellHasSharedFormula = true
                            cellSharedSi = p.getAttributeValue(null, "si").orEmpty()
                            cellSharedRef = p.getAttributeValue(null, "ref").orEmpty()
                            if (cellSharedSi.isNotEmpty() && cellSharedRef.isNotEmpty()) {
                                inF = true
                                cellFormulaBuf = StringBuilder()
                            }
                        }
                        writeStartTag(w, p)
                    } else {
                        if (name == "sheetData") inSheetData = true
                        writeStartTag(w, p)
                    }
                }
                XmlPullParser.TEXT -> {
                    val txt = p.text ?: ""
                    if (skipDepth > 0) {
                        if (cellEdit == null) appendXmlText(rawCellBuf!!, txt)
                        if (inF) cellFormulaBuf?.append(txt)
                    } else {
                        if (inF) cellFormulaBuf?.append(txt)
                        writeXmlText(w, txt)
                    }
                }
                XmlPullParser.END_TAG -> {
                    val name = p.name
                    if (skipDepth > 0) {
                        if (cellEdit == null) appendEndTag(rawCellBuf!!, p)
                        skipDepth--
                        if (inF && name == "f") {
                            inF = false
                            val expr = cellFormulaBuf?.toString().orEmpty()
                            if (cellHasSharedFormula && cellSharedSi.isNotEmpty() && cellSharedRef.isNotEmpty() && expr.isNotEmpty()) {
                                masters[cellSharedSi] = SharedMaster(cellRow, cellCol, expr)
                                if (cellEdit != null) brokenGroups.add(cellSharedSi)
                            }
                        }
                        if (skipDepth == 0 && name == "c") {
                            val ed = cellEdit
                            if (ed != null) {
                                if (ed !is XlsxCellValue.Clear || cellAttrs.any { it.first == "s" }) {
                                    writeStreamCell(w, cellRefStr, cellAttrs, ed, spillMetadata = patch.spillMetadata)
                                }
                            } else {
                                writeBufferedUntouchedCell(
                                    w, rawCellBuf!!.toString(), cellRefStr, cellAttrs,
                                    cellHasSharedFormula, cellSharedSi, cellSharedRef,
                                    cellFormulaBuf?.toString(), cellCacheUpdate, masters, brokenGroups,
                                    cellRow, cellCol,
                                )
                            }
                            rawCellBuf = null
                            inCell = false
                        }
                    } else {
                        if (inF && name == "f") {
                            inF = false
                            val expr = cellFormulaBuf?.toString().orEmpty()
                            if (cellSharedSi.isNotEmpty() && cellSharedRef.isNotEmpty() && expr.isNotEmpty()) {
                                masters[cellSharedSi] = SharedMaster(cellRow, cellCol, expr)
                            }
                        }
                        if (name == "c") inCell = false
                        if (inSheetData && name == "row") {
                            flushNewCellsBefore(Int.MAX_VALUE)
                            remainingRowEdits = null
                            remainingRowStyles = null
                            currentRowCaches = null
                            w.write("</row>")
                        } else if (inSheetData && name == "sheetData") {
                            flushNewRowsBefore(Int.MAX_VALUE)
                            inSheetData = false
                            w.write("</sheetData>")
                        } else {
                            writeEndTag(w, p)
                        }
                    }
                }
            }
            ev = p.next()
        }
        w.flush()
    }

    private fun writeBufferedUntouchedCell(
        w: BufferedWriter,
        rawXml: String,
        ref: String,
        attrs: List<Pair<String, String>>,
        hasShared: Boolean,
        sharedSi: String,
        sharedRef: String,
        formulaText: String?,
        cacheUpdate: Pair<Boolean, CachedValue?>,
        masters: Map<String, SharedMaster>,
        brokenGroups: Set<String>,
        row: Int,
        col: Int,
    ) {
        val expand = hasShared && sharedSi.isNotEmpty() && sharedRef.isEmpty() && sharedSi in brokenGroups
        if (expand) {
            val expr = masters[sharedSi]?.let { FormulaShifter.offsetRelative(it.expr, row - it.row, col - it.col) }
            if (expr != null) {
                val old = formulaElement(rawXml)
                if (cacheUpdate.first || old == null) {
                    writeStreamCell(w, ref, attrs, XlsxCellValue.Formula(expr, cacheUpdate.second))
                } else {
                    // Its value still holds.
                    w.write(rawXml, 0, old.first)
                    writeFormula(w, expr)
                    w.write(rawXml, old.last + 1, rawXml.length - old.last - 1)
                }
                return
            }
        }
        if (cacheUpdate.first && formulaText != null) {
            // The formula stays as it is: shared by other cells, or an array's.
            val element = formulaElement(rawXml)
            writeStreamCell(w, ref, attrs, XlsxCellValue.Formula(formulaText, cacheUpdate.second), element?.let { rawXml.substring(it) })
            return
        }
        w.write(rawXml)
    }

    private val FORMULA_START = Regex("""<((?:[\w.-]+:)?)f(?=[\s>])""")

    /** Where the formula is in the XML of a cell as [appendStartTag] writes it, always with an end tag. */
    private fun formulaElement(cellXml: String): IntRange? {
        val start = FORMULA_START.find(cellXml) ?: return null
        val endTag = "</${start.groupValues[1]}f>"
        val end = cellXml.indexOf(endTag, start.range.first)
        return if (end < 0) null else start.range.first until end + endTag.length
    }

    private fun writeFormula(w: BufferedWriter, expr: String, array: ArrayRef? = null) {
        w.write("<f")
        if (array != null) w.write(" t=\"array\" ref=\"${formatRange(array.range)}\"")
        if (needsXmlSpacePreserve(expr)) w.write(" xml:space=\"preserve\"")
        w.write('>'.code)
        writeXmlText(w, expr)
        w.write("</f>")
    }

    /** With [formulaXml], that is written for the formula of [edit]. */
    private fun writeStreamCell(w: BufferedWriter, ref: String, origAttrs: List<Pair<String, String>>, edit: XlsxCellValue, formulaXml: String? = null, spillMetadata: Int = 0) {
        w.write("<c r=\"")
        w.write(ref)
        w.write('"'.code)
        for ((k, v) in origAttrs) {
            if (k == "r" || k == "t" || k == "vm" || (k == "cm" && formulaXml == null)) continue
            w.write(' '.code); w.write(k); w.write("=\""); writeXmlAttr(w, v); w.write('"'.code)
        }
        fun type(value: CachedValue?) {
            val t = when (value) {
                is CachedValue.Bool -> "b"
                is CachedValue.Str -> "str"
                is CachedValue.Err -> "e"
                else -> return
            }
            w.write(" t=\""); w.write(t); w.write('"'.code)
        }
        fun value(v: CachedValue?) {
            when (v) {
                null -> Unit
                is CachedValue.Num -> { w.write("<v>"); w.write(formatXmlNumber(v.value)); w.write("</v>") }
                is CachedValue.Bool -> { w.write("<v>"); w.write(if (v.value) "1" else "0"); w.write("</v>") }
                is CachedValue.Str -> { w.write("<v>"); writeXmlText(w, v.value); w.write("</v>") }
                is CachedValue.Err -> { w.write("<v>"); writeXmlText(w, v.code); w.write("</v>") }
            }
        }
        when (edit) {
            XlsxCellValue.Clear -> w.write("/>")
            is XlsxCellValue.Filled -> {
                type(edit.value)
                w.write('>'.code)
                value(edit.value)
                w.write("</c>")
            }
            is XlsxCellValue.Text -> {
                w.write(" t=\"inlineStr\"><is><t xml:space=\"preserve\">")
                writeXmlText(w, edit.text)
                w.write("</t></is></c>")
            }
            is XlsxCellValue.Number -> {
                w.write("><v>")
                w.write(formatXmlNumber(edit.value))
                w.write("</v></c>")
            }
            is XlsxCellValue.Bool -> {
                w.write(" t=\"b\"><v>")
                w.write(if (edit.value) "1" else "0")
                w.write("</v></c>")
            }
            is XlsxCellValue.Formula -> {
                type(edit.cached)
                if (edit.array?.dynamic == true) w.write(" cm=\"$spillMetadata\"")
                val expr = edit.expr.removePrefix("=")
                w.write('>'.code)
                if (formulaXml != null) w.write(formulaXml) else writeFormula(w, expr, edit.array)
                value(edit.cached)
                w.write("</c>")
            }
        }
    }

    private fun collectAttrs(p: XmlPullParser): List<Pair<String, String>> {
        val n = p.attributeCount
        if (n == 0) return emptyList()
        val out = ArrayList<Pair<String, String>>(n)
        for (i in 0 until n) {
            val prefix = p.getAttributePrefix(i)
            val name = p.getAttributeName(i)
            val qName = if (prefix.isNullOrEmpty()) name else "$prefix:$name"
            out.add(qName to p.getAttributeValue(i))
        }
        return out
    }

    private fun appendStartTagWithAttrs(sb: StringBuilder, p: XmlPullParser, attrs: List<Pair<String, String>>) {
        sb.append('<')
        val prefix = p.prefix
        if (!prefix.isNullOrEmpty()) sb.append(prefix).append(':')
        sb.append(p.name)
        for ((k, v) in attrs) {
            sb.append(' ').append(k).append("=\"")
            appendXmlAttr(sb, v)
            sb.append('"')
        }
        sb.append('>')
    }

    private fun writeStartTag(w: BufferedWriter, p: XmlPullParser) {
        val sb = StringBuilder(64)
        appendStartTag(sb, p)
        w.write(sb.toString())
    }

    private fun appendStartTag(sb: StringBuilder, p: XmlPullParser) {
        sb.append('<')
        val prefix = p.prefix
        if (!prefix.isNullOrEmpty()) {
            sb.append(prefix).append(':')
        }
        sb.append(p.name)
        val nsStart = p.getNamespaceCount(p.depth - 1)
        val nsEnd = p.getNamespaceCount(p.depth)
        for (i in nsStart until nsEnd) {
            val np = p.getNamespacePrefix(i)
            val nu = p.getNamespaceUri(i) ?: ""
            sb.append(" xmlns")
            if (!np.isNullOrEmpty()) sb.append(':').append(np)
            sb.append("=\"")
            appendXmlAttr(sb, nu)
            sb.append('"')
        }
        for (i in 0 until p.attributeCount) {
            val ap = p.getAttributePrefix(i)
            val an = p.getAttributeName(i)
            val av = p.getAttributeValue(i)
            sb.append(' ')
            if (!ap.isNullOrEmpty()) sb.append(ap).append(':')
            sb.append(an).append("=\"")
            appendXmlAttr(sb, av)
            sb.append('"')
        }
        sb.append('>')
    }

    private fun writeEndTag(w: BufferedWriter, p: XmlPullParser) {
        w.write("</")
        val prefix = p.prefix
        if (!prefix.isNullOrEmpty()) {
            w.write(prefix); w.write(':'.code)
        }
        w.write(p.name)
        w.write('>'.code)
    }

    private fun appendEndTag(sb: StringBuilder, p: XmlPullParser) {
        sb.append("</")
        val prefix = p.prefix
        if (!prefix.isNullOrEmpty()) sb.append(prefix).append(':')
        sb.append(p.name).append('>')
    }

    private fun writeXmlText(w: BufferedWriter, s: String) {
        for (i in s.indices) {
            when (val c = s[i]) {
                '&' -> w.write("&amp;")
                '<' -> w.write("&lt;")
                '>' -> w.write("&gt;")
                else -> w.write(c.code)
            }
        }
    }

    private fun appendXmlText(sb: StringBuilder, s: String) {
        for (i in s.indices) {
            when (val c = s[i]) {
                '&' -> sb.append("&amp;")
                '<' -> sb.append("&lt;")
                '>' -> sb.append("&gt;")
                else -> sb.append(c)
            }
        }
    }

    private fun writeXmlAttr(w: BufferedWriter, s: String) {
        for (i in s.indices) {
            when (val c = s[i]) {
                '&' -> w.write("&amp;")
                '<' -> w.write("&lt;")
                '>' -> w.write("&gt;")
                '"' -> w.write("&quot;")
                else -> w.write(c.code)
            }
        }
    }

    private fun appendXmlAttr(sb: StringBuilder, s: String) {
        for (i in s.indices) {
            when (val c = s[i]) {
                '&' -> sb.append("&amp;")
                '<' -> sb.append("&lt;")
                '>' -> sb.append("&gt;")
                '"' -> sb.append("&quot;")
                else -> sb.append(c)
            }
        }
    }

    private fun needsXmlSpacePreserve(s: String): Boolean =
        s.isNotEmpty() && (s.first().isWhitespace() || s.last().isWhitespace() || '\n' in s || '\r' in s)
}
