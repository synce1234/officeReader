package com.officeviewer.internal.xlsx

import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.SheetBuilder
import com.officeviewer.internal.edit.XmlDom
import com.officeviewer.internal.formula.CellArea
import com.officeviewer.internal.formula.FormulaTable
import com.officeviewer.model.CellRange
import org.w3c.dom.Element
import kotlin.math.min

/** A column of a table; its formulas, without `=`, are as the file has them. */
internal data class TableColumn(
    val name: String,
    /** What new rows get in this column. */
    val formula: String?,
    val totalFormula: String?,
    /** Which column of the file's table it is; -1 for a new one. */
    val source: Int,
)

/** A table (list object) of a sheet: [headers] rows on top and [totals] at the end of [range] are not data. */
internal data class SheetTable(
    val part: String,
    val sheet: Int,
    val name: String,
    val range: CellRange,
    val headers: Int,
    val totals: Int,
    val columns: List<TableColumn>,
) {
    val firstData get() = range.firstRow + headers
    val lastData get() = range.lastRow - totals

    fun toFormulaTable() = FormulaTable(name, CellArea(sheet, range.firstRow, range.firstCol, range.lastRow, range.lastCol), headers, totals, columns.map { it.name })

    /** The table after [op] on its sheet; null when that would take something it cannot do without. */
    fun after(op: SheetOp): SheetTable? = if (op.isRow) afterRow(op) else afterCol(op)

    /** A new column has a name of its own, as Excel gives it. One put to the right of the last is not of the table. */
    private fun afterCol(op: SheetOp): SheetTable? {
        val next = op.range(range) ?: return null
        val i = op.at - range.firstCol
        if (i !in columns.indices || (op.delta > 0 && i == 0)) return copy(range = next)
        if (op.delta < 0) return copy(range = next, columns = columns.filterIndexed { c, _ -> c != i })
        val taken = columns.mapTo(HashSet()) { it.name.lowercase() }
        val name = generateSequence(1) { it + 1 }.map { "Column$it" }.first { it.lowercase() !in taken }
        return copy(range = next, columns = columns.take(i) + TableColumn(name, null, null, source = -1) + columns.drop(i))
    }

    /** The table after a row was put in or taken from its sheet, or null when the row is to be deleted and the table cannot do without. */
    private fun afterRow(op: SheetOp): SheetTable? {
        val at = op.at
        val next = op.range(range) ?: return null
        if (op.delta > 0 || at !in range.firstRow..range.lastRow) return copy(range = next)
        if (at > lastData) return copy(range = next, totals = totals - 1)
        return if (at < firstData || firstData == lastData) null else copy(range = next)
    }
}

/** Reads and writes the parts of tables. */
internal object XlsxTables {
    private val ESCAPED = Regex("_x([0-9a-fA-F]{4})_")

    private fun decode(name: String) = ESCAPED.replace(name) { it.groupValues[1].toInt(16).toChar().toString() }

    private fun encode(name: String) = buildString {
        for ((i, c) in name.withIndex()) {
            if (c < ' ') append("_x%04x_".format(c.code)) else if (c == '_' && ESCAPED.matchAt(name, i) != null) append("_x005f_") else append(c)
        }
    }

    private fun columns(root: Element) = XmlDom.firstChild(root, "tableColumns")?.let { XmlDom.childElements(it, "tableColumn") }.orEmpty()

    fun read(pkg: OpcPackage, sheetParts: List<String>): List<SheetTable> = sheetParts.flatMapIndexed { sheet, sheetPart ->
        pkg.rels(sheetPart).values.filter { !it.external && it.type.endsWith("/table") }.mapNotNull { rel ->
            val root = pkg.bytes(rel.target)?.let { XmlDom.parse(it).documentElement } ?: return@mapNotNull null
            val range = SheetBuilder.parseRange(root.getAttribute("ref")) ?: return@mapNotNull null
            SheetTable(
                rel.target, sheet,
                root.getAttribute("displayName").ifEmpty { root.getAttribute("name") },
                range,
                headers = root.getAttribute("headerRowCount").toIntOrNull() ?: 1,
                totals = root.getAttribute("totalsRowCount").toIntOrNull() ?: 0,
                columns = columns(root).mapIndexed { i, c ->
                    // An array formula is not one to give each new row.
                    fun text(name: String) = XmlDom.firstChild(c, name)?.takeIf { it.getAttribute("array") !in setOf("1", "true") }?.textContent?.takeIf { it.isNotEmpty() }
                    TableColumn(decode(c.getAttribute("name")), text("calculatedColumnFormula"), text("totalsRowFormula"), i)
                },
            )
        }
    }

    /** The part of a table that was [old] and is [new]. [totals] has what cells of its total row were given, by the column's index. */
    fun patch(bytes: ByteArray, old: SheetTable, new: SheetTable, totals: Map<Int, XlsxCellValue>): ByteArray {
        val doc = XmlDom.parse(bytes)
        val root = doc.documentElement
        root.setAttribute("ref", XlsxSheetPatcher.formatRange(new.range))
        if (new.totals == 0) root.removeAttribute("totalsRowCount")
        moveFilters(root, old, new)
        val list = XmlDom.firstChild(root, "tableColumns")
        val elements = columns(root)
        if (list != null && new.columns.map { it.source } != old.columns.indices.toList()) {
            var id = elements.maxOfOrNull { it.getAttribute("id").toIntOrNull() ?: 0 } ?: 0
            for (e in elements) list.removeChild(e)
            for (c in new.columns) {
                list.appendChild(
                    elements.getOrNull(c.source) ?: XmlDom.createElement(doc, list.namespaceURI, list.prefix, "tableColumn").also {
                        it.setAttribute("id", (++id).toString())
                        it.setAttribute("name", encode(c.name))
                    },
                )
            }
            list.setAttribute("count", new.columns.size.toString())
        }
        columns(root).forEachIndexed { i, e ->
            val after = new.columns[i]
            old.columns.getOrNull(after.source)?.let { before ->
                if (after.name != before.name) e.setAttribute("name", encode(after.name))
                if (after.formula != before.formula) XmlDom.firstChild(e, "calculatedColumnFormula")?.textContent = after.formula
                if (after.totalFormula != before.totalFormula) XmlDom.firstChild(e, "totalsRowFormula")?.textContent = after.totalFormula
            }
            totals[i]?.let { setTotal(e, it) }
        }
        return XmlDom.serialize(doc)
    }

    /** Filters and sorts are of rows from one near the top of the table to the last with data, and of some of its columns. */
    private fun moveFilters(parent: Element, old: SheetTable, new: SheetTable) {
        fun place(source: Int) = new.columns.indexOfFirst { it.source == source }
        for (e in XmlDom.childElements(parent)) {
            val name = XmlDom.localNameOf(e)
            if (name == "filterColumn") {
                val i = place(e.getAttribute("colId").toIntOrNull() ?: continue)
                if (i < 0) parent.removeChild(e) else e.setAttribute("colId", i.toString())
            }
            if (name !in setOf("autoFilter", "sortState", "sortCondition")) continue
            SheetBuilder.parseRange(e.getAttribute("ref"))?.let {
                val by = new.range.firstRow - old.range.firstRow
                val last = if (it.lastRow >= old.lastData) new.lastData else min(it.lastRow + by, new.lastData)
                val cols = (it.firstCol..it.lastCol).map { c -> place(c - old.range.firstCol) }.filter { c -> c >= 0 }
                if (cols.isEmpty()) {
                    parent.removeChild(e)
                    continue
                }
                e.setAttribute("ref", XlsxSheetPatcher.formatRange(CellRange(min(it.firstRow + by, last), new.range.firstCol + cols.first(), last, new.range.firstCol + cols.last())))
            }
            moveFilters(e, old, new)
            if (name == "sortState" && XmlDom.childElements(e, "sortCondition").isEmpty()) parent.removeChild(e)
        }
    }

    /** Says what a cell of the total row now has. */
    private fun setTotal(column: Element, value: XlsxCellValue) {
        column.removeAttribute("totalsRowLabel")
        column.removeAttribute("totalsRowFunction")
        XmlDom.removeChildren(column, "totalsRowFormula")
        when (value) {
            is XlsxCellValue.Text -> column.setAttribute("totalsRowLabel", encode(value.text))
            is XlsxCellValue.Formula -> {
                column.setAttribute("totalsRowFunction", "custom")
                val f = XmlDom.createElement(column.ownerDocument, column.namespaceURI, column.prefix, "totalsRowFormula")
                f.textContent = value.expr.removePrefix("=")
                column.insertBefore(f, XmlDom.childElements(column).firstOrNull { XmlDom.localNameOf(it) != "calculatedColumnFormula" })
            }
            else -> Unit
        }
    }
}
