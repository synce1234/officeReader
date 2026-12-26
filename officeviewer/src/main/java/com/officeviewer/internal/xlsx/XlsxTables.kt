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

    /** The table after a row was put in its sheet at [at], or null when it is to be deleted and the table cannot do without. */
    fun afterRow(at: Int, delta: Int): SheetTable? {
        val next = XlsxSheetPatcher.shiftRangeRows(range, at, delta) ?: return null
        if (delta > 0 || at !in range.firstRow..range.lastRow) return copy(range = next)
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
                columns = columns(root).map { c ->
                    // An array formula is not one to give each new row.
                    fun text(name: String) = XmlDom.firstChild(c, name)?.takeIf { it.getAttribute("array") !in setOf("1", "true") }?.textContent?.takeIf { it.isNotEmpty() }
                    TableColumn(decode(c.getAttribute("name")), text("calculatedColumnFormula"), text("totalsRowFormula"))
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
        columns(root).forEachIndexed { i, e ->
            val before = old.columns[i]
            val after = new.columns[i]
            if (after.name != before.name) e.setAttribute("name", encode(after.name))
            if (after.formula != before.formula) XmlDom.firstChild(e, "calculatedColumnFormula")?.textContent = after.formula
            if (after.totalFormula != before.totalFormula) XmlDom.firstChild(e, "totalsRowFormula")?.textContent = after.totalFormula
            totals[i]?.let { setTotal(e, it) }
        }
        return XmlDom.serialize(doc)
    }

    /** Filters and sorts are of rows from one near the top of the table to the last with data. */
    private fun moveFilters(parent: Element, old: SheetTable, new: SheetTable) {
        for (e in XmlDom.childElements(parent)) {
            if (XmlDom.localNameOf(e) !in setOf("autoFilter", "sortState", "sortCondition")) continue
            SheetBuilder.parseRange(e.getAttribute("ref"))?.let {
                val by = new.range.firstRow - old.range.firstRow
                val last = if (it.lastRow >= old.lastData) new.lastData else min(it.lastRow + by, new.lastData)
                e.setAttribute("ref", XlsxSheetPatcher.formatRange(CellRange(min(it.firstRow + by, last), it.firstCol, last, it.lastCol)))
            }
            moveFilters(e, old, new)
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
