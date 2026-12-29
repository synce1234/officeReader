package com.officeviewer.model

import com.officeviewer.internal.NumberFormatter

/** A spreadsheet workbook (XLSX or XLS), or a CSV or TSV file as one sheet. */
class Workbook(
    override val format: OfficeFormat,
    val sheets: List<Sheet>,
    val activeSheet: Int = 0,
) : OfficeDocument

class Sheet(
    val name: String,
    /** Indexed by zero-based row; null for rows with no cells. Size is the used row count. */
    val rows: Array<SheetRow?>,
    /** Width of each used column in points (0 for hidden columns). */
    val columnWidthsPt: FloatArray,
    /** Height of each used row in points (0 for hidden rows). */
    val rowHeightsPt: FloatArray,
    val merges: List<CellRange>,
    val showGridLines: Boolean = true,
    /** Embedded pictures anchored to cells. */
    val images: List<SheetImage> = emptyList(),
    /** Charts anchored to cells, drawn over the grid like pictures. */
    val charts: List<SheetChart> = emptyList(),
    /** SmartArt diagrams anchored to cells, drawn over the grid like charts. */
    val diagrams: List<SheetDiagram> = emptyList(),
    /** Hyperlinks on cells. */
    val links: List<SheetLink> = emptyList(),
    /** Comments (notes or threaded comments) attached to cells. */
    val comments: List<SheetComment> = emptyList(),
    /** Rows at the top that stay in view while the rest scrolls, as Excel's Freeze Panes. */
    val frozenRows: Int = 0,
    /** Columns at the left that stay in view while the rest scrolls. */
    val frozenCols: Int = 0,
) {
    val rowCount: Int get() = rowHeightsPt.size
    val colCount: Int get() = columnWidthsPt.size

    fun cell(row: Int, col: Int): SheetCell? = rows.getOrNull(row)?.get(col)
}

/** Cells of one row, sorted by column. */
class SheetRow(val columns: IntArray, val cells: Array<SheetCell>) {
    fun get(col: Int): SheetCell? {
        val i = columns.binarySearch(col)
        return if (i >= 0) cells[i] else null
    }
}

enum class CellKind { EMPTY, TEXT, NUMBER, BOOLEAN, ERROR }

class SheetCell(
    /** The value as Excel would display it, with the number format applied. */
    val text: String,
    val kind: CellKind,
    val style: CellStyle,
    /** Color picked by the number format, e.g. [Red]. */
    val formatColor: Int? = null,
    /** The value of a [CellKind.NUMBER] cell before formatting (a date's serial number); NaN for others. */
    val number: Double = Double.NaN,
    /** A data bar drawn behind the value by conditional formatting. */
    val bar: DataBar? = null,
    /** Whether the number has the General format, which shows as many decimals as the column has room for. */
    internal val general: Boolean = false,
) {
    /** The value of a [general] number with fewer digits, as many as [fits] allows; null when none do. */
    internal fun fitted(fits: (String) -> Boolean): String? {
        if (!general) return null
        // A CSV cell keeps its text only; a date or a percentage there is not a plain number.
        val value = if (number.isNaN()) NumberFormatter.parseNumber(text) ?: return null else number
        return NumberFormatter.fitGeneral(value, negative = text.trimStart().startsWith("-"), fits)
    }
}

/**
 * A conditional-formatting data bar, from [from] to [to] as fractions of the cell's width. The bar
 * starts at [from], its axis or the cell's left edge, so a gradient fades toward [to].
 */
class DataBar(
    val from: Float,
    val to: Float,
    val color: Int,
    val gradient: Boolean,
    val border: Int?,
    /** Where a dashed axis is drawn, as a fraction of the cell's width; null for none. */
    val axis: Float?,
    val axisColor: Int,
    /** Draw the bar alone, without the cell's value. */
    val hideValue: Boolean,
)

data class CellRange(val firstRow: Int, val firstCol: Int, val lastRow: Int, val lastCol: Int) {
    fun contains(row: Int, col: Int) = row in firstRow..lastRow && col in firstCol..lastCol
}

/** A hyperlink on the cells of [range]. */
class SheetLink(val range: CellRange, val target: LinkTarget)

/** One comment (note or threaded comment) on cell ([row], [col]). */
class SheetComment(val row: Int, val col: Int, val author: String, val text: String, val date: String? = null)

/**
 * The point in cell ([row], [col]) that the bottom right corner of a picture or chart is at. It is tied to that cell, and
 * the other corner to its own, unless the object is [fixed]: then it stays where it is whatever happens to the cells.
 */
class SheetAnchorEnd(val row: Int, val col: Int, val offsetXPt: Float, val offsetYPt: Float, val fixed: Boolean = false)

/** Picture placed over the grid: starts in cell (row, col) at an offset, sizes in points. */
class SheetImage(
    val image: ImageData,
    val row: Int,
    val col: Int,
    val offsetXPt: Float,
    val offsetYPt: Float,
    val widthPt: Float,
    val heightPt: Float,
    /** Set when it grows and shrinks with the cells under it. */
    val end: SheetAnchorEnd? = null,
)

/** Chart placed over the grid: starts in cell (row, col) at an offset, sizes in points. */
class SheetChart(
    val chart: Chart,
    val row: Int,
    val col: Int,
    val offsetXPt: Float,
    val offsetYPt: Float,
    val widthPt: Float,
    val heightPt: Float,
    /** Set when it grows and shrinks with the cells under it. */
    val end: SheetAnchorEnd? = null,
)

/** SmartArt diagram placed over the grid: starts in cell (row, col) at an offset, sizes in points. */
class SheetDiagram(
    val diagram: Diagram,
    val row: Int,
    val col: Int,
    val offsetXPt: Float,
    val offsetYPt: Float,
    val widthPt: Float,
    val heightPt: Float,
    /** Set when it grows and shrinks with the cells under it. */
    val end: SheetAnchorEnd? = null,
)

enum class CellHAlign { GENERAL, LEFT, CENTER, RIGHT, FILL, JUSTIFY, CENTER_CONTINUOUS }

data class CellStyle(
    val fontName: String? = null,
    val fontSizePt: Float = 11f,
    val bold: Boolean = false,
    val italic: Boolean = false,
    val underline: Boolean = false,
    val strike: Boolean = false,
    val color: Int? = null,
    val fill: Int? = null,
    val hAlign: CellHAlign = CellHAlign.GENERAL,
    val vAlign: VAlign = VAlign.BOTTOM,
    val wrap: Boolean = false,
    val indent: Int = 0,
    val borders: Borders = Borders(),
) {
    companion object {
        val DEFAULT = CellStyle()
    }
}
