package com.officeviewer.model

/**
 * A parsed Office file. Colors are ARGB ints, lengths are in points (1/72 inch)
 * unless the name says otherwise (presentation geometry is in EMU).
 */
sealed interface OfficeDocument {
    /** The format the file was in. */
    val format: OfficeFormat
}

enum class OfficeFormat {
    DOCX, DOC, XLSX, XLS, PPTX, PPT,

    /** Comma- or semicolon-separated text, read as a one-sheet workbook. */
    CSV,

    /** Tab-separated text, read as a one-sheet workbook. */
    TSV,
}

/** Encoded image bytes (PNG, JPEG, GIF, BMP, WEBP, EMF, WMF). [format] is a hint such as "png" or "emf". */
class ImageData(val bytes: ByteArray, val format: String) {
    val isRenderable: Boolean
        get() = format !in setOf("tif", "tiff", "svg")
}

enum class HAlign { LEFT, CENTER, RIGHT, JUSTIFY }

enum class VAlign { TOP, CENTER, BOTTOM }

/** A single border line. [widthPt] 0 means hairline. */
data class BorderLine(val widthPt: Float, val color: Int, val dashed: Boolean = false)

data class Borders(
    val top: BorderLine? = null,
    val left: BorderLine? = null,
    val bottom: BorderLine? = null,
    val right: BorderLine? = null,
)

/** Where a hyperlink goes. */
sealed interface LinkTarget {
    /** A web page, e-mail address or other address outside the document. */
    data class Url(val url: String) : LinkTarget

    /** A bookmark in a Word document. */
    data class Bookmark(val name: String) : LinkTarget

    /** A cell or range of a workbook as Excel writes it: "B3", "Sheet2!B3" or "'Năm 2026'!A1:C4". */
    data class Cell(val reference: String) : LinkTarget

    /** A slide of a presentation, counted from 0. */
    data class Slide(val index: Int) : LinkTarget
}
