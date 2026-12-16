package com.officeviewer.model

/**
 * A parsed Office file. Colors are ARGB ints, lengths are in points (1/72 inch)
 * unless the name says otherwise (presentation geometry is in EMU).
 */
sealed interface OfficeDocument

enum class OfficeFormat { DOCX, DOC, XLSX, XLS, PPTX, PPT }

/** Encoded image bytes (PNG, JPEG, GIF, BMP, WEBP). [format] is a hint such as "png" or "emf". */
class ImageData(val bytes: ByteArray, val format: String) {
    val isRenderable: Boolean
        get() = format !in setOf("emf", "wmf", "tif", "tiff", "svg")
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
