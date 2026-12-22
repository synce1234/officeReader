package com.officeviewer.internal.edit

import com.officeviewer.model.CellHAlign
import com.officeviewer.model.CellStyle
import com.officeviewer.model.OfficeDocument
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.Presentation
import com.officeviewer.model.SlideSource
import com.officeviewer.model.Transform
import com.officeviewer.model.VAlign
import com.officeviewer.model.Workbook
import java.io.File

/** One reversible edit step managed by [UndoStack]. */
internal interface EditCommand {
    fun undo()
    fun redo()
}

/**
 * Bounded command history with a save-point marker. [isDirty] compares the current cursor against
 * the last saved position, so undoing back to the saved state clears [isDirty] automatically.
 */
internal class UndoStack(private val maxDepth: Int = 200) {
    private val commands = ArrayList<EditCommand>()
    private var cursor = 0
    private var saveMark = 0

    val canUndo: Boolean get() = cursor > 0
    val canRedo: Boolean get() = cursor < commands.size
    val isDirty: Boolean get() = cursor != saveMark

    fun push(command: EditCommand) {
        if (cursor < commands.size) {
            commands.subList(cursor, commands.size).clear()
            if (saveMark > cursor) saveMark = -1
        }
        commands.add(command)
        cursor++
        if (commands.size > maxDepth) {
            val drop = commands.size - maxDepth
            commands.subList(0, drop).clear()
            cursor -= drop
            saveMark = if (saveMark >= drop) saveMark - drop else -1
        }
    }

    fun undo(): Boolean {
        if (!canUndo) return false
        cursor--
        commands[cursor].undo()
        return true
    }

    fun redo(): Boolean {
        if (!canRedo) return false
        commands[cursor].redo()
        cursor++
        return true
    }

    fun markSaved() {
        saveMark = cursor
    }

    fun clear() {
        commands.clear()
        cursor = 0
        saveMark = 0
    }
}

/** Mutable editing session backing an open [OfficeDocument]. */
internal interface EditSession {
    val format: OfficeFormat
    val document: OfficeDocument
    val suggestedMimeType: String
    fun writeTo(target: File)
    fun close() {}
}

/**
 * Per-cell formatting overrides. `null` leaves a property untouched; `0` for [color] or [fill]
 * explicitly clears it back to automatic / no fill.
 */
internal data class CellStylePatch(
    val bold: Boolean? = null,
    val italic: Boolean? = null,
    val underline: Boolean? = null,
    val color: Int? = null,
    val fill: Int? = null,
    val hAlign: CellHAlign? = null,
    val vAlign: VAlign? = null,
    val wrap: Boolean? = null,
) {
    fun merge(other: CellStylePatch): CellStylePatch = CellStylePatch(
        bold = other.bold ?: bold,
        italic = other.italic ?: italic,
        underline = other.underline ?: underline,
        color = other.color ?: color,
        fill = other.fill ?: fill,
        hAlign = other.hAlign ?: hAlign,
        vAlign = other.vAlign ?: vAlign,
        wrap = other.wrap ?: wrap,
    )

    fun applyTo(base: CellStyle): CellStyle = base.copy(
        bold = bold ?: base.bold,
        italic = italic ?: base.italic,
        underline = underline ?: base.underline,
        color = when (color) {
            null -> base.color
            CLEAR_COLOR -> null
            else -> color
        },
        fill = when (fill) {
            null -> base.fill
            CLEAR_COLOR -> null
            else -> fill
        },
        hAlign = hAlign ?: base.hAlign,
        vAlign = vAlign ?: base.vAlign,
        wrap = wrap ?: base.wrap,
    )

    val isEmpty: Boolean
        get() = bold == null && italic == null && underline == null &&
            color == null && fill == null && hAlign == null && vAlign == null && wrap == null

    companion object {
        /** Sentinel passed in [color] or [fill] to explicitly clear color/fill to default/none. */
        const val CLEAR_COLOR = 0
    }
}

/** Spreadsheet editing seam shared by CSV/TSV now and XLSX later. */
internal interface SheetEditSession : EditSession {
    override val document: Workbook
    val supportsRowEdit: Boolean get() = false
    val supportsColEdit: Boolean get() = false
    val supportsStyleEdit: Boolean get() = false
    fun rawCell(sheetIndex: Int, row: Int, col: Int): String
    fun setCell(sheetIndex: Int, row: Int, col: Int, raw: String): EditCommand?
    fun cellStyle(sheetIndex: Int, row: Int, col: Int): CellStyle = CellStyle.DEFAULT
    fun updateCellStyle(sheetIndex: Int, row: Int, col: Int, patch: CellStylePatch): EditCommand? = null
    fun insertRow(sheetIndex: Int, at: Int): EditCommand? = null
    fun deleteRow(sheetIndex: Int, at: Int): EditCommand? = null
    fun insertCol(sheetIndex: Int, at: Int): EditCommand? = null
    fun deleteCol(sheetIndex: Int, at: Int): EditCommand? = null
    val supportsCommentEdit: Boolean get() = false

    /** Text of the cell's comment (the first one of a thread), or null when the cell has none. */
    fun cellComment(sheetIndex: Int, row: Int, col: Int): String? = null

    /**
     * Adds, edits or (with a null or blank [text]) deletes the comment on a cell. [author] names a
     * newly added comment; an edited comment keeps its original author.
     */
    fun setComment(sheetIndex: Int, row: Int, col: Int, text: String?, author: String): EditCommand? = null
}

/**
 * Presentation editing seam: the text of the slide's own shapes and table cells, and the speaker's
 * notes. Slides are counted as [Presentation.slides] lists them (hidden slides left out).
 */
internal interface SlideEditSession : EditSession {
    override val document: Presentation

    /**
     * Text of the shape [source] stands for on [slide] (or of its table cell at [row], [col]), as
     * the editor shows it; null when it cannot be edited.
     */
    fun shapeText(slide: Int, source: SlideSource, row: Int = -1, col: Int = -1): String?

    /** Replaces the text of a shape or table cell (see [shapeText]); null when nothing changed. */
    fun setShapeText(slide: Int, source: SlideSource, row: Int, col: Int, text: String): EditCommand?

    /** Text of the speaker's notes of [slide] ("" when it has none), or null when they cannot be edited. */
    fun notesText(slide: Int): String?

    /** Replaces the speaker's notes of [slide], making the notes page if it has none; null when nothing changed. */
    fun setNotes(slide: Int, text: String): EditCommand?

    /**
     * The box, in EMU on the slide, of the top-level item [item] of [slide]'s shape tree (see
     * [SlideSource.item]), with its rotation and flips; null when it cannot be moved.
     */
    fun itemFrame(slide: Int, item: Int): Transform?

    /** Moves and resizes an item (see [itemFrame]) to the box [x], [y], [w], [h] in EMU; null when nothing changed. */
    fun setItemFrame(slide: Int, item: Int, x: Float, y: Float, w: Float, h: Float): EditCommand?

    /** Moves slide [from] to the place of slide [to]; null when nothing changed. */
    fun moveSlide(from: Int, to: Int): EditCommand?

    /** Puts a copy of [slide] right after it; null when it cannot be copied. */
    fun duplicateSlide(slide: Int): EditCommand?

    /** Removes [slide]; null when it cannot be removed, such as the only slide shown. */
    fun deleteSlide(slide: Int): EditCommand?
}
