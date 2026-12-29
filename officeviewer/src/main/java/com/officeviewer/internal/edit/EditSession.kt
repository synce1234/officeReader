package com.officeviewer.internal.edit

import com.officeviewer.model.CellHAlign
import com.officeviewer.model.CellRange
import com.officeviewer.model.CellStyle
import com.officeviewer.model.OfficeDocument
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.Presentation
import com.officeviewer.model.SlideSource
import com.officeviewer.model.Transform
import com.officeviewer.model.VAlign
import com.officeviewer.model.RunProps
import com.officeviewer.model.WordDocument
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

    /** Gives a cell new content; null when it has that already, or is filled by an array formula ([arrayAt]). */
    fun setCell(sheetIndex: Int, row: Int, col: Int, raw: String): EditCommand?

    /** The cells, more than one, that the array formula in or over a cell fills. That formula is in the first. */
    fun arrayAt(sheetIndex: Int, row: Int, col: Int): CellRange? = null

    /** Whether some of the cells in [range] are filled by array formulas, and so cannot be merged. */
    fun hasArrays(sheetIndex: Int, range: CellRange): Boolean = false
    fun cellStyle(sheetIndex: Int, row: Int, col: Int): CellStyle = CellStyle.DEFAULT
    fun updateCellStyle(sheetIndex: Int, row: Int, col: Int, patch: CellStylePatch): EditCommand? = null

    /** Inserts a row; null when it would come between the cells of an array formula entered for a range. */
    fun insertRow(sheetIndex: Int, at: Int): EditCommand? = null

    /** Deletes a row; null when it has to stay, such as the header of a table or a part of such an array. */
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
    val supportsImages: Boolean get() = false

    /** Puts a picture over the sheet with its top left corner at that of a cell. */
    fun insertImage(sheetIndex: Int, row: Int, col: Int, image: NewImage): EditCommand? = null

    /** Whether cells can be merged and columns and rows sized. */
    val supportsLayoutEdit: Boolean get() = false

    /**
     * Merges the cells of [range], and of any merged area it touches, into one, which keeps the first value
     * found; null when they cannot be, such as in a table.
     */
    fun mergeCells(sheetIndex: Int, range: CellRange): EditCommand? = null

    /** Splits every merged area that [range] touches; null when there is none. */
    fun unmergeCells(sheetIndex: Int, range: CellRange): EditCommand? = null
    fun setColumnWidth(sheetIndex: Int, col: Int, widthPt: Float): EditCommand? = null
    fun setRowHeight(sheetIndex: Int, row: Int, heightPt: Float): EditCommand? = null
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

    /**
     * Puts a picture in the middle of [slide], in front of all else; [SlidePicture.item] names it, as
     * [itemFrame] does. Null when the slide cannot take one.
     */
    fun insertImage(slide: Int, image: NewImage): SlidePicture?

    /** Moves slide [from] to the place of slide [to]; null when nothing changed. */
    fun moveSlide(from: Int, to: Int): EditCommand?

    /** Puts a copy of [slide] right after it; null when it cannot be copied. */
    fun duplicateSlide(slide: Int): EditCommand?

    /** Removes [slide]; null when it cannot be removed, such as the only slide shown. */
    fun deleteSlide(slide: Int): EditCommand?
}

/** A picture put on a slide: how to undo it, and its item in the shape tree. */
internal class SlidePicture(val command: EditCommand, val item: Int)

/** What can be done to a Word table at one of its cells. */
internal enum class WordTableEdit { ROW_ABOVE, ROW_BELOW, COLUMN_LEFT, COLUMN_RIGHT, DELETE_ROW, DELETE_COLUMN, DELETE_TABLE }

/** Formatting to set on Word text; what is null stays as it is. */
internal data class WordFormat(
    val bold: Boolean? = null,
    val italic: Boolean? = null,
    val underline: Boolean? = null,
    /** ARGB, or [CLEAR_COLOR] for the automatic colour. */
    val color: Int? = null,
    val sizePt: Float? = null,
) {
    companion object {
        /** Transparent, which no text colour is. */
        const val CLEAR_COLOR = 0
    }
}

/** The kinds of list the toolbar makes. */
internal enum class WordList { BULLET, NUMBER }

/** What a paragraph is in the structure of a document. */
internal data class WordStructure(
    /** 0 for plain text, 1 to 9 for a heading, null for another style (a title, a quote...). */
    val heading: Int? = 0,
    /** The list it is in, or null. */
    val list: WordList? = null,
    /** Level in the list, from 0. */
    val level: Int = 0,
)

/** How characters [start] until [end] of a paragraph's text look. */
internal class WordSpan(val start: Int, val end: Int, val props: RunProps)

/** A change to a Word document's text: how to undo it, and the paragraphs it left, in order. */
internal class WordEdit(
    val command: EditCommand,
    /** Ids (see [com.officeviewer.model.WordParagraph.source]) of the paragraphs the changed ones became. */
    val paragraphs: List<Int>,
    /** Where the caret goes in the first of [paragraphs], for a merge or a deletion. */
    val caret: Int = 0,
)

/**
 * Word editing seam: the paragraphs of the document's body and its tables, named by
 * [com.officeviewer.model.WordParagraph.source]. A paragraph keeps its id when its text changes.
 */
internal interface WordEditSession : EditSession {
    override val document: WordDocument

    /** While not null, text added and deleted is kept as tracked changes by this author. */
    var tracking: String?

    /** Whether the file asks for changes to be tracked. */
    val tracksChanges: Boolean

    /** Accepts, or rejects, the tracked changes with these [com.officeviewer.model.WordChange.id]s; null when there are none. */
    fun resolveChanges(ids: Collection<Int>, accept: Boolean): WordEdit?

    /** A paragraph the last change, undo or redo touched, to show it; null for none. */
    val lastTouched: Int?

    /**
     * Text of a paragraph as the editor shows it, or null when it cannot be edited. A line break reads
     * as `\n`, a tab as `\t`; what is not text (a picture, a note's mark, a field) as U+FFFC.
     */
    fun paragraphText(id: Int): String?

    /**
     * Replaces the text of a paragraph (see [paragraphText]). Each line end typed in [text] splits the
     * paragraph; what is not text is kept even when its U+FFFC is gone. Null when nothing changed.
     */
    fun setParagraphText(id: Int, text: String): WordEdit?

    /** Joins a paragraph to the end of the one before it; null when that cannot be done safely. */
    fun mergeWithPrevious(id: Int): WordEdit?

    /** Removes a paragraph, or only its content where the file needs a paragraph; null when nothing changed. */
    fun deleteParagraph(id: Int): WordEdit?

    /** How the text of a paragraph (see [paragraphText]) looks, in order and without gaps. */
    fun paragraphSpans(id: Int): List<WordSpan>

    /** Formats characters [from] until [to] of a paragraph's text; null when nothing changed. */
    fun formatText(id: Int, from: Int, to: Int, format: WordFormat): WordEdit?

    /** What a paragraph is, or null when it cannot be edited. */
    fun structure(id: Int): WordStructure?

    /**
     * Makes a paragraph a heading of [level] 1 to 3, or plain text for 0. A heading style the file lacks is
     * added to it. Null when nothing changed.
     */
    fun setHeading(id: Int, level: Int): WordEdit?

    /**
     * Puts a paragraph in a list of [kind], or in none for null. It joins such a list right before or after
     * it, else starts a new one. Null when nothing changed.
     */
    fun setList(id: Int, kind: WordList?): WordEdit?

    /** Moves a list paragraph [by] levels in, or out when negative; null when there is no such level. */
    fun moveListLevel(id: Int, by: Int): WordEdit?

    /** Whether a paragraph is in a table's cell. */
    fun inTable(id: Int): Boolean

    /** Whether paragraph [id] is in a text box. */
    fun inTextBox(id: Int): Boolean

    /**
     * Changes the rows or columns of the table a paragraph is in, at that paragraph's cell; null when that
     * cannot be done, such as deleting a locked content control.
     */
    fun editTable(id: Int, how: WordTableEdit): WordEdit?

    /** Puts a picture, in line with the text, before character [at] of a paragraph's text, no larger than there is room for. */
    fun insertImage(id: Int, at: Int, image: NewImage): WordEdit?

    /** Comments on characters [from] until [to] of a paragraph's text; null for a blank [text]. */
    fun addComment(id: Int, from: Int, to: Int, text: String, author: String): WordEdit?

    /** Text of the comment with this [com.officeviewer.model.WordComment.id], or null when there is none. */
    fun commentText(comment: String): String?

    /** Replaces the text of a comment; null when nothing changed or [text] is blank. */
    fun setCommentText(comment: String, text: String): WordEdit?

    /** Marks a comment, with its whole thread, resolved or open again; null when nothing changed. */
    fun setCommentResolved(comment: String, resolved: Boolean): WordEdit?

    /** Removes a comment and the replies to it; null when there is none. */
    fun deleteComment(comment: String): WordEdit?
}
