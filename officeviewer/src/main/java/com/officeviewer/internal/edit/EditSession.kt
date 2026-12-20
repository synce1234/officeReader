package com.officeviewer.internal.edit

import com.officeviewer.model.OfficeDocument
import com.officeviewer.model.OfficeFormat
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

/** Spreadsheet editing seam shared by CSV/TSV now and XLSX later. */
internal interface SheetEditSession : EditSession {
    override val document: Workbook
    val supportsStructureEdit: Boolean get() = false
    fun rawCell(sheetIndex: Int, row: Int, col: Int): String
    fun setCell(sheetIndex: Int, row: Int, col: Int, raw: String): EditCommand?
    fun insertRow(sheetIndex: Int, at: Int): EditCommand? = null
    fun deleteRow(sheetIndex: Int, at: Int): EditCommand? = null
    fun insertCol(sheetIndex: Int, at: Int): EditCommand? = null
    fun deleteCol(sheetIndex: Int, at: Int): EditCommand? = null
}
