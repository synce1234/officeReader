package com.officeviewer.ui

import android.content.Context
import android.net.Uri
import androidx.compose.runtime.Composable
import androidx.compose.runtime.Stable
import androidx.compose.runtime.getValue
import androidx.compose.runtime.mutableIntStateOf
import androidx.compose.runtime.mutableStateOf
import androidx.compose.runtime.remember
import androidx.compose.runtime.setValue
import com.officeviewer.model.CellRange
import com.officeviewer.internal.crypto.AgileEncryptor
import com.officeviewer.internal.edit.WordTableEdit
import com.officeviewer.internal.edit.CellStylePatch
import com.officeviewer.internal.edit.EditSession
import com.officeviewer.internal.edit.FileVersion
import com.officeviewer.internal.edit.NewImage
import com.officeviewer.internal.edit.SafeFileSaver
import com.officeviewer.internal.edit.SaveGuard
import com.officeviewer.internal.edit.SheetEditSession
import com.officeviewer.internal.edit.SlideEditSession
import com.officeviewer.internal.edit.UndoStack
import com.officeviewer.internal.edit.WordEdit
import com.officeviewer.internal.edit.WordEditSession
import com.officeviewer.internal.edit.WordFormat
import com.officeviewer.internal.edit.WordList
import com.officeviewer.internal.edit.WordStructure
import com.officeviewer.internal.edit.WordSpan
import com.officeviewer.model.CellStyle
import com.officeviewer.model.OfficeDocument
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.SlideSource
import com.officeviewer.model.WordChange
import com.officeviewer.model.WordDocument
import kotlinx.coroutines.Dispatchers
import kotlinx.coroutines.withContext
import java.io.File

/** Outcome of [OfficeEditState.save], [OfficeEditState.saveAs] or [OfficeEditState.saveTo]. */
sealed interface SaveResult {
    /** The document was staged to a temporary file and committed to the destination. */
    data object Saved : SaveResult

    /** The original destination is read-only or unavailable; prompt the user to pick a copy via Save As. */
    data object NeedsSaveAs : SaveResult

    /**
     * The file was changed by another app or device since it was opened or last saved here, so nothing
     * was written. Ask the user: [OfficeEditState.save] with `overwrite = true` replaces what is there
     * now, and [OfficeEditState.saveAs] keeps both.
     */
    data object Conflict : SaveResult

    /** Writing failed with an I/O or serialization error; the original destination was left intact. */
    data class Failed(val error: Throwable) : SaveResult
}

/**
 * Optional editing session attached to [OfficeViewer].
 *
 * When not passed to [OfficeViewer], the viewer stays strictly read-only with zero extra memory or
 * temporary files. When passed, supported formats (CSV, TSV, XLSX, PPTX and DOCX) expose editing,
 * multi-step Undo/Redo, dirty tracking against the last save point, and safe staged saving.
 *
 * DOC, XLS and PPT files cannot be written: turning on [enabled] for one ([needsConversion]) asks
 * the user first, then goes on with a DOCX, XLSX or PPTX copy that is saved as a new file.
 */
@Stable
class OfficeEditState(enabled: Boolean = true, commentAuthor: String = "") {
    /** Whether interactive editing controls (such as the Formula Bar) are currently active. */
    var enabled by mutableStateOf(enabled)

    /** Author name written on comments added from now on; a blank name writes the comment without one. */
    var commentAuthor by mutableStateOf(commentAuthor)

    /**
     * While true, text and table rows and columns added to or deleted from a DOCX file, and formatting
     * given to text, are kept as tracked changes by [commentAuthor], for someone to accept or reject. Turned on by opening a file that asks for it.
     */
    var trackChanges by mutableStateOf(false)

    /** Set when the open file turned [trackChanges] on, to turn it off again for the next one. */
    private var trackedByFile = false

    /** Whether the document being edited can have tracked changes: DOCX. */
    val canTrackChanges: Boolean get() = isEditable && format == OfficeFormat.DOCX

    /** Tracked changes of the document being edited that can be accepted or rejected, in order. */
    val changes: List<WordChange>
        get() = if (isEditable) (document as? WordDocument)?.changes.orEmpty().filter { it.id != null } else emptyList()

    /**
     * Accepts [changes], some of this state's [OfficeEditState.changes], or rejects them; one undo
     * brings all of them back. Returns false when none of them could be.
     */
    fun resolveChanges(changes: Collection<WordChange>, accept: Boolean): Boolean {
        val ids = changes.flatMap { listOfNotNull(it.id) + it.more }
        return applyWordEdit { it.resolveChanges(ids, accept) } != null
    }

    /** Whether the currently loaded document supports editing. */
    var isEditable by mutableStateOf(false)
        internal set

    /**
     * True for an open DOC, XLS or PPT file: setting [enabled] shows the viewer's prompt to edit a
     * copy in today's format. [isEditable] turns true once the user agrees and the copy is ready.
     */
    var needsConversion by mutableStateOf(false)
        internal set

    /**
     * False while the document being edited is in no file of the user's yet: a new document, or the
     * copy of an old one. [save] then returns [SaveResult.NeedsSaveAs], also when nothing was edited.
     */
    var hasFile by mutableStateOf(false)
        internal set

    /** True when the document differs from the last saved version. */
    var isDirty by mutableStateOf(false)
        internal set

    /** True when the document can be given a password: DOCX, XLSX and PPTX. */
    val canSetPassword: Boolean
        get() = isEditable && (format == OfficeFormat.DOCX || format == OfficeFormat.XLSX || format == OfficeFormat.PPTX)

    /**
     * True when the document is saved with a password. A file opened with one keeps it, and so does
     * the copy of an old one, until [setPassword] says otherwise.
     */
    var hasPassword by mutableStateOf(false)
        private set

    /** True when there is at least one edit to undo. */
    var canUndo by mutableStateOf(false)
        internal set

    /** True when there is at least one undone edit to redo. */
    var canRedo by mutableStateOf(false)
        internal set

    /** True while a save operation is running. */
    var isSaving by mutableStateOf(false)
        internal set

    /** True when the opened source appears writable in place; false suggests using Save As. */
    var canOverwrite by mutableStateOf(false)
        internal set

    /** Format of the currently attached editable document, or null when not editable. */
    var format: OfficeFormat? by mutableStateOf(null)
        internal set

    /** Suggested display file name for Save As dialogs. */
    var suggestedFileName: String? by mutableStateOf(null)
        internal set

    /** Suggested MIME type for `ActivityResultContracts.CreateDocument`. */
    var suggestedMimeType: String? by mutableStateOf(null)
        internal set

    /** Live document snapshot reflected by the viewer after edits, undo, or redo. */
    internal var document: OfficeDocument? by mutableStateOf(null)
        private set

    /** Monotonically increasing counter bumped on every applied edit, undo, or redo. */
    internal var revision by mutableIntStateOf(0)
        private set

    internal var session: EditSession? = null
        private set

    internal val sheetSession: SheetEditSession? get() = session as? SheetEditSession

    internal val slideSession: SlideEditSession? get() = session as? SlideEditSession

    internal val wordSession: WordEditSession? get() = session as? WordEditSession

    /** Applies text still only in an open editor, so an undo or redo starts from what the user sees. */
    internal var beforeUndoHook: (() -> Unit)? = null

    /** Flushes any active inline editor (e.g. uncommitted Formula Bar text) right before saving. */
    internal var beforeSaveHook: (() -> Unit)? = null

    private val history = UndoStack()
    private var targetFile: File? = null
    private var targetUri: Uri? = null
    private var cacheDir: File? = null
    private var password: String? = null
    private var savedPassword: String? = null

    /** What the target held when it was opened or last saved here. */
    private var version: FileVersion? = null

    /**
     * Protects the document with [password] from the next save on, or takes its password away when
     * null or empty. Undo does not change it back. Returns false, changing nothing, when the
     * document cannot have a password or it is over [MAX_PASSWORD_LENGTH] characters long.
     */
    fun setPassword(password: String?): Boolean {
        if (!canSetPassword || (password?.length ?: 0) > MAX_PASSWORD_LENGTH) return false
        this.password = password?.ifEmpty { null }
        syncHistory()
        return true
    }

    /** Writes the document to [staged], encrypted with [password] if there is one. */
    private fun write(s: EditSession, staged: File, password: String?) {
        if (password == null) return s.writeTo(staged)
        // The readable document only touches the app's own cache, never the folder saved to.
        val plain = File.createTempFile("office_plain_", ".tmp", cacheDir)
        try {
            s.writeTo(plain)
            AgileEncryptor.encrypt(plain, staged, password, cacheDir)
        } finally {
            plain.delete()
        }
    }

    private fun markSaved(password: String?) {
        history.markSaved()
        savedPassword = password
        syncHistory()
    }

    fun undo(): Boolean {
        val s = session ?: return false
        beforeUndoHook?.invoke()
        if (!history.undo()) return false
        document = s.document
        revision++
        syncHistory()
        return true
    }

    fun redo(): Boolean {
        val s = session ?: return false
        beforeUndoHook?.invoke()
        if (!history.redo()) return false
        document = s.document
        revision++
        syncHistory()
        return true
    }

    /**
     * Saves changes back to the opened [Uri] or [File] by staging to a temp file first and
     * truncating on overwrite. Returns [SaveResult.NeedsSaveAs] when the source is read-only, and
     * [SaveResult.Conflict] when someone else changed it meanwhile, unless [overwrite] is true.
     */
    suspend fun save(context: Context, overwrite: Boolean = false): SaveResult {
        beforeSaveHook?.invoke()
        val s = session ?: return SaveResult.Failed(IllegalStateException("No active edit session"))
        if (isSaving) return SaveResult.Failed(IllegalStateException("Save already in progress"))
        val uri = targetUri
        val file = targetFile
        if (uri == null && file == null) return SaveResult.NeedsSaveAs
        val appContext = context.applicationContext
        isSaving = true
        val secret = password
        val guard = SaveGuard(version, overwrite)
        return try {
            val result = withContext(Dispatchers.IO) {
                when {
                    uri != null -> SafeFileSaver.saveToUri(appContext, uri, guard) { staged -> write(s, staged, secret) }
                    file != null -> SafeFileSaver.saveToFile(file, appContext.cacheDir, guard) { staged -> write(s, staged, secret) }
                    else -> SaveResult.NeedsSaveAs
                }
            }
            if (result is SaveResult.Saved) {
                version = guard.version
                markSaved(secret)
            } else if (result is SaveResult.NeedsSaveAs) {
                canOverwrite = false
            }
            result
        } finally {
            isSaving = false
        }
    }

    /**
     * Writes a copy to [uri] (for example from `ActivityResultContracts.CreateDocument`) using
     * staged atomic write. Subsequent [save] calls target [uri] once this succeeds.
     */
    suspend fun saveAs(context: Context, uri: Uri): SaveResult {
        beforeSaveHook?.invoke()
        val s = session ?: return SaveResult.Failed(IllegalStateException("No active edit session"))
        if (isSaving) return SaveResult.Failed(IllegalStateException("Save already in progress"))
        val appContext = context.applicationContext
        isSaving = true
        val secret = password
        val guard = SaveGuard(null, overwrite = true)
        return try {
            val result = withContext(Dispatchers.IO) {
                SafeFileSaver.saveToUri(appContext, uri, guard) { staged -> write(s, staged, secret) }
            }
            if (result is SaveResult.Saved) {
                targetUri = uri
                targetFile = null
                version = guard.version
                hasFile = true
                canOverwrite = true
                markSaved(secret)
            }
            result
        } finally {
            isSaving = false
        }
    }

    /**
     * Writes the document to a local [file] via staging. Useful for local files and JVM tests. When
     * [file] is the one opened or last saved, returns [SaveResult.Conflict] as [save] does.
     */
    suspend fun saveTo(
        file: File,
        stageDir: File = file.parentFile ?: cacheDir ?: File(System.getProperty("java.io.tmpdir") ?: "."),
        overwrite: Boolean = false,
    ): SaveResult {
        beforeSaveHook?.invoke()
        val s = session ?: return SaveResult.Failed(IllegalStateException("No active edit session"))
        if (isSaving) return SaveResult.Failed(IllegalStateException("Save already in progress"))
        isSaving = true
        val secret = password
        val guard = SaveGuard(version.takeIf { file == targetFile }, overwrite)
        return try {
            val result = withContext(Dispatchers.IO) {
                SafeFileSaver.saveToFile(file, stageDir, guard) { staged -> write(s, staged, secret) }
            }
            if (result is SaveResult.Saved) {
                targetFile = file
                targetUri = null
                version = guard.version
                hasFile = true
                canOverwrite = true
                markSaved(secret)
            }
            result
        } finally {
            isSaving = false
        }
    }

    internal val supportsRowEdit: Boolean get() = sheetSession?.supportsRowEdit == true

    internal val supportsColEdit: Boolean get() = sheetSession?.supportsColEdit == true

    internal val supportsStyleEdit: Boolean get() = sheetSession?.supportsStyleEdit == true

    internal val supportsCommentEdit: Boolean get() = sheetSession?.supportsCommentEdit == true

    /** Text of the comment on a cell, or null when it has none. */
    internal fun cellComment(sheetIndex: Int, row: Int, col: Int): String? =
        sheetSession?.cellComment(sheetIndex, row, col)

    /** Adds or edits the comment on a cell; a null or blank [text] deletes it. Returns true if anything changed. */
    internal fun setComment(sheetIndex: Int, row: Int, col: Int, text: String?): Boolean =
        applySheetCommand { it.setComment(sheetIndex, row, col, text, commentAuthor.trim()) }

    internal val supportsLayoutEdit: Boolean get() = sheetSession?.supportsLayoutEdit == true

    /** Merges cells into one, or splits the merged areas among them. Return true if anything changed. */
    internal fun mergeCells(sheetIndex: Int, range: CellRange): Boolean = applySheetCommand { it.mergeCells(sheetIndex, range) }

    internal fun unmergeCells(sheetIndex: Int, range: CellRange): Boolean = applySheetCommand { it.unmergeCells(sheetIndex, range) }

    internal fun setColumnWidth(sheetIndex: Int, col: Int, widthPt: Float): Boolean =
        applySheetCommand { it.setColumnWidth(sheetIndex, col, widthPt) }

    internal fun setRowHeight(sheetIndex: Int, row: Int, heightPt: Float): Boolean =
        applySheetCommand { it.setRowHeight(sheetIndex, row, heightPt) }

    internal val supportsSheetImages: Boolean get() = sheetSession?.supportsImages == true

    /** Puts a picture over a sheet, its corner at a cell's. Returns true if it was added. */
    internal fun insertSheetImage(sheetIndex: Int, row: Int, col: Int, image: NewImage): Boolean =
        applySheetCommand { it.insertImage(sheetIndex, row, col, image) }

    internal fun rawCell(sheetIndex: Int, row: Int, col: Int): String =
        sheetSession?.rawCell(sheetIndex, row, col) ?: ""

    /** The cells that one array formula, in the first of them, fills with this one; null when there is none. */
    internal fun arrayAt(sheetIndex: Int, row: Int, col: Int): CellRange? = sheetSession?.arrayAt(sheetIndex, row, col)

    internal fun hasArrays(sheetIndex: Int, range: CellRange): Boolean = sheetSession?.hasArrays(sheetIndex, range) == true

    internal fun cellStyle(sheetIndex: Int, row: Int, col: Int): CellStyle =
        sheetSession?.cellStyle(sheetIndex, row, col) ?: CellStyle.DEFAULT

    internal fun setCell(sheetIndex: Int, row: Int, col: Int, raw: String): Boolean =
        applySheetCommand { it.setCell(sheetIndex, row, col, raw) }

    internal fun updateCellStyle(sheetIndex: Int, row: Int, col: Int, patch: CellStylePatch): Boolean =
        applySheetCommand { it.updateCellStyle(sheetIndex, row, col, patch) }

    internal fun insertRow(sheetIndex: Int, at: Int): Boolean =
        applySheetCommand { it.insertRow(sheetIndex, at) }

    internal fun deleteRow(sheetIndex: Int, at: Int): Boolean =
        applySheetCommand { it.deleteRow(sheetIndex, at) }

    internal fun insertCol(sheetIndex: Int, at: Int): Boolean =
        applySheetCommand { it.insertCol(sheetIndex, at) }

    internal fun deleteCol(sheetIndex: Int, at: Int): Boolean =
        applySheetCommand { it.deleteCol(sheetIndex, at) }

    /** Text of a slide's shape or table cell, or null when it cannot be edited. */
    internal fun slideText(slide: Int, source: SlideSource, row: Int = -1, col: Int = -1): String? =
        slideSession?.shapeText(slide, source, row, col)

    /** Replaces the text of a slide's shape or table cell. Returns true if anything changed. */
    internal fun setSlideText(slide: Int, source: SlideSource, row: Int, col: Int, text: String): Boolean =
        applySlideCommand { it.setShapeText(slide, source, row, col, text) }

    /** Speaker's notes of a slide ("" for none), or null when they cannot be edited. */
    internal fun slideNotes(slide: Int): String? = slideSession?.notesText(slide)

    /** Replaces the speaker's notes of a slide. Returns true if anything changed. */
    internal fun setSlideNotes(slide: Int, text: String): Boolean =
        applySlideCommand { it.setNotes(slide, text) }

    /** The box, in EMU, of top-level item [item] of a slide's shape tree, or null when it cannot be moved. */
    internal fun slideItemFrame(slide: Int, item: Int): com.officeviewer.model.Transform? =
        slideSession?.itemFrame(slide, item)

    /** Moves and resizes a slide item to a box in EMU. Returns true if anything changed. */
    internal fun setSlideItemFrame(slide: Int, item: Int, x: Float, y: Float, w: Float, h: Float): Boolean =
        applySlideCommand { it.setItemFrame(slide, item, x, y, w, h) }

    /** Puts a picture on a slide; returns its item in the shape tree, or null when it could not. */
    internal fun insertSlideImage(slide: Int, image: NewImage): Int? {
        val s = slideSession ?: return null
        return s.insertImage(slide, image)?.also { push(s, it.command) }?.item
    }

    /** Moves slide [from] to the place of slide [to]. Returns true if anything changed. */
    internal fun moveSlide(from: Int, to: Int): Boolean = applySlideCommand { it.moveSlide(from, to) }

    /** Puts a copy of a slide right after it. Returns true if it was copied. */
    internal fun duplicateSlide(slide: Int): Boolean = applySlideCommand { it.duplicateSlide(slide) }

    /** Removes a slide, unless it is the only one shown. Returns true if it was removed. */
    internal fun deleteSlide(slide: Int): Boolean = applySlideCommand { it.deleteSlide(slide) }

    /** Text of a Word paragraph (see [WordEditSession.paragraphText]), or null when it cannot be edited. */
    internal fun paragraphText(id: Int): String? = wordSession?.paragraphText(id)

    /** Replaces the text of a Word paragraph, splitting it at typed line ends; null when nothing changed. */
    internal fun setParagraphText(id: Int, text: String): WordEdit? = applyWordEdit { it.setParagraphText(id, text) }

    /** Joins a Word paragraph to the one before it; null when that cannot be done. */
    internal fun mergeWithPrevious(id: Int): WordEdit? = applyWordEdit { it.mergeWithPrevious(id) }

    /** Removes a Word paragraph; null when nothing changed. */
    internal fun deleteParagraph(id: Int): WordEdit? = applyWordEdit { it.deleteParagraph(id) }

    /** How the text of a Word paragraph looks. */
    internal fun paragraphSpans(id: Int): List<WordSpan> = wordSession?.paragraphSpans(id).orEmpty()

    /** Formats part of a Word paragraph's text; null when nothing changed. */
    internal fun formatText(id: Int, from: Int, to: Int, format: WordFormat): WordEdit? =
        applyWordEdit { it.formatText(id, from, to, format) }

    /** What a Word paragraph is: a heading, in a list; null when it cannot be edited. */
    internal fun structure(id: Int): WordStructure? = wordSession?.structure(id)

    /** Makes a Word paragraph a heading, or plain text for 0; null when nothing changed. */
    internal fun setHeading(id: Int, level: Int): WordEdit? = applyWordEdit { it.setHeading(id, level) }

    /** Puts a Word paragraph in a list, or in none; null when nothing changed. */
    internal fun setList(id: Int, kind: WordList?): WordEdit? = applyWordEdit { it.setList(id, kind) }

    /** Moves a Word list paragraph in or out by levels; null when nothing changed. */
    internal fun moveListLevel(id: Int, by: Int): WordEdit? = applyWordEdit { it.moveListLevel(id, by) }

    /** Whether paragraph [id] is in a text box, where Word has no comments. */
    internal fun inTextBox(id: Int): Boolean = wordSession?.inTextBox(id) == true

    internal fun inWordTable(id: Int): Boolean = wordSession?.inTable(id) == true

    /** Changes the rows or columns of the table a Word paragraph is in; null when that cannot be done. */
    internal fun editWordTable(id: Int, how: WordTableEdit): WordEdit? = applyWordEdit { it.editTable(id, how) }

    /** Puts a picture before character [at] of a Word paragraph's text; null when it cannot go there. */
    internal fun insertWordImage(id: Int, at: Int, image: NewImage): WordEdit? = applyWordEdit { it.insertImage(id, at, image) }

    /** Comments on part of a Word paragraph's text, as [commentAuthor]; null when nothing changed. */
    internal fun addWordComment(id: Int, from: Int, to: Int, text: String): WordEdit? =
        applyWordEdit { it.addComment(id, from, to, text, commentAuthor.trim()) }

    /** Text of a Word comment, or null when there is none with this id. */
    internal fun wordCommentText(comment: String): String? = wordSession?.commentText(comment)

    /** Replaces the text of a Word comment; null when nothing changed. */
    internal fun setWordComment(comment: String, text: String): WordEdit? = applyWordEdit { it.setCommentText(comment, text) }

    /** Marks a Word comment's thread resolved or open again; null when nothing changed. */
    internal fun resolveWordComment(comment: String, resolved: Boolean): WordEdit? =
        applyWordEdit { it.setCommentResolved(comment, resolved) }

    /** Removes a Word comment and its replies; null when there is none. */
    internal fun deleteWordComment(comment: String): WordEdit? = applyWordEdit { it.deleteComment(comment) }

    private inline fun applyWordEdit(action: (WordEditSession) -> WordEdit?): WordEdit? {
        val s = wordSession ?: return null
        s.tracking = if (trackChanges) commentAuthor.trim() else null
        return action(s)?.also { push(s, it.command) }
    }

    private inline fun applySlideCommand(action: (SlideEditSession) -> com.officeviewer.internal.edit.EditCommand?): Boolean {
        val s = slideSession ?: return false
        return push(s, action(s))
    }

    private inline fun applySheetCommand(action: (SheetEditSession) -> com.officeviewer.internal.edit.EditCommand?): Boolean {
        val s = sheetSession ?: return false
        return push(s, action(s))
    }

    private fun push(s: EditSession, cmd: com.officeviewer.internal.edit.EditCommand?): Boolean {
        cmd ?: return false
        history.push(cmd)
        document = s.document
        revision++
        syncHistory()
        return true
    }

    internal fun attach(
        newSession: EditSession?,
        file: File?,
        uri: Uri?,
        fileName: String?,
        overwriteAllowed: Boolean,
        appCacheDir: File?,
        legacy: Boolean = false,
        password: String? = null,
        version: FileVersion? = null,
    ) {
        if (session === newSession && targetFile == file && targetUri == uri) return
        session?.close()
        session = newSession
        this.version = version
        followFile()
        targetFile = file
        targetUri = uri
        cacheDir = appCacheDir
        this.password = password
        savedPassword = password
        history.clear()
        document = newSession?.document
        isEditable = newSession != null
        needsConversion = legacy
        hasFile = file != null || uri != null
        format = newSession?.format
        suggestedFileName = fileName
        suggestedMimeType = newSession?.suggestedMimeType
        canOverwrite = newSession != null && overwriteAllowed
        revision++
        syncHistory()
    }

    internal fun detach() {
        session?.close()
        session = null
        version = null
        followFile()
        targetFile = null
        targetUri = null
        password = null
        savedPassword = null
        history.clear()
        document = null
        isEditable = false
        needsConversion = false
        hasFile = false
        format = null
        suggestedFileName = null
        suggestedMimeType = null
        canOverwrite = false
        beforeSaveHook = null
        beforeUndoHook = null
        syncHistory()
    }

    /** Tracks changes while the open file asks for it. */
    private fun followFile() {
        val asks = wordSession?.tracksChanges == true
        if (trackedByFile && !asks) trackChanges = false
        trackedByFile = asks && (trackedByFile || !trackChanges)
        if (asks) trackChanges = true
    }

    private fun syncHistory() {
        canUndo = history.canUndo
        canRedo = history.canRedo
        hasPassword = password != null
        isDirty = history.isDirty || password != savedPassword
    }

    companion object {
        /** The longest password Office takes. */
        const val MAX_PASSWORD_LENGTH: Int = AgileEncryptor.MAX_PASSWORD
    }
}

/** An [OfficeEditState] kept across recompositions. */
@Composable
fun rememberOfficeEditState(enabled: Boolean = true, commentAuthor: String = ""): OfficeEditState =
    remember { OfficeEditState(enabled, commentAuthor) }
