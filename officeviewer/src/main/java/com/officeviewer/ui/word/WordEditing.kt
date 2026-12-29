package com.officeviewer.ui.word

import androidx.compose.foundation.background
import androidx.compose.foundation.border
import androidx.compose.foundation.clickable
import androidx.compose.foundation.horizontalScroll
import androidx.compose.foundation.rememberScrollState
import androidx.compose.foundation.layout.size
import androidx.compose.foundation.shape.CircleShape
import androidx.compose.foundation.text.input.setTextAndPlaceCursorAtEnd
import androidx.compose.runtime.mutableIntStateOf
import androidx.compose.foundation.ExperimentalFoundationApi
import androidx.compose.foundation.layout.Arrangement
import androidx.compose.foundation.layout.Box
import androidx.compose.foundation.layout.Column
import androidx.compose.foundation.layout.Row
import androidx.compose.foundation.layout.Spacer
import androidx.compose.foundation.layout.fillMaxWidth
import androidx.compose.foundation.layout.padding
import androidx.compose.foundation.layout.widthIn
import androidx.compose.foundation.shape.RoundedCornerShape
import androidx.compose.foundation.text.BasicTextField
import androidx.compose.foundation.text.input.OutputTransformation
import androidx.compose.foundation.text.input.TextFieldLineLimits
import androidx.compose.foundation.text.input.TextFieldState
import androidx.compose.foundation.text.input.insert
import androidx.compose.material3.HorizontalDivider
import androidx.compose.material3.Surface
import androidx.compose.material3.Text
import androidx.compose.material3.TextButton
import androidx.compose.runtime.Composable
import androidx.compose.runtime.DisposableEffect
import androidx.compose.runtime.LaunchedEffect
import androidx.compose.runtime.Stable
import androidx.compose.runtime.getValue
import androidx.compose.runtime.mutableStateOf
import androidx.compose.runtime.remember
import androidx.compose.runtime.setValue
import androidx.compose.runtime.snapshotFlow
import androidx.compose.ui.Alignment
import androidx.compose.ui.Modifier
import androidx.compose.ui.focus.FocusRequester
import androidx.compose.ui.focus.focusRequester
import androidx.compose.ui.geometry.Offset
import androidx.compose.ui.geometry.Rect
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.graphics.SolidColor
import androidx.compose.ui.text.TextRange
import androidx.compose.ui.text.style.TextOverflow
import androidx.compose.ui.text.AnnotatedString
import androidx.compose.ui.text.SpanStyle
import androidx.compose.ui.text.TextStyle
import androidx.compose.ui.text.buildAnnotatedString
import androidx.compose.ui.text.withStyle
import androidx.compose.ui.text.font.FontWeight
import androidx.compose.ui.unit.dp
import androidx.compose.ui.unit.sp
import com.officeviewer.internal.docx.DocxTextPatcher.OBJECT
import com.officeviewer.internal.edit.NewImage
import com.officeviewer.internal.edit.WordEdit
import com.officeviewer.internal.edit.WordFormat
import com.officeviewer.internal.edit.WordList
import com.officeviewer.internal.edit.WordStructure
import com.officeviewer.internal.edit.WordTableEdit
import com.officeviewer.internal.edit.WordSpan
import com.officeviewer.model.RunProps
import com.officeviewer.model.ChangeKind
import com.officeviewer.model.WordBlock
import com.officeviewer.model.WordChange
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.WordTable
import com.officeviewer.ui.ColorChip
import com.officeviewer.ui.CommentActions
import com.officeviewer.ui.CommentEditorPanel
import com.officeviewer.ui.CommentItem
import com.officeviewer.ui.CommentPanel
import com.officeviewer.ui.FormatChip
import com.officeviewer.ui.OfficeStrings
import com.officeviewer.ui.TEXT_COLOR_SWATCHES
import com.officeviewer.ui.OfficeEditState
import com.officeviewer.ui.formatCommentDate
import com.officeviewer.ui.officeStrings
import com.officeviewer.ui.rememberImagePicker
import kotlinx.coroutines.delay
import kotlinx.coroutines.flow.collectLatest

/** Word's blue, for edit outlines and controls. */
internal val WORD_ACCENT = Color(0xFF185ABD)

/**
 * Edits one paragraph at a time in [field]. The keyboard only ever sees a plain text field, so
 * composing (Telex, VNI) works as anywhere else; what was typed goes to the document when typing
 * pauses, and at once for Enter (splits the paragraph), Backspace at its start (joins it to the one
 * before), saving, undoing and moving to another paragraph.
 */
@Stable
internal class WordEditor(private val edit: OfficeEditState) {
    /** Whether the document is shown as one flow of text instead of pages. */
    var flow by mutableStateOf(false)

    /** The paragraph being edited (see [com.officeviewer.model.WordParagraph.source]), or null. */
    var active by mutableStateOf<Int?>(null)
        private set

    /** The words of [notice]. */
    var strings: OfficeStrings = OfficeStrings.forLocale()

    /** Something to tell the user, shown for a moment. */
    var notice by mutableStateOf<String?>(null)

    /**
     * [GUARD] and the paragraph's text. A keyboard says nothing when Backspace is pressed with no text
     * before the caret; with the guard there it deletes the guard, which [onChange] sees.
     */
    val field = TextFieldState()

    /** How the active paragraph's text looked when it was last read; see [spansNow]. */
    private var spans by mutableStateOf(Spans("", emptyList()))

    /** What the active paragraph is: a heading, in a list. */
    var structure by mutableStateOf<WordStructure?>(null)
        private set

    /** Whether the active paragraph is in a table. */
    var inTable by mutableStateOf(false)
        private set

    /** The comment being written, or null; its text is in [draftText]. */
    var draft by mutableStateOf<CommentDraft?>(null)
        private set
    val draftText = TextFieldState()

    /** Ids of the comments shown in a card, or null. */
    var viewing by mutableStateOf<List<String>?>(null)

    /** Which of [changes] is shown for review, or null. */
    private var reviewing by mutableStateOf<Int?>(null)

    /** Tracked changes that can be accepted or rejected, in order. */
    val changes: List<WordChange> get() = edit.changes

    /** The tracked change being reviewed, or null. */
    val change: WordChange? get() = reviewing?.let { i -> changes.let { it.getOrNull(i.coerceAtMost(it.size - 1)) } }

    var tracking: Boolean
        get() = edit.trackChanges
        set(value) {
            // What was typed before is still as it was then.
            flush()
            edit.trackChanges = value
            notice = if (value) strings.trackingOn else strings.trackingOff
        }

    /** The active paragraph's text in the document, and all of [field] as last seen. */
    private var base = ""
    private var seen = ""

    private fun typed(): String = field.text.toString().removePrefix(GUARD)

    /** Opens paragraph [id] with the caret at [caret] (the end when null). */
    fun open(id: Int?, caret: Int? = null): Boolean {
        flush()
        val t = id?.let { edit.paragraphText(it) }
        if (t == null) {
            notice = strings.paragraphLocked
            return false
        }
        active = id
        reviewing = null
        closeComments()
        load(t, caret ?: t.length)
        return true
    }

    /** Opens paragraph [id] with the caret where [shown], its text as laid out, was tapped at [offset]. */
    fun openAt(id: Int?, shown: AnnotatedString, offset: Int) {
        if (reviewing != null) {
            // While reviewing, a tap on another change goes to it.
            val tapped = shown.getStringAnnotations(CHANGE, offset, offset).lastOrNull()?.item?.toIntOrNull()
            val index = changes.indexOfFirst { it.id == tapped || tapped in it.more }
            if (tapped != null && index >= 0) {
                reviewing = index
                return
            }
        }
        if (id != null && id == active) flush()
        val (text, at) = kept(shown, offset)
        open(id, id?.let { edit.paragraphText(it) }?.let { caretIn(it, text, at) })
    }

    // ------------------------------------------------------------------ tracked changes

    /** Shows the tracked changes for review, from the first one of the open paragraph on. */
    fun startReview() {
        flush()
        val from = changes.indexOfFirst { it.paragraph == active }
        close()
        reviewing = if (changes.isEmpty()) null else from.coerceAtLeast(0)
    }

    fun stopReview() {
        reviewing = null
    }

    fun position(): Int = changes.indexOfFirst { it === change }

    fun stepReview(by: Int) {
        if (changes.isNotEmpty()) reviewing = (position() + by).mod(changes.size)
    }

    /** Accepts or rejects the change shown, and goes on to the next; or does so with [all] of them. */
    fun resolve(accept: Boolean, all: Boolean = false) {
        val at = position()
        val chosen = if (all) changes else listOfNotNull(change)
        if (!edit.resolveChanges(chosen, accept)) {
            notice = strings.changeLocked
            return
        }
        reviewing = if (changes.isEmpty()) null else at.coerceIn(0, changes.size - 1)
        if (changes.isEmpty()) notice = strings.changesDone
        else if (all) notice = strings.changesLeft(changes.size)
    }

    fun close() {
        flush()
        active = null
        closeComments()
    }

    fun delete() {
        flush()
        val id = active ?: return
        val done = edit.deleteParagraph(id)
        if (done == null) notice = strings.paragraphDeleteFailed else moveTo(done)
    }

    /** Applies text typed so far to the document. */
    fun flush() {
        val id = active ?: return
        val t = typed()
        if (t == base) return
        val done = edit.setParagraphText(id, t)
        base = t
        if (done != null && done.paragraphs.size > 1) {
            // The caret stays by the same character, now in one of the new paragraphs.
            var caret = (field.selection.start - GUARD.length).coerceAtLeast(0)
            for ((i, part) in done.paragraphs.withIndex()) {
                val length = edit.paragraphText(part)?.length ?: 0
                if (caret <= length || i == done.paragraphs.size - 1) {
                    active = part
                    load(edit.paragraphText(part).orEmpty(), caret)
                    return
                }
                caret -= length + 1
            }
        }
        readSpans()
    }

    private fun readSpans() {
        spans = Spans(base, active?.let { edit.paragraphSpans(it) }.orEmpty())
        structure = active?.let { edit.structure(it) }
        inTable = active?.let { edit.inWordTable(it) } == true
    }

    /** How [now], the text in [field], looks; what is not yet in the document looks like what it follows. */
    private fun spansNow(now: String): List<WordSpan> =
        spans.let { if (now == it.text) it.list else moved(it.list, it.text, now) }

    /**
     * Shows the text of [field] as it is formatted, with sizes as [size] gives them, and objects as boxes.
     * Keep the result: a field given another one starts the keyboard anew, in the middle of a word.
     */
    fun output(size: (Float) -> Float) = OutputTransformation {
        val shown = spansNow(asCharSequence().toString().removePrefix(GUARD))
        for (i in 0 until length) if (charAt(i) == OBJECT) replace(i, i + 1, "▣")
        for (s in shown) {
            val from = (s.start + GUARD.length).coerceAtMost(length)
            val to = (s.end + GUARD.length).coerceAtMost(length)
            if (from >= to) continue
            addStyle(spanStyle(s.props.copy(sizePt = size(s.props.sizePt))), from, to)
            if (s.props.comments.isNotEmpty()) addStyle(SpanStyle(background = COMMENTED), from, to)
        }
    }

    // ------------------------------------------------------------------ formatting

    /** The selected text, or the word the caret is in ([touching]: or at the end of), as offsets into the text. */
    private fun target(touching: Boolean = false): IntRange? {
        val t = typed()
        val from = (field.selection.min - GUARD.length).coerceIn(0, t.length)
        val to = (field.selection.max - GUARD.length).coerceIn(0, t.length)
        return if (from < to) from until to else wordAt(t, from, touching)
    }

    /** How the selected text looks, or the text at the caret. What differs within it is null. */
    fun look(): WordFormat {
        val list = spansNow(typed())
        val at = (field.selection.min - GUARD.length).coerceAtLeast(0)
        val range = target() ?: (maxOf(at - 1, 0)..maxOf(at - 1, 0))
        val props = list.filter { it.start <= range.last && it.end > range.first }.map { it.props }
        fun <T> common(value: (RunProps) -> T): T? = props.map(value).distinct().singleOrNull()
        return WordFormat(
            bold = props.isNotEmpty() && props.all { it.bold },
            italic = props.isNotEmpty() && props.all { it.italic },
            underline = props.isNotEmpty() && props.all { it.underline },
            color = common { it.color },
            sizePt = common { it.sizePt },
        )
    }

    fun format(format: WordFormat) {
        flush()
        val id = active ?: return
        val range = target()
        if (range == null) {
            notice = strings.selectTextFirst
            return
        }
        if (edit.formatText(id, range.first, range.last + 1, format) != null) readSpans()
    }

    /** Makes the paragraph a heading of [level], or plain text for 0. */
    fun setHeading(level: Int) = restructure { edit.setHeading(it, level) }

    /** Puts the paragraph in a list of [kind], or takes it out of the one it is in. */
    fun toggleList(kind: WordList) = restructure { edit.setList(it, kind.takeIf { k -> k != structure?.list }) }

    fun moveListLevel(by: Int) = restructure { edit.moveListLevel(it, by) }

    private inline fun restructure(change: (Int) -> WordEdit?) {
        flush()
        val id = active ?: return
        if (change(id) != null) readSpans()
    }

    /** Changes the table at the cell the caret is in, and goes to the cell added or left there. */
    fun changeTable(how: WordTableEdit) {
        flush()
        val id = active ?: return
        val done = edit.editWordTable(id, how)
        if (done == null) notice = strings.tableLocked else moveTo(done)
    }

    /** Puts [image] where the caret is. */
    fun insertImage(image: NewImage) {
        flush()
        val id = active ?: return
        val done = edit.insertWordImage(id, field.selection.max - GUARD.length, image)
        if (done == null) notice = strings.paragraphImageFailed else moveTo(done)
    }

    // ------------------------------------------------------------------ comments

    /** Starts a comment on the selected text, else on the word at the caret, else on the whole paragraph. */
    fun startComment() {
        flush()
        val id = active ?: return
        if (edit.inTextBox(id)) {
            notice = strings.textBoxNoComments
            return
        }
        val range = target(touching = true) ?: typed().indices
        viewing = null
        draftText.setTextAndPlaceCursorAtEnd("")
        draft = CommentDraft(null, id, range.first, range.last + 1)
    }

    fun editComment(comment: String) {
        val t = edit.wordCommentText(comment) ?: return
        draftText.setTextAndPlaceCursorAtEnd(t)
        draft = CommentDraft(comment)
    }

    fun saveComment() {
        val d = draft ?: return
        val t = draftText.text.toString()
        if (t.isBlank()) {
            notice = strings.commentEmpty
            return
        }
        if (d.comment != null) edit.setWordComment(d.comment, t) else edit.addWordComment(d.paragraph, d.from, d.to, t)
        draft = null
    }

    fun cancelComment() {
        draft = null
    }

    fun resolveComment(comment: String, resolved: Boolean) {
        edit.resolveWordComment(comment, resolved)
    }

    fun deleteComment(comment: String) {
        edit.deleteWordComment(comment)
        draft = null
    }

    val commentAuthor: String get() = edit.commentAuthor

    private fun closeComments() {
        draft = null
        viewing = null
    }

    private fun moveTo(done: WordEdit) {
        val id = done.paragraphs.firstOrNull()
        val t = id?.let { edit.paragraphText(it) }
        active = id.takeIf { t != null }
        if (t != null) load(t, done.caret)
    }

    @OptIn(ExperimentalFoundationApi::class)
    private fun load(t: String, caret: Int) {
        base = t
        seen = GUARD + t
        field.edit {
            replace(0, length, seen)
            selection = TextRange(GUARD.length + caret.coerceIn(0, t.length))
        }
        // The field's own undo would bring back another paragraph's text; the document has its own.
        field.undoState.clearHistory()
        readSpans()
    }

    /** Follows the field while the editor is shown. */
    suspend fun follow() {
        snapshotFlow { field.text.toString() to field.selection }.collectLatest { (now, selection) ->
            if (active == null) return@collectLatest
            if (now != seen) onChange(now)
            else if (selection.min < GUARD.length) keepOffGuard()
            // The first change shows at once that there is something to save or undo.
            if (edit.isDirty) delay(COMMIT_DELAY)
            flush()
        }
    }

    private fun keepOffGuard() = field.edit {
        selection = TextRange(selection.start.coerceAtLeast(GUARD.length), selection.end.coerceAtLeast(GUARD.length))
    }

    private fun onChange(now: String) {
        val before = seen
        seen = now
        if (!now.startsWith(GUARD)) {
            if (now == before.removePrefix(GUARD)) {
                joinToPrevious()
                return
            }
            field.edit { insert(0, GUARD) }
            seen = GUARD + now
        }
        if (now.count { it == OBJECT } < before.count { it == OBJECT }) {
            // Pictures, notes and fields are not deleted by typing over them.
            // The caret stays before the text that followed it.
            val after = field.text.length - field.selection.max
            field.edit {
                replace(0, length, before)
                selection = TextRange((before.length - after).coerceIn(GUARD.length, before.length))
            }
            seen = before
            notice = strings.objectsKept
            return
        }
        if (now == GUARD + "\n" && base.isEmpty() && structure?.list != null) {
            // Enter in an empty item ends the list, or goes one level out.
            field.edit {
                replace(0, length, GUARD)
                selection = TextRange(GUARD.length)
            }
            seen = GUARD
            restructure { if (structure!!.level > 0) edit.moveListLevel(it, -1) else edit.setList(it, null) }
            return
        }
        if (now.count { it == '\n' } > before.count { it == '\n' }) flush()
    }

    private fun joinToPrevious() {
        field.edit {
            insert(0, GUARD)
            selection = TextRange(GUARD.length)
        }
        seen = field.text.toString()
        flush()
        val id = active ?: return
        if (structure?.list != null && (structure?.heading ?: 0) == 0) {
            // The first Backspace takes away the bullet or number.
            restructure { edit.setList(it, null) }
            return
        }
        val done = edit.mergeWithPrevious(id)
        if (done == null) notice = strings.paragraphJoinFailed else moveTo(done)
    }

    /** After any change to the document: shows what an undo or redo did to the paragraph. */
    fun onDocumentChanged() {
        val id = active ?: return
        val t = edit.paragraphText(id)
        if (t == null) {
            val other = edit.wordSession?.lastTouched
            val otherText = other?.let { edit.paragraphText(it) }
            active = other.takeIf { otherText != null }
            if (otherText != null) load(otherText, otherText.length)
        } else if (t != base) {
            load(t, field.selection.start - GUARD.length)
        } else {
            readSpans()
        }
    }

    companion object {
        private const val GUARD = "\u200B"
        private const val COMMIT_DELAY = 700L

        /**
         * The place in paragraph text [text] of character [offset] of [shown], the paragraph as laid
         * out: with its list label before it, and tabs as objects. Null when they do not line up.
         */
        fun caretIn(text: String, shown: String, offset: Int): Int? {
            fun same(a: Char, b: Char) = a.equals(b, ignoreCase = true) || a == OBJECT || b == OBJECT
            for (label in 0..minOf(offset, MAX_LABEL)) {
                val n = offset - label
                if (n <= text.length && (0 until n).all { same(text[it], shown[label + it]) } &&
                    (n == text.length || offset == shown.length || same(text[n], shown[offset]))
                ) return n
            }
            // The rest of a paragraph that starts in another text box.
            val before = text.length - shown.length
            return if (before > 0 && shown.indices.all { same(text[before + it], shown[it]) }) before + offset else null
        }

        /** [shown] and [offset] in it without what is not in the paragraph's text; see [GONE]. */
        fun kept(shown: AnnotatedString, offset: Int): Pair<String, Int> {
            val gone = BooleanArray(shown.length)
            for (r in shown.getStringAnnotations(GONE, 0, shown.length)) gone.fill(true, r.start, r.end)
            return shown.text.filterIndexed { i, _ -> !gone[i] } to (0 until offset.coerceAtMost(shown.length)).count { !gone[it] }
        }

        private const val MAX_LABEL = 12

        /** The word of [text] with [caret] inside it; [touching] takes one it is only next to as well. */
        fun wordAt(text: String, caret: Int, touching: Boolean): IntRange? {
            fun part(i: Int) = i in text.indices && (text[i].isLetterOrDigit() || Character.getType(text[i]) == Character.NON_SPACING_MARK.toInt())
            if (if (touching) !part(caret - 1) && !part(caret) else !part(caret - 1) || !part(caret)) return null
            var from = caret
            var to = caret
            while (part(from - 1)) from--
            while (part(to)) to++
            return from until to
        }

        /** [spans] of text [old], moved to where they are in [new], in which one stretch was changed. */
        fun moved(spans: List<WordSpan>, old: String, new: String): List<WordSpan> {
            val most = minOf(old.length, new.length)
            var head = 0
            while (head < most && old[head] == new[head]) head++
            var tail = 0
            while (tail < most - head && old[old.length - 1 - tail] == new[new.length - 1 - tail]) tail++
            // A place in what was changed goes to its end, so new text looks like what it replaced or follows.
            fun place(i: Int) = if (i < head || i == 0) i else if (i >= old.length - tail) i + new.length - old.length else new.length - tail
            return spans.map { WordSpan(place(it.start), place(it.end), it.props) }.filter { it.start < it.end }
        }
    }
}

/** How the parts of a paragraph's [text] look. */
private class Spans(val text: String, val list: List<WordSpan>)

/** A comment being written: a change to [comment], or a new one on part of a paragraph. */
internal class CommentDraft(val comment: String?, val paragraph: Int = -1, val from: Int = 0, val to: Int = 0)

/** The editor for [edit], kept in step with the document and with saving. */
@Composable
internal fun rememberWordEditor(edit: OfficeEditState): WordEditor {
    val session = edit.wordSession
    val editor = remember(edit, session) { WordEditor(edit) }
    editor.strings = officeStrings()
    LaunchedEffect(editor, edit.enabled) {
        if (edit.enabled) {
            editor.notice = editor.strings.paragraphHint
            editor.follow()
        } else {
            editor.close()
        }
    }
    LaunchedEffect(editor, edit.revision) { editor.onDocumentChanged() }
    LaunchedEffect(editor, editor.notice) {
        if (editor.notice != null) {
            delay(3000)
            editor.notice = null
        }
    }
    DisposableEffect(editor) {
        val hook = { editor.flush() }
        edit.beforeSaveHook = hook
        edit.beforeUndoHook = hook
        onDispose {
            if (edit.beforeSaveHook === hook) edit.beforeSaveHook = null
            if (edit.beforeUndoHook === hook) edit.beforeUndoHook = null
        }
    }
    return editor
}

/**
 * The field of [editor], showing text as it is formatted, with sizes as [size] gives them. It takes the
 * focus when shown, for each paragraph opened, and back when a comment is done.
 */
@Composable
internal fun WordTextField(
    editor: WordEditor,
    style: TextStyle,
    lineLimits: TextFieldLineLimits,
    modifier: Modifier = Modifier,
    size: (Float) -> Float,
) {
    val focus = remember { FocusRequester() }
    LaunchedEffect(editor.active, editor.draft == null) { if (editor.draft == null) runCatching { focus.requestFocus() } }
    BasicTextField(
        state = editor.field,
        textStyle = style,
        lineLimits = lineLimits,
        cursorBrush = SolidColor(WORD_ACCENT),
        outputTransformation = remember(editor) { editor.output(size) },
        modifier = modifier.fillMaxWidth().focusRequester(focus),
    )
}

/** Over the pages: the paragraph being edited, at a size that is easy to read and type at. */
@Composable
internal fun WordEditorPanel(doc: WordDocument, editor: WordEditor, modifier: Modifier = Modifier) {
    if (editor.active == null || editor.draft != null || editor.viewing != null) return
    val strings = officeStrings()
    Surface(
        modifier = modifier.padding(12.dp).widthIn(max = 640.dp).fillMaxWidth(),
        shape = RoundedCornerShape(14.dp),
        color = Color.White,
        shadowElevation = 8.dp,
    ) {
        Column {
            Row(Modifier.fillMaxWidth().padding(start = 14.dp, end = 6.dp), verticalAlignment = Alignment.CenterVertically) {
                Text(strings.paragraphEdit, fontSize = 13.sp, fontWeight = FontWeight.SemiBold, color = Color(0xFF202020))
                Spacer(Modifier.weight(1f))
                TextButton(onClick = { editor.delete() }) { Text(strings.paragraphDelete, fontSize = 13.sp, color = Color(0xFFC5221F)) }
                TextButton(onClick = { editor.close() }) {
                    Text(strings.close, fontSize = 13.sp, fontWeight = FontWeight.Bold, color = WORD_ACCENT)
                }
            }
            HorizontalDivider(color = Color(0xFFEEEEEE))
            WordFormatBar(doc, editor)
            WordTextField(
                editor,
                TextStyle(color = Color(0xFF202020), fontSize = 16.sp, lineHeight = 23.sp),
                TextFieldLineLimits.MultiLine(minHeightInLines = 2, maxHeightInLines = 7),
                Modifier.padding(horizontal = 14.dp, vertical = 10.dp),
                // Near one size, so that a title or a footnote is as easy to edit.
                size = { it.coerceIn(12f, 20f) * 16f / 12f },
            )
        }
    }
}

/** Above the document while editing: pages, or one flow of text, and there what to do with the open paragraph. */
@Composable
internal fun WordModeBar(doc: WordDocument, editor: WordEditor) {
    val strings = officeStrings()
    Row(
        Modifier.fillMaxWidth().background(Color.White).padding(horizontal = 12.dp, vertical = 6.dp),
        horizontalArrangement = Arrangement.spacedBy(8.dp),
        verticalAlignment = Alignment.CenterVertically,
    ) {
        Row(Modifier.weight(1f).horizontalScroll(rememberScrollState()), Arrangement.spacedBy(8.dp)) {
            ModeChip(strings.pagesMode, !editor.flow) { editor.flow = false }
            ModeChip(strings.draftMode, editor.flow) { editor.flow = true }
            ModeChip(strings.trackChanges, editor.tracking) { editor.tracking = !editor.tracking }
            val count = editor.changes.size
            if (count > 0) ModeChip("± $count", editor.change != null) { if (editor.change == null) editor.startReview() else editor.stopReview() }
        }
        if (editor.flow && editor.active != null) {
            BarAction(strings.paragraphDelete, Color(0xFFC5221F)) { editor.delete() }
            BarAction(strings.close, WORD_ACCENT) { editor.close() }
        }
    }
    if (editor.flow && editor.active != null) WordFormatBar(doc, editor)
    HorizontalDivider(color = Color(0xFFE0E0E0))
}

/** Sizes offered, in points; the buttons beside them go to the next one. */
private val SIZES = floatArrayOf(8f, 9f, 10f, 11f, 12f, 13f, 14f, 16f, 18f, 20f, 24f, 28f, 36f, 48f, 72f)

private fun sizeLabel(pt: Float) = if (pt == pt.toInt().toFloat()) pt.toInt().toString() else pt.toString()

/** Formatting for the selected text, and the comments of the open paragraph. */
@Composable
private fun WordFormatBar(doc: WordDocument, editor: WordEditor) {
    val strings = officeStrings()
    val look = editor.look()
    val structure = editor.structure
    val pickImage = rememberImagePicker { editor.insertImage(it) }
    // 0 = closed, 1 = colours, 2 = sizes, 3 = heading and list, 4 = table
    var picker by remember { mutableIntStateOf(0) }
    LaunchedEffect(editor.active) { if (picker != 4) picker = 0 }
    val row = Modifier.fillMaxWidth().background(Color.White).horizontalScroll(rememberScrollState()).padding(horizontal = 12.dp, vertical = 5.dp)
    Row(row, Arrangement.spacedBy(6.dp), Alignment.CenterVertically) {
        val kind = listOfNotNull(
            when (structure?.list) {
                WordList.BULLET -> "•"
                WordList.NUMBER -> "1."
                null -> null
            },
            structure?.heading?.takeIf { it > 0 }?.let { "H$it" },
        )
        FormatChip(kind.joinToString(" ").ifEmpty { "¶" } + " ▾", picker == 3, accent = WORD_ACCENT) { picker = if (picker == 3) 0 else 3 }
        FormatChip("B", look.bold == true, bold = true, accent = WORD_ACCENT) { editor.format(WordFormat(bold = look.bold != true)) }
        FormatChip("I", look.italic == true, italic = true, accent = WORD_ACCENT) { editor.format(WordFormat(italic = look.italic != true)) }
        FormatChip("U", look.underline == true, underline = true, accent = WORD_ACCENT) { editor.format(WordFormat(underline = look.underline != true)) }
        ColorChip(strings.textColor, swatch = look.color, active = picker == 1) { picker = if (picker == 1) 0 else 1 }
        FormatChip("A−", false) { editor.format(WordFormat(sizePt = SIZES.lastOrNull { it < (look.sizePt ?: 12f) } ?: SIZES.first())) }
        FormatChip(look.sizePt?.let { sizeLabel(it) } ?: "–", picker == 2, accent = WORD_ACCENT) { picker = if (picker == 2) 0 else 2 }
        FormatChip("A+", false) { editor.format(WordFormat(sizePt = SIZES.firstOrNull { it > (look.sizePt ?: 11f) } ?: SIZES.last())) }
        if (editor.inTable) FormatChip(strings.table + " ▾", picker == 4, accent = WORD_ACCENT) { picker = if (picker == 4) 0 else 4 }
        pickImage?.let { FormatChip("🖼 +", false) { it() } }
        FormatChip("💬 +", false) { editor.startComment() }
        val comments = remember(doc, editor.active) { editor.active?.let { commentsOf(doc, it) }.orEmpty() }
        if (comments.isNotEmpty()) FormatChip("💬 ${comments.size}", false) { editor.viewing = comments }
    }
    if (picker == 3) {
        Row(row, Arrangement.spacedBy(6.dp), Alignment.CenterVertically) {
            val list = structure?.list
            FormatChip("• " + strings.bulletList, list == WordList.BULLET, accent = WORD_ACCENT) { editor.toggleList(WordList.BULLET) }
            FormatChip("1. " + strings.numberedList, list == WordList.NUMBER, accent = WORD_ACCENT) { editor.toggleList(WordList.NUMBER) }
            if (list != null) {
                FormatChip(strings.listOutdent, false) { editor.moveListLevel(-1) }
                FormatChip(strings.listIndent, false) { editor.moveListLevel(1) }
            }
        }
        Row(row, Arrangement.spacedBy(6.dp), Alignment.CenterVertically) {
            for (level in 0..3) {
                FormatChip(if (level == 0) strings.headingNone else strings.heading(level), structure?.heading == level, accent = WORD_ACCENT) { editor.setHeading(level) }
            }
        }
    }
    if (picker == 4 && editor.inTable) {
        Row(row, Arrangement.spacedBy(6.dp), Alignment.CenterVertically) {
            FormatChip("+ " + strings.rowAbove, false) { editor.changeTable(WordTableEdit.ROW_ABOVE) }
            FormatChip("+ " + strings.rowBelow, false) { editor.changeTable(WordTableEdit.ROW_BELOW) }
            FormatChip("+ " + strings.columnLeft, false) { editor.changeTable(WordTableEdit.COLUMN_LEFT) }
            FormatChip("+ " + strings.columnRight, false) { editor.changeTable(WordTableEdit.COLUMN_RIGHT) }
        }
        Row(row, Arrangement.spacedBy(6.dp), Alignment.CenterVertically) {
            FormatChip("− " + strings.row, false) { editor.changeTable(WordTableEdit.DELETE_ROW) }
            FormatChip("− " + strings.column, false) { editor.changeTable(WordTableEdit.DELETE_COLUMN) }
            FormatChip(strings.tableDelete, false) { editor.changeTable(WordTableEdit.DELETE_TABLE) }
        }
    }
    if (picker == 1) {
        Row(row, Arrangement.spacedBy(8.dp), Alignment.CenterVertically) {
            FormatChip(strings.colorAutomatic, look.color == null, accent = WORD_ACCENT) {
                editor.format(WordFormat(color = WordFormat.CLEAR_COLOR))
                picker = 0
            }
            for (argb in TEXT_COLOR_SWATCHES) {
                val chosen = look.color == argb
                Box(
                    Modifier
                        .size(26.dp)
                        .background(Color(argb), CircleShape)
                        .border(if (chosen) 2.5.dp else 1.dp, if (chosen) WORD_ACCENT else Color(0xFFBDC1C6), CircleShape)
                        .clickable {
                            editor.format(WordFormat(color = argb))
                            picker = 0
                        },
                )
            }
        }
    }
    if (picker == 2) {
        Row(row, Arrangement.spacedBy(6.dp), Alignment.CenterVertically) {
            for (pt in SIZES) {
                FormatChip(sizeLabel(pt), look.sizePt == pt, accent = WORD_ACCENT) {
                    editor.format(WordFormat(sizePt = pt))
                    picker = 0
                }
            }
        }
    }
}

/** Ids of the comments on text of paragraph [id], in the order they are met. */
internal fun commentsOf(doc: WordDocument, id: Int): List<String> {
    val out = LinkedHashSet<Int>()
    fun visit(blocks: List<WordBlock>) {
        for (b in blocks) when (b) {
            is WordParagraph -> if (b.source == id) for (i in b.inlines) if (i is WordInline.Text) out.addAll(i.props.comments)
            is WordTable -> for (r in b.rows) for (c in r.cells) visit(c.blocks)
        }
    }
    visit(doc.blocks)
    return out.mapNotNull { doc.comments.getOrNull(it)?.id }
}

/** The card for writing a comment, or the one with the comments of the open paragraph. */
@Composable
internal fun WordCommentCards(doc: WordDocument, editor: WordEditor, modifier: Modifier = Modifier) {
    val strings = officeStrings()
    val draft = editor.draft
    if (draft != null) {
        val old = draft.comment?.let { id -> doc.comments.firstOrNull { it.id == id } }
        CommentEditorPanel(
            title = if (draft.comment == null) strings.commentAdd else strings.commentEdit,
            author = if (draft.comment == null) editor.commentAuthor else old?.author.orEmpty(),
            state = editor.draftText,
            accent = COMMENT_LINE,
            canDelete = draft.comment != null,
            onSave = { editor.saveComment() },
            onDelete = { draft.comment?.let { editor.deleteComment(it) } },
            onDismiss = { editor.cancelComment() },
            modifier = modifier,
        )
        return
    }
    val items = editor.viewing?.mapNotNull { id -> doc.comments.firstOrNull { it.id == id } }.orEmpty()
    // The last one was deleted, or undone.
    LaunchedEffect(items.isEmpty()) { if (items.isEmpty()) editor.viewing = null }
    if (items.isEmpty()) return
    CommentPanel(
        title = strings.comments(items.size, null),
        comments = items.map { CommentItem(it.author, it.date, it.text, it.resolved) },
        accent = COMMENT_LINE,
        onDismiss = { editor.viewing = null },
        modifier = modifier,
        actions = CommentActions(
            onEdit = { i -> items[i].id?.let { editor.editComment(it) } },
            onResolve = { i -> items[i].id?.let { editor.resolveComment(it, !items[i].resolved) } },
            onDelete = { i -> items[i].id?.let { editor.deleteComment(it) } },
        ),
    )
}

/** What [change] did to how text looks, then the text; a colour is followed by a sample of it. */
private fun formatsShown(change: WordChange, what: String, strings: OfficeStrings): AnnotatedString = buildAnnotatedString {
    for ((i, f) in change.formats.withIndex()) {
        val words = strings.formatDetail(f)
        append(if (i == 0) words.replaceFirstChar { it.uppercase() } else ", $words")
        f.color?.let { c -> withStyle(SpanStyle(color = Color(c))) { append(" ■") } }
    }
    if (change.text.isNotBlank() || change.isLineEnd) append(": $what")
}

/** The card with the tracked change being reviewed, and what to do with it. */
@Composable
internal fun WordChangeCard(editor: WordEditor, modifier: Modifier = Modifier) {
    val change = editor.change ?: return
    val count = editor.changes.size
    val strings = officeStrings()
    Surface(
        modifier = modifier.padding(12.dp).widthIn(max = 520.dp).fillMaxWidth(),
        shape = RoundedCornerShape(14.dp),
        color = Color.White,
        shadowElevation = 8.dp,
    ) {
        Column {
            Row(Modifier.fillMaxWidth().padding(start = 14.dp, end = 6.dp), verticalAlignment = Alignment.CenterVertically) {
                Text(strings.changePosition(editor.position() + 1, count), fontSize = 13.sp, fontWeight = FontWeight.SemiBold, color = Color(0xFF202020))
                Spacer(Modifier.weight(1f))
                if (count > 1) {
                    TextButton(onClick = { editor.stepReview(-1) }) { Text(strings.changePrevious, fontSize = 13.sp, color = WORD_ACCENT) }
                    TextButton(onClick = { editor.stepReview(1) }) { Text(strings.changeNext, fontSize = 13.sp, color = WORD_ACCENT) }
                }
                TextButton(onClick = { editor.stopReview() }) { Text(strings.close, fontSize = 13.sp, color = Color(0xFF555555)) }
            }
            HorizontalDivider(color = Color(0xFFEEEEEE))
            Column(Modifier.padding(horizontal = 14.dp, vertical = 10.dp), verticalArrangement = Arrangement.spacedBy(4.dp)) {
                Text(
                    listOfNotNull(change.author.ifBlank { strings.anonymous }, formatCommentDate(change.date, strings)).joinToString(" · "),
                    fontSize = 12.sp,
                    color = Color(0xFF757575),
                    maxLines = 1,
                    overflow = TextOverflow.Ellipsis,
                )
                val quoted = "“${change.text.replace(OBJECT, '▣')}”"
                val part = change.tablePart?.let { strings.changeTablePart(it, change.count) }
                val what = if (change.isLineEnd) strings.changeParagraphMark else if (part == null) quoted else if (change.text.isBlank()) part else "$part $quoted"
                Text(
                    when (change.kind) {
                        ChangeKind.INSERTED -> AnnotatedString(strings.changeAdded(what))
                        ChangeKind.DELETED -> AnnotatedString(strings.changeDeleted(what))
                        ChangeKind.FORMATTED -> formatsShown(change, what, strings)
                    },
                    fontSize = 14.sp,
                    lineHeight = 20.sp,
                    color = changeColor(change.kind),
                    maxLines = 4,
                    overflow = TextOverflow.Ellipsis,
                )
            }
            Row(Modifier.fillMaxWidth().padding(horizontal = 6.dp), verticalAlignment = Alignment.CenterVertically) {
                TextButton(onClick = { editor.resolve(accept = true) }) {
                    Text(strings.changeAccept, fontSize = 14.sp, fontWeight = FontWeight.Bold, color = Color(0xFF137333))
                }
                TextButton(onClick = { editor.resolve(accept = false) }) {
                    Text(strings.changeReject, fontSize = 14.sp, fontWeight = FontWeight.Bold, color = Color(0xFFC5221F))
                }
            }
            if (count > 1) {
                HorizontalDivider(color = Color(0xFFEEEEEE))
                Row(Modifier.fillMaxWidth().padding(horizontal = 6.dp), verticalAlignment = Alignment.CenterVertically) {
                    TextButton(onClick = { editor.resolve(accept = true, all = true) }) { Text(strings.changeAcceptAll, fontSize = 13.sp, color = Color(0xFF555555)) }
                    TextButton(onClick = { editor.resolve(accept = false, all = true) }) { Text(strings.changeRejectAll, fontSize = 13.sp, color = Color(0xFF555555)) }
                }
            }
        }
    }
}

@Composable
private fun BarAction(label: String, color: Color, onClick: () -> Unit) {
    Text(
        label,
        fontSize = 13.sp,
        fontWeight = FontWeight.Medium,
        color = color,
        maxLines = 1,
        modifier = Modifier.clickable(onClick = onClick).padding(horizontal = 6.dp, vertical = 6.dp),
    )
}

@Composable
private fun ModeChip(label: String, chosen: Boolean, onClick: () -> Unit) {
    Text(
        label,
        fontSize = 13.sp,
        fontWeight = FontWeight.Medium,
        color = if (chosen) Color.White else WORD_ACCENT,
        modifier = Modifier
            .background(if (chosen) WORD_ACCENT else Color.White, RoundedCornerShape(14.dp))
            .border(1.dp, WORD_ACCENT, RoundedCornerShape(14.dp))
            .clickable(onClick = onClick)
            .padding(horizontal = 14.dp, vertical = 6.dp),
    )
}

@Composable
internal fun WordNotice(editor: WordEditor, modifier: Modifier = Modifier) {
    val msg = editor.notice ?: return
    Box(modifier.padding(12.dp)) {
        Text(
            msg,
            color = Color.White,
            fontSize = 13.sp,
            modifier = Modifier
                .background(Color(0xE0303030), RoundedCornerShape(8.dp))
                .padding(horizontal = 12.dp, vertical = 8.dp),
        )
    }
}

// ------------------------------------------------------------------ paragraphs on pages

/** The box of [op]'s lines on its page, in points. */
private fun boxOf(op: TextOp) = op.onPage(flatBox(op))

/** The same before the text is turned. */
private fun flatBox(op: TextOp) = Rect(op.x, op.y + op.clipTop, op.x + op.layout.size.width / U, op.y + op.clipBottom)

/** The text at ([x], [y]), in points on [page], or the nearest within [slop] (between two paragraphs). */
internal fun textAt(page: Page, x: Float, y: Float, slop: Float): TextOp? {
    var best: TextOp? = null
    var bestD = slop * 2
    for (op in page.ops) {
        if (op !is TextOp) continue
        val b = flatBox(op)
        val p = op.local(Offset(x, y))
        if (p.x < b.left - slop || p.x > b.right + slop) continue
        // WordArt may be all over the page, as a watermark is, and leaves what is near other text to that.
        val d = maxOf(b.top - p.y, p.y - b.bottom, 0f) + if (op.stretch != null) slop else 0f
        // Of texts one over the other, the one on top.
        if (d < bestD || d == 0f && p.x in b.left..b.right) {
            best = op
            bestD = d
        }
    }
    return best
}

/** For a tap at height [y] in the space under all text that can be edited on [page]: the last of that text. */
internal fun lastTextAbove(page: Page, y: Float): TextOp? =
    page.ops.filter { it is TextOp && it.source != null }.maxByOrNull { boxOf(it as TextOp).bottom }
        ?.let { it as TextOp }?.takeIf { boxOf(it).bottom < y }

/** The box of paragraph [id] on [page], if it is there. */
internal fun paragraphBox(page: Page, id: Int): Rect? =
    page.ops.filter { it is TextOp && it.source == id }.map { boxOf(it as TextOp) }
        .reduceOrNull { a, b -> Rect(minOf(a.left, b.left), minOf(a.top, b.top), maxOf(a.right, b.right), maxOf(a.bottom, b.bottom)) }

/** The page and the height (points from the page top) where paragraph [id] starts. */
internal fun paragraphAt(pages: List<Page>, id: Int): Pair<Int, Float>? {
    pages.forEachIndexed { i, page -> paragraphBox(page, id)?.let { return i to it.top } }
    return null
}
