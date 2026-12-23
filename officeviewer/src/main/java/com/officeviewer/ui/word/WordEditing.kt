package com.officeviewer.ui.word

import androidx.compose.foundation.background
import androidx.compose.foundation.border
import androidx.compose.foundation.clickable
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
import androidx.compose.ui.geometry.Rect
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.graphics.SolidColor
import androidx.compose.ui.text.TextRange
import androidx.compose.ui.text.TextStyle
import androidx.compose.ui.text.font.FontWeight
import androidx.compose.ui.unit.dp
import androidx.compose.ui.unit.sp
import com.officeviewer.internal.docx.DocxTextPatcher.OBJECT
import com.officeviewer.internal.edit.WordEdit
import com.officeviewer.ui.OfficeEditState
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

    /** Something to tell the user, shown for a moment. */
    var notice by mutableStateOf<String?>(null)

    /**
     * [GUARD] and the paragraph's text. A keyboard says nothing when Backspace is pressed with no text
     * before the caret; with the guard there it deletes the guard, which [onChange] sees.
     */
    val field = TextFieldState()

    /** The active paragraph's text in the document, and all of [field] as last seen. */
    private var base = ""
    private var seen = ""

    private fun typed(): String = field.text.toString().removePrefix(GUARD)

    /** Opens paragraph [id] with the caret at [caret] (the end when null). */
    fun open(id: Int?, caret: Int? = null): Boolean {
        flush()
        val t = id?.let { edit.paragraphText(it) }
        if (t == null) {
            notice = LOCKED
            return false
        }
        active = id
        load(t, caret ?: t.length)
        return true
    }

    /** Opens paragraph [id] with the caret where [shown], its text as laid out, was tapped at [offset]. */
    fun openAt(id: Int?, shown: String, offset: Int) {
        if (id != null && id == active) flush()
        open(id, id?.let { edit.paragraphText(it) }?.let { caretIn(it, shown, offset) })
    }

    fun close() {
        flush()
        active = null
    }

    fun delete() {
        flush()
        val id = active ?: return
        val done = edit.deleteParagraph(id)
        if (done == null) notice = "Không xoá được đoạn này." else moveTo(done)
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
            notice = "Ảnh, chú thích và trường tự động (▣) được giữ lại, không xoá khi sửa chữ."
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
        val done = edit.mergeWithPrevious(id)
        if (done == null) notice = "Không gộp được với phần phía trước (bảng, mục lục, ngắt section hoặc đầu tài liệu)." else moveTo(done)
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
        }
    }

    companion object {
        private const val GUARD = "\u200B"
        private const val COMMIT_DELAY = 700L
        const val LOCKED = "Phần này chưa sửa được (đầu/chân trang, chú thích, khung chữ, mục lục hoặc vùng bị khoá)."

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
            return null
        }

        private const val MAX_LABEL = 12
    }
}

/** The editor for [edit], kept in step with the document and with saving. */
@Composable
internal fun rememberWordEditor(edit: OfficeEditState): WordEditor {
    val session = edit.wordSession
    val editor = remember(edit, session) { WordEditor(edit) }
    LaunchedEffect(editor, edit.enabled) {
        if (edit.enabled) {
            editor.notice = "Chạm vào đoạn văn để sửa."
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

/** What is not text shows as a box in the field. */
private val SHOW_OBJECTS = OutputTransformation {
    for (i in 0 until length) if (charAt(i) == OBJECT) replace(i, i + 1, "▣")
}

/** The field of [editor]; it takes the focus when shown and for each paragraph opened. */
@Composable
internal fun WordTextField(editor: WordEditor, style: TextStyle, lineLimits: TextFieldLineLimits, modifier: Modifier = Modifier) {
    val focus = remember { FocusRequester() }
    LaunchedEffect(editor.active) { runCatching { focus.requestFocus() } }
    BasicTextField(
        state = editor.field,
        textStyle = style,
        lineLimits = lineLimits,
        cursorBrush = SolidColor(WORD_ACCENT),
        outputTransformation = if (OBJECT in editor.field.text) SHOW_OBJECTS else null,
        modifier = modifier.fillMaxWidth().focusRequester(focus),
    )
}

/** Over the pages: the paragraph being edited, at a size that is easy to read and type at. */
@Composable
internal fun WordEditorPanel(editor: WordEditor, modifier: Modifier = Modifier) {
    if (editor.active == null) return
    Surface(
        modifier = modifier.padding(12.dp).widthIn(max = 640.dp).fillMaxWidth(),
        shape = RoundedCornerShape(14.dp),
        color = Color.White,
        shadowElevation = 8.dp,
    ) {
        Column {
            Row(Modifier.fillMaxWidth().padding(start = 14.dp, end = 6.dp), verticalAlignment = Alignment.CenterVertically) {
                Text("Sửa đoạn", fontSize = 13.sp, fontWeight = FontWeight.SemiBold, color = Color(0xFF202020))
                Spacer(Modifier.weight(1f))
                TextButton(onClick = { editor.delete() }) { Text("Xoá đoạn", fontSize = 13.sp, color = Color(0xFFC5221F)) }
                TextButton(onClick = { editor.close() }) {
                    Text("Đóng", fontSize = 13.sp, fontWeight = FontWeight.Bold, color = WORD_ACCENT)
                }
            }
            HorizontalDivider(color = Color(0xFFEEEEEE))
            WordTextField(
                editor,
                TextStyle(color = Color(0xFF202020), fontSize = 16.sp, lineHeight = 23.sp),
                TextFieldLineLimits.MultiLine(minHeightInLines = 2, maxHeightInLines = 7),
                Modifier.padding(horizontal = 14.dp, vertical = 10.dp),
            )
        }
    }
}

/** Above the document while editing: pages, or one flow of text, and there what to do with the open paragraph. */
@Composable
internal fun WordModeBar(editor: WordEditor) {
    Row(
        Modifier.fillMaxWidth().background(Color.White).padding(horizontal = 12.dp, vertical = 6.dp),
        horizontalArrangement = Arrangement.spacedBy(8.dp),
    ) {
        ModeChip("Trang in", !editor.flow) { editor.flow = false }
        ModeChip("Soạn thảo", editor.flow) { editor.flow = true }
        if (editor.flow && editor.active != null) {
            Spacer(Modifier.weight(1f))
            BarAction("Xoá đoạn", Color(0xFFC5221F)) { editor.delete() }
            BarAction("Đóng", WORD_ACCENT) { editor.close() }
        }
    }
    HorizontalDivider(color = Color(0xFFE0E0E0))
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
private fun boxOf(op: TextOp) = Rect(op.x, op.y + op.clipTop, op.x + op.layout.size.width / U, op.y + op.clipBottom)

/** The text at ([x], [y]), in points on [page], or the nearest within [slop] (between two paragraphs). */
internal fun textAt(page: Page, x: Float, y: Float, slop: Float): TextOp? {
    var best: TextOp? = null
    var bestD = slop * 2
    for (op in page.ops) {
        if (op !is TextOp) continue
        val b = boxOf(op)
        if (x < b.left - slop || x > b.right + slop) continue
        val d = maxOf(b.top - y, y - b.bottom, 0f)
        if (d < bestD) {
            best = op
            bestD = d
        }
    }
    return best
}

/** The box of paragraph [id] on [page], if it is there. */
internal fun paragraphBox(page: Page, id: Int): Rect? =
    page.ops.filter { it is TextOp && it.source == id }.map { boxOf(it as TextOp) }
        .reduceOrNull { a, b -> Rect(minOf(a.left, b.left), minOf(a.top, b.top), maxOf(a.right, b.right), maxOf(a.bottom, b.bottom)) }

/** The page and the height (points from the page top) where paragraph [id] starts. */
internal fun paragraphAt(pages: List<Page>, id: Int): Pair<Int, Float>? {
    pages.forEachIndexed { i, page -> paragraphBox(page, id)?.let { return i to it.top } }
    return null
}
