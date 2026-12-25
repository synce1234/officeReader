package com.officeviewer.ui

import androidx.compose.foundation.BorderStroke
import androidx.compose.foundation.background
import androidx.compose.foundation.clickable
import androidx.compose.foundation.layout.Arrangement
import androidx.compose.foundation.layout.Box
import androidx.compose.foundation.layout.Column
import androidx.compose.foundation.layout.Row
import androidx.compose.foundation.layout.fillMaxWidth
import androidx.compose.foundation.layout.height
import androidx.compose.foundation.layout.heightIn
import androidx.compose.foundation.layout.padding
import androidx.compose.foundation.layout.width
import androidx.compose.foundation.layout.widthIn
import androidx.compose.foundation.border
import androidx.compose.foundation.layout.Spacer
import androidx.compose.foundation.rememberScrollState
import androidx.compose.foundation.text.BasicTextField
import androidx.compose.foundation.text.input.TextFieldLineLimits
import androidx.compose.foundation.text.input.TextFieldState
import androidx.compose.foundation.shape.RoundedCornerShape
import androidx.compose.foundation.text.selection.SelectionContainer
import androidx.compose.foundation.verticalScroll
import androidx.compose.material3.HorizontalDivider
import androidx.compose.material3.Surface
import androidx.compose.material3.Text
import androidx.compose.material3.TextButton
import androidx.compose.runtime.Composable
import androidx.compose.runtime.LaunchedEffect
import androidx.compose.runtime.remember
import androidx.compose.ui.Alignment
import androidx.compose.ui.Modifier
import androidx.compose.ui.focus.FocusRequester
import androidx.compose.ui.focus.focusRequester
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.graphics.SolidColor
import androidx.compose.ui.text.TextStyle
import androidx.compose.ui.text.font.FontWeight
import androidx.compose.ui.text.style.TextOverflow
import androidx.compose.ui.unit.dp
import androidx.compose.ui.unit.sp

/** One comment shown in [CommentPanel]. */
internal data class CommentItem(val author: String, val date: String?, val text: String, val resolved: Boolean = false)

/** What can be done with a comment shown in [CommentPanel], by its index. */
internal class CommentActions(val onEdit: (Int) -> Unit, val onResolve: (Int) -> Unit, val onDelete: (Int) -> Unit)

/** Floating card showing one or more comments for the tapped text or cell. */
@Composable
internal fun CommentPanel(
    title: String,
    comments: List<CommentItem>,
    accent: Color,
    onDismiss: () -> Unit,
    modifier: Modifier = Modifier,
    actions: CommentActions? = null,
) {
    val strings = officeStrings()
    Surface(
        modifier = modifier
            .padding(12.dp)
            .widthIn(max = 520.dp)
            .fillMaxWidth(),
        shape = RoundedCornerShape(14.dp),
        color = Color.White,
        shadowElevation = 8.dp,
        border = BorderStroke(1.dp, Color(0xFFE0E0E0)),
    ) {
        Column {
            Row(
                Modifier
                    .fillMaxWidth()
                    .padding(start = 14.dp, end = 6.dp, top = 4.dp, bottom = 4.dp),
                verticalAlignment = Alignment.CenterVertically,
            ) {
                Box(
                    Modifier
                        .width(4.dp)
                        .height(16.dp)
                        .background(accent, RoundedCornerShape(2.dp)),
                )
                Text(
                    text = title,
                    fontSize = 13.sp,
                    fontWeight = FontWeight.SemiBold,
                    color = Color(0xFF202020),
                    maxLines = 1,
                    overflow = TextOverflow.Ellipsis,
                    modifier = Modifier
                        .weight(1f)
                        .padding(start = 8.dp),
                )
                TextButton(onClick = onDismiss) {
                    Text(strings.close, fontSize = 13.sp, color = Color(0xFF555555))
                }
            }
            HorizontalDivider(color = Color(0xFFEEEEEE))
            SelectionContainer {
                Column(
                    Modifier
                        .fillMaxWidth()
                        .heightIn(max = 220.dp)
                        .verticalScroll(rememberScrollState())
                        .padding(horizontal = 14.dp, vertical = 10.dp),
                    verticalArrangement = Arrangement.spacedBy(10.dp),
                ) {
                    comments.forEachIndexed { i, item ->
                        if (i > 0) HorizontalDivider(color = Color(0xFFF0F0F0))
                        Column(verticalArrangement = Arrangement.spacedBy(4.dp)) {
                            Row(
                                Modifier.fillMaxWidth(),
                                horizontalArrangement = Arrangement.SpaceBetween,
                                verticalAlignment = Alignment.CenterVertically,
                            ) {
                                Text(
                                    text = item.author.ifBlank { strings.anonymous },
                                    fontSize = 13.sp,
                                    fontWeight = FontWeight.SemiBold,
                                    color = Color(0xFF202020),
                                    maxLines = 1,
                                    overflow = TextOverflow.Ellipsis,
                                    modifier = Modifier.weight(1f, fill = false),
                                )
                                formatCommentDate(item.date, strings)?.let { d ->
                                    Text(
                                        text = d,
                                        fontSize = 11.sp,
                                        color = Color(0xFF757575),
                                        modifier = Modifier.padding(start = 8.dp),
                                    )
                                }
                            }
                            if (item.resolved) {
                                Text(
                                    text = "✓ " + strings.commentResolved,
                                    fontSize = 11.sp,
                                    fontWeight = FontWeight.Medium,
                                    color = Color(0xFF137333),
                                    modifier = Modifier
                                        .background(Color(0xFFE6F4EA), RoundedCornerShape(4.dp))
                                        .padding(horizontal = 6.dp, vertical = 2.dp),
                                )
                            }
                            if (item.text.isNotEmpty()) {
                                Text(
                                    text = item.text,
                                    fontSize = 14.sp,
                                    lineHeight = 20.sp,
                                    color = if (item.resolved) Color(0xFF757575) else Color(0xFF333333),
                                )
                            }
                            if (actions != null) {
                                Row(horizontalArrangement = Arrangement.spacedBy(16.dp)) {
                                    CommentAction(strings.edit, Color(0xFF185ABD)) { actions.onEdit(i) }
                                    CommentAction(if (item.resolved) strings.commentReopen else strings.commentResolve, Color(0xFF137333)) { actions.onResolve(i) }
                                    CommentAction(strings.delete, Color(0xFFC5221F)) { actions.onDelete(i) }
                                }
                            }
                        }
                    }
                }
            }
        }
    }
}

@Composable
private fun CommentAction(label: String, color: Color, onClick: () -> Unit) {
    Text(
        text = label,
        fontSize = 13.sp,
        fontWeight = FontWeight.Medium,
        color = color,
        modifier = Modifier.clickable(onClick = onClick).padding(vertical = 6.dp),
    )
}

/** Card for writing, changing or deleting the comment on one cell; a blank comment is deleted on save. */
@Composable
internal fun CommentEditorPanel(
    title: String,
    /** Shown above the field ([OfficeStrings.anonymous] when blank); null shows no author line. */
    author: String?,
    state: TextFieldState,
    accent: Color,
    canDelete: Boolean,
    onSave: () -> Unit,
    onDelete: () -> Unit,
    onDismiss: () -> Unit,
    modifier: Modifier = Modifier,
    placeholder: String = officeStrings().commentHint,
    deleteLabel: String = officeStrings().commentDelete,
    maxLines: Int = 6,
) {
    val strings = officeStrings()
    val focus = remember { FocusRequester() }
    LaunchedEffect(Unit) { runCatching { focus.requestFocus() } }
    Surface(
        modifier = modifier
            .padding(12.dp)
            .widthIn(max = 520.dp)
            .fillMaxWidth(),
        shape = RoundedCornerShape(14.dp),
        color = Color.White,
        shadowElevation = 8.dp,
        border = BorderStroke(1.dp, Color(0xFFE0E0E0)),
    ) {
        Column {
            Row(
                Modifier
                    .fillMaxWidth()
                    .padding(start = 14.dp, end = 6.dp, top = 4.dp, bottom = 4.dp),
                verticalAlignment = Alignment.CenterVertically,
            ) {
                Box(
                    Modifier
                        .width(4.dp)
                        .height(16.dp)
                        .background(accent, RoundedCornerShape(2.dp)),
                )
                Text(
                    text = title,
                    fontSize = 13.sp,
                    fontWeight = FontWeight.SemiBold,
                    color = Color(0xFF202020),
                    maxLines = 1,
                    overflow = TextOverflow.Ellipsis,
                    modifier = Modifier
                        .weight(1f)
                        .padding(start = 8.dp),
                )
                TextButton(onClick = onDismiss) {
                    Text(strings.cancel, fontSize = 13.sp, color = Color(0xFF555555))
                }
            }
            HorizontalDivider(color = Color(0xFFEEEEEE))
            Column(
                Modifier.padding(horizontal = 14.dp, vertical = 10.dp),
                verticalArrangement = Arrangement.spacedBy(8.dp),
            ) {
                if (author != null) {
                    Text(
                        text = author.ifBlank { strings.anonymous },
                        fontSize = 13.sp,
                        fontWeight = FontWeight.SemiBold,
                        color = Color(0xFF202020),
                        maxLines = 1,
                        overflow = TextOverflow.Ellipsis,
                    )
                }
                Box(
                    Modifier
                        .fillMaxWidth()
                        .border(1.dp, Color(0xFFCED4DA), RoundedCornerShape(8.dp))
                        .padding(horizontal = 10.dp, vertical = 8.dp),
                ) {
                    if (state.text.isEmpty()) {
                        Text(placeholder, color = Color(0xFF9AA0A6), fontSize = 14.sp)
                    }
                    BasicTextField(
                        state = state,
                        textStyle = TextStyle(color = Color(0xFF333333), fontSize = 14.sp, lineHeight = 20.sp),
                        lineLimits = TextFieldLineLimits.MultiLine(minHeightInLines = 3, maxHeightInLines = maxLines),
                        cursorBrush = SolidColor(accent),
                        modifier = Modifier
                            .fillMaxWidth()
                            .focusRequester(focus),
                    )
                }
                Row(Modifier.fillMaxWidth(), verticalAlignment = Alignment.CenterVertically) {
                    if (canDelete) {
                        TextButton(onClick = onDelete) {
                            Text(deleteLabel, fontSize = 13.sp, color = Color(0xFFC5221F))
                        }
                    }
                    Spacer(Modifier.weight(1f))
                    TextButton(onClick = onSave) {
                        Text(strings.save, fontSize = 14.sp, fontWeight = FontWeight.Bold, color = Color(0xFF107C41))
                    }
                }
            }
        }
    }
}

/** Writes an ISO-8601 date ("2026-12-18T09:30:00Z", or without a time) as [strings] has it; null if it is not one. */
internal fun formatCommentDate(iso: String?, strings: OfficeStrings): String? {
    val s = iso?.trim()?.takeIf { it.length >= 10 } ?: return null
    val y = s.substring(0, 4)
    val m = s.substring(5, 7)
    val d = s.substring(8, 10)
    if (s[4] != '-' || s[7] != '-' || !y.all(Char::isDigit) || !m.all(Char::isDigit) || !d.all(Char::isDigit)) return null
    val time = if (s.length >= 16 && (s[10] == 'T' || s[10] == ' ') && s[13] == ':') {
        val hh = s.substring(11, 13)
        val mm = s.substring(14, 16)
        if (hh.all(Char::isDigit) && mm.all(Char::isDigit)) "$hh:$mm" else null
    } else {
        null
    }
    if (m.toInt() !in 1..12) return null
    return strings.date(y.toInt(), m.toInt(), d.toInt(), time)
}
