package com.officeviewer.ui.slide

import androidx.compose.foundation.background
import androidx.compose.foundation.relocation.BringIntoViewRequester
import androidx.compose.foundation.relocation.bringIntoViewRequester
import androidx.compose.foundation.border
import androidx.compose.foundation.layout.Column
import androidx.compose.foundation.layout.Row
import androidx.compose.foundation.layout.Spacer
import androidx.compose.ui.Alignment
import androidx.compose.foundation.layout.fillMaxWidth
import androidx.compose.foundation.layout.padding
import androidx.compose.foundation.text.selection.SelectionContainer
import androidx.compose.material3.Text
import androidx.compose.runtime.Composable
import androidx.compose.runtime.key
import androidx.compose.foundation.gestures.awaitEachGesture
import androidx.compose.foundation.gestures.awaitFirstDown
import androidx.compose.ui.input.pointer.PointerEventPass
import androidx.compose.ui.input.pointer.pointerInput
import androidx.compose.runtime.LaunchedEffect
import androidx.compose.runtime.getValue
import androidx.compose.runtime.remember
import androidx.compose.runtime.rememberUpdatedState
import androidx.compose.ui.Modifier
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.graphics.luminance
import androidx.compose.ui.text.AnnotatedString
import androidx.compose.ui.text.LinkAnnotation
import androidx.compose.ui.text.SpanStyle
import androidx.compose.ui.text.TextLinkStyles
import androidx.compose.ui.text.buildAnnotatedString
import androidx.compose.ui.text.font.FontStyle
import androidx.compose.ui.text.font.FontWeight
import androidx.compose.ui.text.style.TextDecoration
import androidx.compose.ui.text.withLink
import androidx.compose.ui.unit.dp
import androidx.compose.ui.unit.sp
import com.officeviewer.model.LinkTarget
import com.officeviewer.model.TextBody
import com.officeviewer.model.TextParagraph
import com.officeviewer.model.TextRun
import com.officeviewer.ui.officeStrings

/**
 * The speaker's notes under a slide, as plain reading text: bold, italic, underline, colors and
 * bullets are kept, sizes and fonts are not. [marks] are find matches in [notes].
 */
@Composable
internal fun SlideNotes(
    notes: TextBody,
    marks: List<Mark>,
    onLink: (LinkTarget) -> Unit,
    reveal: Any?,
    resetKey: Int,
    onTouch: () -> Unit,
    modifier: Modifier = Modifier,
    /** In edit mode: opens the notes editor. */
    onEdit: (() -> Unit)? = null,
) {
    val touch by rememberUpdatedState(onTouch)
    // The match last brought into view, kept when [resetKey] makes the paragraphs again.
    val revealed = remember { arrayOfNulls<Any>(1) }
    Column(
        modifier
            .pointerInput(Unit) {
                awaitEachGesture {
                    // Not when a selection handle on the slide above took the touch.
                    val down = awaitFirstDown(requireUnconsumed = false, pass = PointerEventPass.Initial)
                    if (!down.isConsumed) touch()
                }
            }
            .fillMaxWidth()
            .background(Color.White)
            .border(1.dp, Color(0xFFD0D0D0))
            .padding(horizontal = 12.dp, vertical = 8.dp),
    ) {
        Row(Modifier.fillMaxWidth(), verticalAlignment = Alignment.CenterVertically) {
            Text(officeStrings().notes, fontSize = 12.sp, fontWeight = FontWeight.Medium, color = Color(0xFF707070))
            Spacer(Modifier.weight(1f))
            if (onEdit != null) EditChip("✎ " + officeStrings().notesEdit, onEdit)
        }
        val link by rememberUpdatedState(onLink)
        // A new [resetKey] clears the selection: one selection at a time in the whole presentation.
        key(resetKey) {
            SelectionContainer {
                Column {
                    notes.paragraphs.forEachIndexed { i, p ->
                        val own = marks.filter { it.para == i }
                        // The text is kept while it does not change: a new one would clear the selection
                        // each time the view is drawn again, as it is at every touch.
                        val markKey = own.map { Triple(it.range.first, it.range.last, it.current) }
                        val text = remember(p, markKey) { notesText(p, own) { link(it) } }
                        val requester = remember { BringIntoViewRequester() }
                        // [reveal] changes each time find moves to a match in the notes.
                        LaunchedEffect(reveal) {
                            if (reveal != null && reveal !== revealed[0] && own.any { it.current }) {
                                revealed[0] = reveal
                                requester.bringIntoView()
                            }
                        }
                        Text(
                            text,
                            fontSize = 14.sp,
                            lineHeight = 20.sp,
                            color = Color(0xFF202020),
                            modifier = Modifier
                                .bringIntoViewRequester(requester)
                                .padding(start = indentDp(p).dp, top = if (i == 0) 4.dp else 2.dp),
                        )
                    }
                }
            }
        }
    }
}

/** Indent of a paragraph, from its outline level's left margin, kept small for a phone screen. */
private fun indentDp(p: TextParagraph): Float = (p.marginLeftEmu / EMU_PT * 0.5f).coerceIn(0f, 64f)

/**
 * The paragraph's text, laid out as [paragraphText] (which find searches) after its bullet. Symbol-font
 * bullets show as a plain dot; numbers such as "1." are kept.
 */
private fun notesText(p: TextParagraph, marks: List<Mark>, onLink: (LinkTarget) -> Unit): AnnotatedString = buildAnnotatedString {
    p.bullet?.let { b ->
        val label = if (b.text.any { it.isLetterOrDigit() }) b.text else "•"
        append("$label ")
    }
    val start = length
    for (r in p.runs) {
        val text = r.text.replace('\t', ' ')
        val link = r.link
        if (link != null) {
            withLink(LinkAnnotation.Clickable("link", TextLinkStyles(style(r))) { onLink(link) }) { append(text) }
        } else {
            pushStyle(style(r))
            append(text)
            pop()
        }
    }
    for (m in marks) {
        val from = (start + m.range.first).coerceIn(start, length)
        val to = (start + m.range.last + 1).coerceIn(from, length)
        addStyle(SpanStyle(background = if (m.current) CURRENT_MARK else MARK), from, to)
    }
}

private fun style(r: TextRun): SpanStyle {
    val color = Color(r.color)
    val decorations = listOfNotNull(
        if (r.underline) TextDecoration.Underline else null,
        if (r.strike) TextDecoration.LineThrough else null,
    )
    return SpanStyle(
        // Text meant for a dark slide would vanish on the white notes page.
        color = if (color.luminance() > 0.8f) Color.Unspecified else color,
        fontWeight = if (r.bold) FontWeight.Bold else null,
        fontStyle = if (r.italic) FontStyle.Italic else null,
        textDecoration = if (decorations.isEmpty()) null else TextDecoration.combine(decorations),
        background = r.highlight?.let { Color(it) } ?: Color.Unspecified,
    )
}
