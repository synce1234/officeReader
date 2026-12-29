package com.officeviewer.ui.word

import androidx.compose.foundation.Canvas
import androidx.compose.foundation.background
import androidx.compose.foundation.border
import androidx.compose.foundation.gestures.detectTapGestures
import androidx.compose.foundation.layout.Box
import androidx.compose.foundation.layout.Column
import androidx.compose.foundation.layout.IntrinsicSize
import androidx.compose.foundation.layout.PaddingValues
import androidx.compose.foundation.layout.Row
import androidx.compose.foundation.layout.aspectRatio
import androidx.compose.foundation.layout.fillMaxHeight
import androidx.compose.foundation.layout.fillMaxSize
import androidx.compose.foundation.layout.fillMaxWidth
import androidx.compose.foundation.layout.height
import androidx.compose.foundation.layout.imePadding
import androidx.compose.foundation.layout.padding
import androidx.compose.foundation.layout.widthIn
import androidx.compose.foundation.lazy.LazyColumn
import androidx.compose.foundation.lazy.itemsIndexed
import androidx.compose.foundation.lazy.rememberLazyListState
import androidx.compose.foundation.text.input.TextFieldLineLimits
import androidx.compose.material3.Text
import androidx.compose.runtime.Composable
import androidx.compose.runtime.LaunchedEffect
import androidx.compose.runtime.getValue
import androidx.compose.runtime.remember
import androidx.compose.runtime.rememberUpdatedState
import androidx.compose.ui.Alignment
import androidx.compose.ui.Modifier
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.input.pointer.pointerInput
import androidx.compose.ui.layout.ContentScale
import androidx.compose.ui.text.AnnotatedString
import androidx.compose.ui.text.TextLayoutResult
import androidx.compose.ui.text.TextStyle
import androidx.compose.ui.text.style.TextAlign
import androidx.compose.ui.text.withStyle
import androidx.compose.ui.unit.dp
import androidx.compose.ui.unit.sp
import com.officeviewer.model.FieldType
import com.officeviewer.model.HAlign
import com.officeviewer.model.ImageData
import com.officeviewer.model.PictureElement
import com.officeviewer.model.PictureLook
import com.officeviewer.model.RunProps
import com.officeviewer.model.VMerge
import com.officeviewer.model.WordBlock
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordDrawing
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.WordTable
import com.officeviewer.model.drawings
import com.officeviewer.model.withTextBoxes
import com.officeviewer.ui.OfficeStrings
import com.officeviewer.ui.officeStrings
import com.officeviewer.ui.drawPicture
import com.officeviewer.ui.rememberImages

/** A point of the page as sp on the phone: 11pt body text reads like the system's own. */
private const val SP_PER_PT = 1.4f

private const val EMU_PT = 12700f

/** Behind text with comments. */
internal val COMMENTED = Color(0x38FFB300)

/** Behind the tracked change being reviewed. */
internal val REVIEWED = Color(0x40185ABD)

/** Large titles would fill a phone's screen. */
private const val MAX_PT = 24f

/**
 * The document as one flow of text the width of the screen, with no pages: a tapped paragraph turns
 * into a text field in its place. Tables keep their grid; pictures show under their paragraph.
 */
@Composable
internal fun WordFlowEditor(doc: WordDocument, editor: WordEditor, modifier: Modifier = Modifier) {
    val blocks = remember(doc) { doc.blocks.withTextBoxes() }
    val keys = remember(blocks) { flowKeys(blocks) }
    val state = rememberLazyListState()
    val active = editor.active ?: editor.change?.paragraph
    // Composed only when on screen, the field must be brought there before it can take the focus.
    LaunchedEffect(active) {
        val index = active?.let { id -> blocks.indexOfFirst { holds(it, id) } }?.takeIf { it >= 0 } ?: return@LaunchedEffect
        val info = state.layoutInfo
        val item = info.visibleItemsInfo.firstOrNull { it.index == index }
        if (item == null || item.offset < 0 || item.offset > info.viewportEndOffset - info.viewportSize.height / 8) {
            state.scrollToItem(index, -info.viewportSize.height / 3)
        }
    }
    Box(modifier.background(Color.White)) {
        LazyColumn(
            Modifier.fillMaxSize().imePadding(),
            state = state,
            contentPadding = PaddingValues(horizontal = 18.dp, vertical = 14.dp),
            horizontalAlignment = Alignment.CenterHorizontally,
        ) {
            itemsIndexed(blocks, key = { i, _ -> keys[i] }) { _, block ->
                Box(Modifier.widthIn(max = 720.dp).fillMaxWidth()) { FlowBlock(block, editor) }
            }
        }
        WordCommentCards(doc, editor, Modifier.align(Alignment.BottomCenter).imePadding())
        WordChangeCard(editor, Modifier.align(Alignment.BottomCenter))
        WordNotice(editor, Modifier.align(Alignment.TopCenter))
    }
}

/** A key for each block that stays the same as others change; a paragraph split by page breaks has several blocks. */
private fun flowKeys(blocks: List<WordBlock>): List<String> {
    val times = HashMap<String, Int>()
    return blocks.map { b ->
        val name = (b as? WordParagraph)?.source?.let { "p$it" } ?: firstSource(b)?.let { "t$it" } ?: "x"
        val n = times.merge(name, 1, Int::plus)
        "$name-$n"
    }
}

private fun firstSource(b: WordBlock): Int? = when (b) {
    is WordParagraph -> b.source
    is WordTable -> b.rows.firstNotNullOfOrNull { r -> r.cells.firstNotNullOfOrNull { c -> c.blocks.firstNotNullOfOrNull { firstSource(it) } } }
}

private fun holds(b: WordBlock, id: Int): Boolean = when (b) {
    is WordParagraph -> b.source == id
    is WordTable -> b.rows.any { r -> r.cells.any { c -> c.blocks.withTextBoxes().any { holds(it, id) } } }
}

@Composable
private fun FlowBlock(block: WordBlock, editor: WordEditor) {
    when (block) {
        is WordParagraph -> FlowParagraph(block, editor)
        is WordTable -> FlowTable(block, editor)
    }
}

@Composable
private fun FlowTable(table: WordTable, editor: WordEditor) {
    val grid = table.gridColumnsPt
    Column(Modifier.fillMaxWidth().padding(vertical = 6.dp).border(0.5.dp, Color(0xFFB0B0B0))) {
        for (row in table.rows) {
            Row(Modifier.fillMaxWidth().height(IntrinsicSize.Min)) {
                var col = 0
                for (cell in row.cells) {
                    val span = cell.gridSpan.coerceAtLeast(1)
                    val width = (col until col + span).sumOf { (grid.getOrNull(it) ?: 0f).toDouble() }.toFloat()
                    col += span
                    Column(
                        Modifier
                            .weight(if (width > 0f) width else 1f)
                            .fillMaxHeight()
                            .background(cell.shading?.let { Color(it) } ?: Color.Transparent)
                            .background(if (editor.change?.let { c -> cell.changes.any { it.id == c.id } } == true) REVIEWED else cell.changeTint() ?: Color.Transparent)
                            .border(0.5.dp, Color(0xFFB0B0B0))
                            .padding(horizontal = 6.dp, vertical = 2.dp),
                    ) {
                        if (cell.vMerge != VMerge.CONTINUE) for (b in cell.blocks.withTextBoxes()) FlowBlock(b, editor)
                    }
                }
            }
        }
    }
}

@Composable
private fun FlowParagraph(p: WordParagraph, editor: WordEditor) {
    val props = p.props
    val editing = p.source != null && editor.active == p.source
    val mainRun = p.inlines.firstNotNullOfOrNull { (it as? WordInline.Text)?.props } ?: props.markRun
    val base = remember(p) {
        val look = spanStyle(mainRun.onScreen())
        TextStyle(
            color = look.color,
            fontSize = look.fontSize,
            fontWeight = look.fontWeight,
            fontStyle = look.fontStyle,
            fontFamily = look.fontFamily,
            lineHeight = look.fontSize * 1.4f,
            textAlign = when (props.alignment) {
                HAlign.CENTER -> TextAlign.Center
                HAlign.RIGHT -> TextAlign.Right
                else -> TextAlign.Left
            },
        )
    }
    Column(
        Modifier
            .fillMaxWidth()
            .background(props.shading?.let { Color(it) } ?: Color.Transparent)
            .padding(
                start = (props.indentLeftPt + minOf(props.firstLinePt, 0f)).coerceIn(0f, 72f).dp,
                top = props.spaceBeforePt.coerceIn(0f, 24f).dp,
                bottom = props.spaceAfterPt.coerceIn(2f, 24f).dp,
            ),
    ) {
        // The lines of a list item are set in past its bullet or number.
        val label: @Composable () -> Unit = { p.listLabel?.let { Text(it.trimEnd() + "  ", style = base) } }
        if (editing) {
            Row(Modifier.fillMaxWidth().background(Color(0x14185ABD)).padding(vertical = 2.dp)) {
                label()
                WordTextField(editor, base, TextFieldLineLimits.MultiLine(), Modifier.weight(1f), size = { it.coerceAtMost(MAX_PT) * SP_PER_PT })
            }
        } else {
            val reviewed = editor.change?.takeIf { it.paragraph == p.source }?.id
            val strings = officeStrings()
            val text = remember(p, reviewed, strings) { flowText(p, reviewed, strings) }
            val layout = remember { arrayOfNulls<TextLayoutResult>(1) }
            val shown by rememberUpdatedState(p)
            Row(Modifier.fillMaxWidth()) {
                label()
                Text(
                    text,
                    style = base,
                    onTextLayout = { layout[0] = it },
                    modifier = Modifier
                        .weight(1f)
                        .pointerInput(editor) {
                            detectTapGestures { pos ->
                                val l = layout[0]
                                editor.openAt(shown.source, l?.layoutInput?.text ?: AnnotatedString(""), l?.getOffsetForPosition(pos) ?: 0)
                            }
                        },
                )
            }
        }
        FlowObjects(p)
    }
}

/** The pictures of [p], also those among shapes, and a word for each chart, diagram or drawing that shows nothing else here. */
@Composable
private fun FlowObjects(p: WordParagraph) {
    val pictures = remember(p) {
        p.inlines.flatMap { i ->
            when (i) {
                is WordInline.Image -> listOf(FlowPicture(i.image, i.widthPt, i.heightPt, i.look))
                is WordInline.Floating -> i.image?.let { listOf(FlowPicture(it, i.widthPt, i.heightPt, i.look)) } ?: i.drawing?.pictures().orEmpty()
                is WordInline.DrawingObject -> i.drawing.pictures()
                else -> emptyList()
            }
        }
    }
    if (pictures.isNotEmpty()) {
        val images = rememberImages(pictures.map { it.image }.distinct<ImageData>())
        for (p in pictures) {
            val look = p.look.withAllRoom(p.widthPt, p.heightPt)
            val w = look.roomWidth(p.widthPt)
            val h = look.roomHeight(p.heightPt)
            val shape = Modifier.widthIn(max = (w * SP_PER_PT).dp).fillMaxWidth().aspectRatio(w.coerceAtLeast(1f) / h.coerceAtLeast(1f))
            val bitmap = images[p.image]
            if (bitmap != null && look != PictureLook.PLAIN) {
                Canvas(shape) { drawPicture(bitmap, look, 0f, 0f, size.width, size.height, size.width / w.coerceAtLeast(1f), 1f) }
            } else if (bitmap != null) {
                androidx.compose.foundation.Image(bitmap, null, shape, contentScale = ContentScale.Fit)
            } else {
                Box(shape.background(Color(0xFFF0F0F0)))
            }
        }
    }
    val charts = p.inlines.count { it is WordInline.ChartObject || (it is WordInline.Floating && it.chart != null) }
    val diagrams = p.inlines.count { it is WordInline.DiagramObject || (it is WordInline.Floating && it.diagram != null) }
    val drawings = p.drawings().count { d -> d.pictures().isEmpty() && d.layers.all { it.blocks.isEmpty() && it.link == null } }
    if (charts > 0) Text(officeStrings().chartInPages, fontSize = 13.sp, color = Color(0xFF707070))
    if (diagrams > 0) Text(officeStrings().diagramInPages, fontSize = 13.sp, color = Color(0xFF707070))
    if (drawings > 0) Text(officeStrings().drawingInPages, fontSize = 13.sp, color = Color(0xFF707070))
}

private class FlowPicture(val image: ImageData, val widthPt: Float, val heightPt: Float, val look: PictureLook)

/** The pictures among the shapes, as they are before they are turned or cut. */
private fun WordDrawing.pictures(): List<FlowPicture> =
    layers.flatMap { it.shapes.elements }.filterIsInstance<PictureElement>().map { FlowPicture(it.image, it.xf.w / EMU_PT, it.xf.h / EMU_PT, PictureLook.PLAIN) }

private fun RunProps.onScreen(): RunProps = copy(sizePt = sizePt.coerceAtMost(MAX_PT) * SP_PER_PT)

/** The text of [p], with that of tracked change [reviewed] marked. */
private fun flowText(p: WordParagraph, reviewed: Int?, strings: OfficeStrings): AnnotatedString {
    val b = AnnotatedString.Builder()
    fun add(text: String, rp: RunProps) {
        if (rp.hidden || text.isEmpty()) return
        val style = spanStyle(rp.onScreen())
        val back = if (reviewed != null && (rp.change?.id == reviewed || rp.formatChanges.any { it.id == reviewed })) REVIEWED else if (rp.comments.isNotEmpty()) COMMENTED else null
        val begin = b.length
        b.withStyle(if (back == null) style else style.copy(background = back)) { append(if (rp.allCaps) text.uppercase() else text) }
        for (c in rp.formatChanges) b.markChange(begin, c)
        rp.change?.let { b.markChange(begin, it) }
    }
    for (i in p.inlines) when (i) {
        is WordInline.Text -> add(i.text, i.props)
        is WordInline.Field -> add(if (i.type == FieldType.PAGE) strings.pageNumberField else strings.pageCountField, i.props)
        is WordInline.NoteRef -> add(i.text, i.props)
        else -> Unit
    }
    // An empty paragraph still takes a line, to tap on.
    if (b.length == 0) b.append(" ")
    return b.toAnnotatedString()
}
