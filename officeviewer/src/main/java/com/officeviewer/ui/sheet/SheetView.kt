package com.officeviewer.ui.sheet

import androidx.compose.ui.geometry.Rect
import androidx.compose.ui.hapticfeedback.HapticFeedbackType
import androidx.compose.ui.layout.LayoutCoordinates
import androidx.compose.ui.layout.onGloballyPositioned
import androidx.compose.ui.platform.LocalHapticFeedback
import com.officeviewer.ui.Handle
import com.officeviewer.ui.SelectionTarget
import com.officeviewer.ui.SelectionToolbar
import com.officeviewer.ui.officeStrings
import com.officeviewer.ui.rememberCopyText
import com.officeviewer.ui.selectionGestures
import com.officeviewer.ui.visibleInRoot
import kotlinx.coroutines.delay
import androidx.compose.runtime.rememberUpdatedState
import com.officeviewer.internal.Colors
import com.officeviewer.internal.Hyperlinks
import com.officeviewer.model.LinkTarget
import com.officeviewer.model.SheetLink
import com.officeviewer.ui.LocalOpenLink
import com.officeviewer.ui.tapWhere
import androidx.compose.animation.core.AnimationState
import androidx.compose.animation.core.animateDecay
import androidx.compose.animation.splineBasedDecay
import androidx.compose.foundation.Canvas
import androidx.compose.foundation.background
import androidx.compose.foundation.border
import androidx.compose.foundation.clickable
import androidx.compose.foundation.layout.size
import androidx.compose.foundation.layout.Spacer
import androidx.compose.foundation.layout.width
import androidx.compose.foundation.layout.widthIn
import androidx.compose.foundation.shape.CircleShape
import androidx.compose.foundation.shape.RoundedCornerShape
import com.officeviewer.internal.edit.CellStylePatch
import com.officeviewer.ui.ColorChip
import com.officeviewer.ui.FormatChip
import com.officeviewer.ui.rememberImagePicker
import com.officeviewer.ui.TEXT_COLOR_SWATCHES
import androidx.compose.foundation.text.BasicTextField
import androidx.compose.foundation.text.input.TextFieldLineLimits
import androidx.compose.foundation.text.input.rememberTextFieldState
import androidx.compose.foundation.text.input.setTextAndPlaceCursorAtEnd
import androidx.compose.material3.HorizontalDivider
import androidx.compose.material3.TextButton
import androidx.compose.runtime.DisposableEffect
import androidx.compose.ui.graphics.SolidColor
import androidx.compose.ui.platform.LocalSoftwareKeyboardController
import com.officeviewer.ui.OfficeEditState
import androidx.compose.foundation.gestures.awaitEachGesture
import androidx.compose.foundation.gestures.awaitFirstDown
import androidx.compose.foundation.gestures.calculateCentroid
import androidx.compose.foundation.gestures.calculatePan
import androidx.compose.foundation.gestures.calculateZoom
import androidx.compose.foundation.horizontalScroll
import androidx.compose.foundation.layout.Arrangement
import androidx.compose.foundation.layout.Box
import androidx.compose.foundation.layout.Column
import androidx.compose.foundation.layout.Row
import androidx.compose.foundation.layout.fillMaxHeight
import androidx.compose.foundation.layout.fillMaxWidth
import androidx.compose.foundation.layout.height
import androidx.compose.foundation.layout.imePadding
import androidx.compose.foundation.layout.padding
import androidx.compose.foundation.rememberScrollState
import androidx.compose.material3.Text
import androidx.compose.runtime.Composable
import androidx.compose.runtime.getValue
import androidx.compose.runtime.key
import androidx.compose.runtime.mutableFloatStateOf
import androidx.compose.runtime.mutableIntStateOf
import androidx.compose.runtime.mutableStateOf
import androidx.compose.runtime.remember
import androidx.compose.runtime.saveable.rememberSaveable
import androidx.compose.runtime.setValue
import androidx.compose.runtime.snapshotFlow
import kotlinx.coroutines.flow.collectLatest
import kotlinx.coroutines.flow.drop
import androidx.compose.ui.Alignment
import androidx.compose.ui.Modifier
import androidx.compose.ui.draw.clipToBounds
import androidx.compose.ui.geometry.CornerRadius
import androidx.compose.ui.geometry.Offset
import androidx.compose.ui.geometry.Size
import androidx.compose.ui.geometry.isSpecified
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.graphics.ImageBitmap
import androidx.compose.ui.graphics.drawscope.DrawScope
import androidx.compose.ui.graphics.drawscope.Stroke
import androidx.compose.ui.graphics.drawscope.clipRect
import androidx.compose.ui.graphics.drawscope.scale
import androidx.compose.ui.graphics.drawscope.translate
import androidx.compose.ui.graphics.nativeCanvas
import androidx.compose.ui.graphics.toArgb
import androidx.compose.ui.input.pointer.PointerEventPass
import androidx.compose.ui.input.pointer.pointerInput
import androidx.compose.ui.layout.onSizeChanged
import androidx.compose.ui.input.pointer.util.VelocityTracker
import androidx.compose.ui.platform.LocalDensity
import androidx.compose.ui.platform.LocalFontFamilyResolver
import androidx.compose.ui.text.TextLayoutResult
import androidx.compose.ui.text.TextMeasurer
import androidx.compose.ui.text.TextStyle
import androidx.compose.ui.text.drawText
import androidx.compose.ui.text.font.FontFamily
import androidx.compose.ui.text.font.FontStyle
import androidx.compose.ui.text.font.FontWeight
import androidx.compose.ui.text.style.TextAlign
import androidx.compose.ui.text.style.TextDecoration
import androidx.compose.ui.text.style.TextGeometricTransform
import androidx.compose.ui.unit.Constraints
import androidx.compose.ui.unit.IntSize
import androidx.compose.runtime.LaunchedEffect
import com.officeviewer.internal.TextSearch
import com.officeviewer.ui.OfficeFindState
import com.officeviewer.ui.rememberFindMatches
import androidx.compose.ui.unit.Density
import androidx.compose.ui.unit.LayoutDirection
import androidx.compose.ui.unit.dp
import androidx.compose.ui.unit.sp
import com.officeviewer.OfficeFonts
import com.officeviewer.model.BorderLine
import com.officeviewer.model.CellHAlign
import com.officeviewer.model.CellKind
import com.officeviewer.internal.SheetBuilder
import com.officeviewer.model.CellRange
import com.officeviewer.model.CellStyle
import com.officeviewer.model.ImageData
import com.officeviewer.model.Sheet
import com.officeviewer.model.SheetCell
import com.officeviewer.model.SheetComment
import com.officeviewer.model.VAlign
import com.officeviewer.model.Workbook
import com.officeviewer.ui.CommentEditorPanel
import com.officeviewer.ui.CommentItem
import com.officeviewer.ui.CommentPanel
import com.officeviewer.ui.drawImageRect
import com.officeviewer.ui.drawMissingImage
import com.officeviewer.ui.chart.ChartPainter
import com.officeviewer.ui.slide.DiagramPainter
import com.officeviewer.ui.rememberImages
import kotlinx.coroutines.Job
import kotlinx.coroutines.coroutineScope
import kotlinx.coroutines.launch
import kotlin.math.floor
import kotlin.math.max
import kotlin.math.min
import kotlin.math.roundToInt

/** Text is measured with 1pt = [U] pixels, then drawn scaled. */
private const val U = 4f
private const val DEFAULT_COL_PT = 48f
private const val DEFAULT_ROW_PT = 15f
private const val PAD_PT = 2.25f
private const val BLACK = 0xFF000000.toInt()

private val MARK = Color(0x55FFD600)
private val CURRENT_MARK = Color(0x66FF8C00)
private val CURRENT_OUTLINE = Color(0xFFFF8C00)
private val SELECTION = Color(0xFF217346)
private val COMMENT_TRIANGLE = Color(0xFFD93025)
private const val LINK_BLUE = 0xFF0563C1.toInt()

/** A cell whose shown text matches a find. */
internal class CellMatch(val sheet: Int, val row: Int, val col: Int)

/** Cells of [book] whose shown text holds [folded] (see [TextSearch.query]), sheet by sheet, row by row. */
internal fun findInWorkbook(book: Workbook, folded: String): List<CellMatch> {
    val out = ArrayList<CellMatch>()
    book.sheets.forEachIndexed { si, sheet ->
        sheet.rows.forEachIndexed { r, row ->
            if (row == null || sheet.rowHeightsPt.getOrElse(r) { 1f } <= 0f) return@forEachIndexed
            for (i in row.columns.indices) {
                val c = row.columns[i]
                val cell = row.cells[i]
                if (cell.kind == CellKind.EMPTY || sheet.columnWidthsPt.getOrElse(c) { 1f } <= 0f) continue
                if (TextSearch.contains(cell.text, folded)) out.add(CellMatch(si, r, c))
            }
        }
    }
    return out
}

/** Shows a workbook like Excel: one sheet at a time with tabs at the bottom. */
@Composable
internal fun WorkbookView(
    book: Workbook,
    modifier: Modifier = Modifier,
    find: OfficeFindState? = null,
    edit: OfficeEditState? = null,
) {
    val strings = officeStrings()
    // Keyed by the sheet names, so the sheet shown stays when a preview is replaced by the full workbook.
    var index by rememberSaveable(book.sheets.map { it.name }) { mutableIntStateOf(book.activeSheet.coerceIn(0, max(0, book.sheets.size - 1))) }
    val editing = edit != null && edit.enabled && edit.isEditable
    var editCell by remember(edit, index) { mutableStateOf<Pair<Int, Int>?>(null) }
    // The cell the selection was dragged to, from [editCell].
    var rangeEnd by remember(edit, index) { mutableStateOf<Pair<Int, Int>?>(null) }
    var notice by remember { mutableStateOf<String?>(null) }
    LaunchedEffect(notice) {
        if (notice != null) {
            delay(3500)
            notice = null
        }
    }
    val formulaText = rememberTextFieldState()
    // The cell whose comment is being written in the comment editor card (edit mode only).
    var commentEditCell by remember(edit, index) { mutableStateOf<Pair<Int, Int>?>(null) }
    val commentText = rememberTextFieldState()
    val keyboard = LocalSoftwareKeyboardController.current
    LaunchedEffect(editing) {
        if (!editing) {
            editCell = null
            commentEditCell = null
        }
    }
    LaunchedEffect(editCell, edit?.revision, index, editing) {
        if (editing && editCell != null) {
            // An undo may have merged the cell into another.
            val at = editCell!!.let { (r, c) -> book.sheets.getOrNull(index)?.merges?.firstOrNull { it.contains(r, c) }?.let { it.firstRow to it.firstCol } ?: (r to c) }
            if (at != editCell) {
                editCell = at
                return@LaunchedEffect
            }
            val (r, c) = at
            val raw = edit!!.rawCell(index, r, c)
            if (formulaText.text.toString() != raw) {
                formulaText.setTextAndPlaceCursorAtEnd(raw)
            }
        }
    }
    fun commitEditCell() {
        val target = editCell ?: return
        if (!editing) return
        val text = formulaText.text.toString()
        val (r, c) = target
        if (edit!!.setCell(index, r, c, text) || edit.rawCell(index, r, c) == text) return
        val array = edit.arrayAt(index, r, c) ?: return
        val first = array.firstRow == r && array.firstCol == c
        notice = if (first) strings.arrayFormulaOnly else strings.filledByArray("${columnName(array.firstCol)}${array.firstRow + 1}")
        formulaText.setTextAndPlaceCursorAtEnd(edit.rawCell(index, r, c))
    }
    DisposableEffect(edit, editing, editCell, index) {
        if (edit != null && editing && editCell != null) {
            edit.beforeSaveHook = { commitEditCell() }
        } else {
            edit?.beforeSaveHook = null
        }
        onDispose { edit?.beforeSaveHook = null }
    }
    // Find: start at the first match in the sheet shown; moving to a match shows its sheet.
    val matches = rememberFindMatches(
        find,
        book,
        first = { found -> found.indexOfFirst { it.sheet == index } },
        search = { folded -> findInWorkbook(book, folded) },
    )
    val current = matches.getOrNull(find?.current ?: -1)
    // The cell last moved to, by find or by a link; it is scrolled into view.
    var focus by remember(book) { mutableStateOf<CellMatch?>(null) }
    LaunchedEffect(current) {
        current?.let {
            index = it.sheet
            focus = it
        }
    }
    // Links: a cell reference shows that cell, selected; any other address leaves the workbook.
    val openLink = LocalOpenLink.current
    val follow: (LinkTarget) -> Unit = { link ->
        when (link) {
            is LinkTarget.Url -> openLink(link.url)
            is LinkTarget.Cell -> Hyperlinks.cell(link.reference, book.sheets.map { it.name }, index)?.let { (s, r, c) ->
                index = s
                focus = CellMatch(s, r, c)
            }
            else -> Unit
        }
    }
    // A long press picks a cell, whose value the toolbar copies.
    var picked by remember(book, index) { mutableStateOf<CellMatch?>(null) }
    // Tapping a cell with a comment opens its comment card.
    var commentCell by remember(book, index) { mutableStateOf<Pair<Int, Int>?>(null) }
    val marks = remember(matches, index) {
        matches.filter { it.sheet == index }.mapTo(HashSet()) { SheetGeometry.key(it.row, it.col) }
    }
    Column(modifier.background(Color.White)) {
        if (book.sheets.isNotEmpty()) {
            val sheet = book.sheets[index]
            val selection = editCell?.takeIf { editing }?.let { cell -> remember(sheet, cell, rangeEnd) { selectedRange(sheet, cell, rangeEnd ?: cell) } }
            if (editing && editCell != null) {
                val (er, ec) = editCell!!
                val canRows = edit!!.supportsRowEdit
                val canCols = edit.supportsColEdit
                val canStyle = edit.supportsStyleEdit
                // Read edit.revision so formatting buttons stay in sync across style toggles & Undo/Redo.
                val currentCellStyle = remember(edit, edit.revision, index, er, ec, canStyle) {
                    if (canStyle) edit.cellStyle(index, er, ec) else CellStyle.DEFAULT
                }
                val canComment = edit.supportsCommentEdit
                val hasComment = remember(edit, edit.revision, index, er, ec, canComment) {
                    canComment && edit.cellComment(index, er, ec) != null
                }
                val pickImage = if (!edit.supportsSheetImages) null else rememberImagePicker { edit.insertSheetImage(index, er, ec, it) }
                FormulaBar(
                    cellRef = "${columnName(ec)}${er + 1}".let { ref ->
                        if (rangeEnd == null || selection == null) ref else "${columnName(selection.firstCol)}${selection.firstRow + 1}:${columnName(selection.lastCol)}${selection.lastRow + 1}"
                    },
                    state = formulaText,
                    onCommit = {
                        commitEditCell()
                        keyboard?.hide()
                    },
                    onCancel = {
                        formulaText.setTextAndPlaceCursorAtEnd(edit.rawCell(index, er, ec))
                        editCell = null
                        keyboard?.hide()
                    },
                    showRowActions = canRows,
                    showColActions = canCols,
                    canDeleteRow = er < sheet.rowCount,
                    canDeleteCol = ec < sheet.colCount,
                    onInsertRowAbove = {
                        commitEditCell()
                        if (!edit.insertRow(index, er)) notice = strings.arrayKeptWhole
                    },
                    onInsertRowBelow = {
                        commitEditCell()
                        if (edit.insertRow(index, er + 1)) editCell = (er + 1) to ec else notice = strings.arrayKeptWhole
                    },
                    onDeleteRow = {
                        commitEditCell()
                        if (edit.deleteRow(index, er)) {
                            val newRows = (edit.document as? Workbook)?.sheets?.getOrNull(index)?.rowCount ?: 0
                            editCell = if (newRows <= 0) null else min(er, newRows - 1) to ec
                        } else notice = if (edit.hasArrays(index, CellRange(er, 0, er, Int.MAX_VALUE))) strings.arrayKeptWhole else strings.rowKeptByTable
                    },
                    onInsertColLeft = {
                        commitEditCell()
                        if (!edit.insertCol(index, ec)) notice = if (sheet.colCount >= SheetBuilder.MAX_COLS) strings.sheetFull else strings.arrayKeptWhole
                    },
                    onInsertColRight = {
                        commitEditCell()
                        if (edit.insertCol(index, ec + 1)) editCell = er to (ec + 1) else notice = if (sheet.colCount >= SheetBuilder.MAX_COLS) strings.sheetFull else strings.arrayKeptWhole
                    },
                    onDeleteCol = {
                        commitEditCell()
                        if (edit.deleteCol(index, ec)) {
                            val newCols = (edit.document as? Workbook)?.sheets?.getOrNull(index)?.colCount ?: 0
                            editCell = if (newCols <= 0) null else er to min(ec, newCols - 1)
                        } else notice = if (edit.hasArrays(index, CellRange(0, ec, Int.MAX_VALUE, ec))) strings.arrayKeptWhole else strings.columnKeptByTable
                    },
                    showStyleActions = canStyle,
                    cellStyle = currentCellStyle,
                    onStyleChange = { patch ->
                        commitEditCell()
                        edit.updateCellStyle(index, er, ec, patch)
                    },
                    onImage = pickImage?.let { pick ->
                        {
                            commitEditCell()
                            pick()
                        }
                    },
                    onMerge = if (!edit.supportsLayoutEdit || selection == null) null else {
                        {
                            commitEditCell()
                            val now = (edit.document as? Workbook)?.sheets?.getOrNull(index) ?: sheet
                            var values = 0
                            for (r in selection.firstRow..min(selection.lastRow, now.rowCount - 1)) {
                                for (c in selection.firstCol..min(selection.lastCol, now.colCount - 1)) if (edit.rawCell(index, r, c).isNotEmpty()) values++
                            }
                            when {
                                selection.firstRow == selection.lastRow && selection.firstCol == selection.lastCol || selection in now.merges ->
                                    notice = strings.mergeHint
                                edit.mergeCells(index, selection) -> {
                                    editCell = selection.firstRow to selection.firstCol
                                    rangeEnd = null
                                    if (values > 1) notice = strings.mergeKeepsFirst
                                }
                                else -> notice = if (edit.hasArrays(index, selection)) strings.arrayKeptWhole else strings.mergeInTable
                            }
                        }
                    },
                    onUnmerge = if (!edit.supportsLayoutEdit || selection == null || sheet.merges.none { it.overlaps(selection) }) null else {
                        {
                            commitEditCell()
                            edit.unmergeCells(index, selection)
                        }
                    },
                    showCommentAction = canComment,
                    hasComment = hasComment,
                    onComment = {
                        commitEditCell()
                        commentText.setTextAndPlaceCursorAtEnd(edit.cellComment(index, er, ec).orEmpty())
                        commentEditCell = er to ec
                    },
                )
            }
            val openComments = remember(sheet, commentCell) {
                val (r, c) = commentCell ?: return@remember emptyList()
                val merge = sheet.merges.firstOrNull { it.contains(r, c) }
                sheet.comments.filter { cm ->
                    if (merge != null) merge.contains(cm.row, cm.col) else cm.row == r && cm.col == c
                }
            }
            Box(Modifier.weight(1f).fillMaxWidth()) {
                key(index) {
                    val shownFocus = focus?.takeIf { it.sheet == index }
                    val editSelected = editCell?.takeIf { editing }?.let { (r, c) -> CellMatch(index, r, c) }
                    SheetCanvas(
                        sheet,
                        Modifier.fillMaxWidth().fillMaxHeight(),
                        marks,
                        current = current?.takeIf { it.sheet == index },
                        focus = shownFocus,
                        selected = editSelected ?: picked ?: commentCell?.let { (r, c) -> CellMatch(index, r, c) } ?: shownFocus?.takeIf { it !== current },
                        onLink = { commentCell = null; follow(it) },
                        picked = picked,
                        onPick = { cell ->
                            if (cell != null) commentCell = null
                            picked = cell?.let { (r, c) -> CellMatch(index, r, c) }
                        },
                        commentCell = commentCell,
                        onComment = { commentCell = it },
                        onEditTap = if (editing) {
                            { cell ->
                                if (editCell != null && editCell != cell) commitEditCell()
                                picked = null
                                commentCell = null
                                commentEditCell = null
                                rangeEnd = null
                                editCell = cell
                            }
                        } else {
                            null
                        },
                        layout = if (selection == null || edit?.supportsLayoutEdit != true) null else {
                            SheetLayoutEdits(
                                range = selection,
                                onRange = { rangeEnd = it },
                                onColumnWidth = { col, pt ->
                                    commitEditCell()
                                    edit.setColumnWidth(index, col, pt)
                                },
                                onRowHeight = { row, pt ->
                                    commitEditCell()
                                    edit.setRowHeight(index, row, pt)
                                },
                            )
                        },
                    )
                }
                notice?.let {
                    Text(
                        it,
                        color = Color.White,
                        fontSize = 13.sp,
                        modifier = Modifier
                            .align(Alignment.TopCenter)
                            .padding(12.dp)
                            .background(Color(0xE0303030), RoundedCornerShape(8.dp))
                            .padding(horizontal = 12.dp, vertical = 8.dp),
                    )
                }
                val editingComment = commentEditCell?.takeIf { editing }
                if (editingComment != null) {
                    val (r, c) = editingComment
                    val existing = remember(sheet, r, c) { sheet.comments.firstOrNull { it.row == r && it.col == c } }
                    fun closeEditor() {
                        commentEditCell = null
                        keyboard?.hide()
                    }
                    CommentEditorPanel(
                        title = (if (existing != null) strings.commentEdit else strings.commentAdd) + " · ${columnName(c)}${r + 1}",
                        author = existing?.author ?: edit!!.commentAuthor,
                        state = commentText,
                        accent = COMMENT_TRIANGLE,
                        canDelete = existing != null,
                        onSave = {
                            edit!!.setComment(index, r, c, commentText.text.toString())
                            closeEditor()
                        },
                        onDelete = {
                            edit!!.setComment(index, r, c, null)
                            closeEditor()
                        },
                        onDismiss = { closeEditor() },
                        modifier = Modifier.align(Alignment.BottomCenter).imePadding(),
                    )
                } else if (openComments.isNotEmpty() && commentCell != null) {
                    val (r, c) = commentCell!!
                    val ref = "${columnName(c)}${r + 1}"
                    CommentPanel(
                        title = strings.comments(openComments.size, ref),
                        comments = openComments.map { CommentItem(it.author, it.date, it.text) },
                        accent = COMMENT_TRIANGLE,
                        onDismiss = { commentCell = null },
                        modifier = Modifier.align(Alignment.BottomCenter),
                    )
                }
            }
            SheetTabs(book.sheets.map { it.name }, index) { index = it }
        }
    }
}

private fun CellRange.overlaps(o: CellRange) =
    firstRow <= o.lastRow && lastRow >= o.firstRow && firstCol <= o.lastCol && lastCol >= o.firstCol

/** The cells from [a] to [b], with all of each merged area among them. */
private fun selectedRange(sheet: Sheet, a: Pair<Int, Int>, b: Pair<Int, Int>): CellRange {
    var out = CellRange(min(a.first, b.first), min(a.second, b.second), max(a.first, b.first), max(a.second, b.second))
    while (true) {
        val next = sheet.merges.fold(out) { r, m ->
            if (!m.overlaps(r)) r else CellRange(min(r.firstRow, m.firstRow), min(r.firstCol, m.firstCol), max(r.lastRow, m.lastRow), max(r.lastCol, m.lastCol))
        }
        if (next == out) return out
        out = next
    }
}

/** The selected cells while editing, and what dragging their handles does. */
private class SheetLayoutEdits(
    val range: CellRange,
    /** The selection was dragged to a cell. */
    val onRange: (Pair<Int, Int>) -> Unit,
    /** Sizes in points at 100%. */
    val onColumnWidth: (Int, Float) -> Unit,
    val onRowHeight: (Int, Float) -> Unit,
)

/** What can be dragged: the corner of the selection, and the edges of its last column and row in the headers. */
private enum class SheetGrip { RANGE, COLUMN, ROW }

@Composable
private fun FormulaBar(
    cellRef: String,
    state: androidx.compose.foundation.text.input.TextFieldState,
    onCommit: () -> Unit,
    onCancel: () -> Unit,
    showRowActions: Boolean = false,
    showColActions: Boolean = false,
    canDeleteRow: Boolean = false,
    canDeleteCol: Boolean = false,
    onInsertRowAbove: () -> Unit = {},
    onInsertRowBelow: () -> Unit = {},
    onDeleteRow: () -> Unit = {},
    onInsertColLeft: () -> Unit = {},
    onInsertColRight: () -> Unit = {},
    onDeleteCol: () -> Unit = {},
    showStyleActions: Boolean = false,
    cellStyle: CellStyle = CellStyle.DEFAULT,
    onStyleChange: (CellStylePatch) -> Unit = {},
    showCommentAction: Boolean = false,
    hasComment: Boolean = false,
    onComment: () -> Unit = {},
    onImage: (() -> Unit)? = null,
    onMerge: (() -> Unit)? = null,
    onUnmerge: (() -> Unit)? = null,
) {
    val green = Color(0xFF107C41)
    val strings = officeStrings()
    var colorPicker by remember(cellRef) { mutableIntStateOf(0) } // 0 = closed, 1 = text color, 2 = fill color
    Column(Modifier.fillMaxWidth().background(Color(0xFFF7F9F8))) {
        Row(
            modifier = Modifier
                .fillMaxWidth()
                .padding(horizontal = 8.dp, vertical = 6.dp),
            verticalAlignment = Alignment.CenterVertically,
        ) {
            Box(
                modifier = Modifier
                    .widthIn(min = 42.dp)
                    .background(Color(0xFFE6F4EA), RoundedCornerShape(6.dp))
                    .padding(horizontal = 8.dp, vertical = 6.dp),
                contentAlignment = Alignment.Center,
            ) {
                Text(cellRef, color = green, fontWeight = FontWeight.SemiBold, fontSize = 13.sp, maxLines = 1)
            }
            Spacer(Modifier.width(8.dp))
            Box(
                modifier = Modifier
                    .weight(1f)
                    .background(Color.White, RoundedCornerShape(6.dp))
                    .border(1.dp, Color(0xFFCED4DA), RoundedCornerShape(6.dp))
                    .padding(horizontal = 10.dp, vertical = 8.dp),
                contentAlignment = Alignment.CenterStart,
            ) {
                if (state.text.isEmpty()) {
                    Text(strings.cellHint, color = Color(0xFF9AA0A6), fontSize = 14.sp, maxLines = 1)
                }
                BasicTextField(
                    state = state,
                    textStyle = TextStyle(color = Color(0xFF202124), fontSize = 14.sp),
                    lineLimits = TextFieldLineLimits.MultiLine(minHeightInLines = 1, maxHeightInLines = 4),
                    cursorBrush = SolidColor(green),
                    modifier = Modifier.fillMaxWidth(),
                )
            }
            TextButton(onClick = onCancel) { Text("✕", color = Color(0xFF5F6368), fontSize = 16.sp) }
            TextButton(onClick = onCommit) { Text("✓", color = green, fontWeight = FontWeight.Bold, fontSize = 17.sp) }
        }
        if (showStyleActions) {
            Row(
                modifier = Modifier
                    .fillMaxWidth()
                    .horizontalScroll(rememberScrollState())
                    .padding(start = 8.dp, end = 8.dp, bottom = 6.dp),
                horizontalArrangement = Arrangement.spacedBy(6.dp),
                verticalAlignment = Alignment.CenterVertically,
            ) {
                FormatChip("B", active = cellStyle.bold, bold = true) {
                    onStyleChange(CellStylePatch(bold = !cellStyle.bold))
                }
                FormatChip("I", active = cellStyle.italic, italic = true) {
                    onStyleChange(CellStylePatch(italic = !cellStyle.italic))
                }
                FormatChip("U", active = cellStyle.underline, underline = true) {
                    onStyleChange(CellStylePatch(underline = !cellStyle.underline))
                }
                ColorChip(strings.textColor, swatch = cellStyle.color, active = colorPicker == 1) {
                    colorPicker = if (colorPicker == 1) 0 else 1
                }
                ColorChip(strings.fillColor, swatch = cellStyle.fill, active = colorPicker == 2) {
                    colorPicker = if (colorPicker == 2) 0 else 2
                }
                FormatChip(strings.alignLeft, active = cellStyle.hAlign == CellHAlign.LEFT) {
                    onStyleChange(CellStylePatch(hAlign = if (cellStyle.hAlign == CellHAlign.LEFT) CellHAlign.GENERAL else CellHAlign.LEFT))
                }
                FormatChip(strings.alignCenter, active = cellStyle.hAlign == CellHAlign.CENTER) {
                    onStyleChange(CellStylePatch(hAlign = if (cellStyle.hAlign == CellHAlign.CENTER) CellHAlign.GENERAL else CellHAlign.CENTER))
                }
                FormatChip(strings.alignRight, active = cellStyle.hAlign == CellHAlign.RIGHT) {
                    onStyleChange(CellStylePatch(hAlign = if (cellStyle.hAlign == CellHAlign.RIGHT) CellHAlign.GENERAL else CellHAlign.RIGHT))
                }
                FormatChip(strings.alignTop, active = cellStyle.vAlign == VAlign.TOP) {
                    onStyleChange(CellStylePatch(vAlign = VAlign.TOP))
                }
                FormatChip(strings.alignMiddle, active = cellStyle.vAlign == VAlign.CENTER) {
                    onStyleChange(CellStylePatch(vAlign = VAlign.CENTER))
                }
                FormatChip(strings.alignBottom, active = cellStyle.vAlign == VAlign.BOTTOM) {
                    onStyleChange(CellStylePatch(vAlign = VAlign.BOTTOM))
                }
                FormatChip(strings.wrapText, active = cellStyle.wrap) {
                    onStyleChange(CellStylePatch(wrap = !cellStyle.wrap))
                }
            }
            if (colorPicker != 0) {
                val isText = colorPicker == 1
                val swatches = if (isText) TEXT_COLOR_SWATCHES else FILL_COLOR_SWATCHES
                val activeColor = if (isText) cellStyle.color else cellStyle.fill
                Row(
                    modifier = Modifier
                        .fillMaxWidth()
                        .horizontalScroll(rememberScrollState())
                        .padding(start = 8.dp, end = 8.dp, bottom = 6.dp),
                    horizontalArrangement = Arrangement.spacedBy(8.dp),
                    verticalAlignment = Alignment.CenterVertically,
                ) {
                    FormatChip(if (isText) strings.colorAutomatic else strings.fillNone, active = activeColor == null) {
                        onStyleChange(if (isText) CellStylePatch(color = CellStylePatch.CLEAR_COLOR) else CellStylePatch(fill = CellStylePatch.CLEAR_COLOR))
                        colorPicker = 0
                    }
                    for (argb in swatches) {
                        val selected = activeColor == argb
                        Box(
                            modifier = Modifier
                                .size(26.dp)
                                .background(Color(argb), CircleShape)
                                .border(if (selected) 2.5.dp else 1.dp, if (selected) green else Color(0xFFBDC1C6), CircleShape)
                                .clickable {
                                    onStyleChange(if (isText) CellStylePatch(color = argb) else CellStylePatch(fill = argb))
                                    colorPicker = 0
                                },
                        )
                    }
                }
            }
        }
        if (showRowActions || showColActions || showCommentAction) {
            Row(
                modifier = Modifier
                    .fillMaxWidth()
                    .horizontalScroll(rememberScrollState())
                    .padding(start = 8.dp, end = 8.dp, bottom = 6.dp),
                horizontalArrangement = Arrangement.spacedBy(6.dp),
                verticalAlignment = Alignment.CenterVertically,
            ) {
                if (showCommentAction) {
                    StructureChip("💬 " + if (hasComment) strings.commentEdit else strings.commentAdd, onClick = onComment)
                }
                onImage?.let { StructureChip("🖼 " + strings.insertImage, onClick = it) }
                onMerge?.let { StructureChip(strings.mergeCells, onClick = it) }
                onUnmerge?.let { StructureChip(strings.unmergeCells, onClick = it) }
                if (showRowActions) {
                    StructureChip("+ " + strings.rowAbove, onClick = onInsertRowAbove)
                    StructureChip("+ " + strings.rowBelow, onClick = onInsertRowBelow)
                    StructureChip("− " + strings.row, enabled = canDeleteRow, danger = true, onClick = onDeleteRow)
                }
                if (showColActions) {
                    StructureChip("+ " + strings.columnLeft, onClick = onInsertColLeft)
                    StructureChip("+ " + strings.columnRight, onClick = onInsertColRight)
                    StructureChip("− " + strings.column, enabled = canDeleteCol, danger = true, onClick = onDeleteCol)
                }
            }
        }
        HorizontalDivider(color = Color(0xFFDADCE0))
    }
}

private val FILL_COLOR_SWATCHES = intArrayOf(
    0xFFFFF2CC.toInt(),
    0xFFD9EAD3.toInt(),
    0xFFCFE2F3.toInt(),
    0xFFF4CCCC.toInt(),
    0xFFFCE5CD.toInt(),
    0xFFE8EAED.toInt(),
    0xFF107C41.toInt(),
)

@Composable
private fun StructureChip(
    label: String,
    enabled: Boolean = true,
    danger: Boolean = false,
    onClick: () -> Unit,
) {
    val bg = when {
        !enabled -> Color(0xFFECEFF1)
        danger -> Color(0xFFFCE8E6)
        else -> Color(0xFFE6F4EA)
    }
    val fg = when {
        !enabled -> Color(0xFF9AA0A6)
        danger -> Color(0xFFC5221F)
        else -> Color(0xFF137333)
    }
    Box(
        modifier = Modifier
            .background(bg, RoundedCornerShape(6.dp))
            .clickable(enabled = enabled, onClick = onClick)
            .padding(horizontal = 10.dp, vertical = 5.dp),
        contentAlignment = Alignment.Center,
    ) {
        Text(label, color = fg, fontSize = 12.sp, fontWeight = FontWeight.Medium, maxLines = 1)
    }
}

@Composable
private fun SheetTabs(names: List<String>, selected: Int, onSelect: (Int) -> Unit) {
    val green = Color(0xFF107C41)
    Row(
        Modifier
            .fillMaxWidth()
            .height(40.dp)
            .background(Color(0xFFF0F0F0))
            .horizontalScroll(rememberScrollState()),
    ) {
        names.forEachIndexed { i, name ->
            val sel = i == selected
            Box(
                Modifier
                    .fillMaxHeight()
                    .background(if (sel) Color.White else Color.Transparent)
                    .clickable { onSelect(i) }
                    .padding(horizontal = 16.dp),
                contentAlignment = Alignment.Center,
            ) {
                Text(
                    text = name,
                    color = if (sel) green else Color(0xFF404040),
                    fontWeight = if (sel) FontWeight.SemiBold else FontWeight.Normal,
                    fontSize = 13.sp,
                    maxLines = 1,
                )
                if (sel) {
                    Box(
                        Modifier
                            .align(Alignment.BottomCenter)
                            .fillMaxWidth()
                            .height(3.dp)
                            .background(green),
                    )
                }
            }
        }
    }
}

/** Column and row positions in points, with default-sized columns and rows past the used range. */
private class SheetGeometry(val sheet: Sheet) {
    val nCols = sheet.colCount
    val nRows = sheet.rowCount
    val colX = FloatArray(nCols + 1).also { a -> for (i in 0 until nCols) a[i + 1] = a[i] + sheet.columnWidthsPt[i] }
    val rowY = FloatArray(nRows + 1).also { a -> for (i in 0 until nRows) a[i + 1] = a[i] + sheet.rowHeightsPt[i] }
    val covered = HashSet<Long>()
    val mergeAt = HashMap<Long, CellRange>()
    private val mergesByBucket = HashMap<Int, ArrayList<CellRange>>()
    private val cellLinks = HashMap<Long, LinkTarget>()
    private val rangeLinks = ArrayList<SheetLink>()
    /** Cells (keyed by merge-start) that have at least one comment, for drawing markers and hit testing. */
    val commentedCells = HashSet<Long>()
    val commentedSorted: LongArray
    val maxCommentRowSpan: Int

    init {
        for (l in sheet.links) {
            val r = l.range
            if (r.firstRow == r.lastRow && r.firstCol == r.lastCol) cellLinks.putIfAbsent(key(r.firstRow, r.firstCol), l.target) else rangeLinks.add(l)
        }
        var cells = 0
        for (m in sheet.merges) {
            mergeAt[key(m.firstRow, m.firstCol)] = m
            for (b in (m.firstRow ushr MERGE_BUCKET_SHIFT)..(m.lastRow ushr MERGE_BUCKET_SHIFT)) {
                mergesByBucket.getOrPut(b) { ArrayList() }.add(m)
            }
            for (r in m.firstRow..m.lastRow) {
                for (c in m.firstCol..m.lastCol) {
                    if (r != m.firstRow || c != m.firstCol) covered.add(key(r, c))
                    if (++cells > 500_000) break
                }
            }
        }
        var maxSpan = 0
        for (cm in sheet.comments) {
            val (r, c) = mergeStart(cm.row, cm.col)
            val k = key(r, c)
            commentedCells.add(k)
            val m = mergeAt[k]
            if (m != null) maxSpan = max(maxSpan, m.lastRow - m.firstRow)
        }
        commentedSorted = commentedCells.toLongArray().also { it.sort() }
        maxCommentRowSpan = maxSpan
    }

    /** Merges overlapping [r0]..[r1] × [c0]..[c1], queried via 64-row buckets instead of scanning all merges. */
    fun visibleMerges(r0: Int, r1: Int, c0: Int, c1: Int): List<CellRange> {
        if (mergesByBucket.isEmpty()) return emptyList()
        val b0 = r0 ushr MERGE_BUCKET_SHIFT
        val b1 = r1 ushr MERGE_BUCKET_SHIFT
        var out: ArrayList<CellRange>? = null
        var seen: HashSet<CellRange>? = null
        for (b in b0..b1) {
            val list = mergesByBucket[b] ?: continue
            for (i in list.indices) {
                val m = list[i]
                if (m.lastRow >= r0 && m.firstRow <= r1 && m.lastCol >= c0 && m.firstCol <= c1) {
                    if (b0 != b1) {
                        val s = seen ?: HashSet<CellRange>().also { seen = it }
                        if (!s.add(m)) continue
                    }
                    (out ?: ArrayList<CellRange>().also { out = it }).add(m)
                }
            }
        }
        return out ?: emptyList()
    }

    fun hasComment(r: Int, c: Int): Boolean {
        val (mr, mc) = mergeStart(r, c)
        return key(mr, mc) in commentedCells
    }

    /** The hyperlink on cell ([r], [c]); a cell inside a merged area has the link of the area's first cell. */
    fun linkAt(r: Int, c: Int): LinkTarget? {
        val k = key(r, c)
        cellLinks[k]?.let { return it }
        for (l in rangeLinks) if (l.range.contains(r, c)) return l.target
        if (k in covered) {
            val m = sheet.merges.firstOrNull { it.contains(r, c) } ?: return null
            return cellLinks[key(m.firstRow, m.firstCol)]
        }
        return null
    }

    /** The first cell of the merged area that cell ([r], [c]) is in, or that cell itself. */
    fun mergeStart(r: Int, c: Int): Pair<Int, Int> {
        if (key(r, c) !in covered) return r to c
        val m = sheet.merges.firstOrNull { it.contains(r, c) } ?: return r to c
        return m.firstRow to m.firstCol
    }

    fun colLeft(c: Int): Float = if (c <= nCols) colX[c.coerceAtLeast(0)] else colX[nCols] + (c - nCols) * DEFAULT_COL_PT
    fun rowTop(r: Int): Float = if (r <= nRows) rowY[r.coerceAtLeast(0)] else rowY[nRows] + (r - nRows) * DEFAULT_ROW_PT
    fun colWidth(c: Int) = colLeft(c + 1) - colLeft(c)
    fun rowHeight(r: Int) = rowTop(r + 1) - rowTop(r)

    fun colAt(x: Float): Int = at(colX, nCols, DEFAULT_COL_PT, x)
    fun rowAt(y: Float): Int = at(rowY, nRows, DEFAULT_ROW_PT, y)

    private fun at(edges: FloatArray, n: Int, def: Float, v: Float): Int {
        if (v <= 0f) return 0
        if (v >= edges[n]) return n + floor((v - edges[n]) / def).toInt()
        var lo = 0
        var hi = n
        while (lo < hi) {
            val mid = (lo + hi + 1) ushr 1
            if (edges[mid] <= v) lo = mid else hi = mid - 1
        }
        return lo
    }

    fun cell(r: Int, c: Int): SheetCell? = if (r < nRows && c < nCols) sheet.cell(r, c) else null

    fun isEmpty(r: Int, c: Int): Boolean {
        val k = key(r, c)
        if (k in covered || mergeAt.containsKey(k)) return false
        val cell = cell(r, c) ?: return true
        return cell.kind == CellKind.EMPTY
    }

    companion object {
        private const val MERGE_BUCKET_SHIFT = 6
        fun key(r: Int, c: Int): Long = (r.toLong() shl 16) or c.toLong()
    }
}

/** What numbers in the General format consist of. */
private const val NUMBER_CHARS = "0123456789.-+E"

/** Reusable Android graphics objects and small LRU caches shared across frames of one [SheetCanvas]. */
private class SheetDrawCache(private val resolver: FontFamily.Resolver) {
    val textPaint = android.graphics.Paint(
        android.graphics.Paint.ANTI_ALIAS_FLAG or android.graphics.Paint.SUBPIXEL_TEXT_FLAG or android.graphics.Paint.LINEAR_TEXT_FLAG,
    )
    val headerPaint = android.graphics.Paint(
        android.graphics.Paint.ANTI_ALIAS_FLAG or android.graphics.Paint.SUBPIXEL_TEXT_FLAG or android.graphics.Paint.LINEAR_TEXT_FLAG,
    ).apply {
        color = 0xFF404040.toInt()
        textSize = 10f * U
        typeface = android.graphics.Typeface.SANS_SERIF
    }
    val fillPaint = android.graphics.Paint().apply { style = android.graphics.Paint.Style.FILL }
    val linePaint = android.graphics.Paint().apply { style = android.graphics.Paint.Style.STROKE }
    val barPaint = android.graphics.Paint().apply { style = android.graphics.Paint.Style.FILL }
    val commentPaint = android.graphics.Paint(android.graphics.Paint.ANTI_ALIAS_FLAG).apply {
        style = android.graphics.Paint.Style.FILL
        color = COMMENT_TRIANGLE.toArgb()
    }
    val triPath = android.graphics.Path()
    val fm = android.graphics.Paint.FontMetrics()
    val shaderMatrix = android.graphics.Matrix()
    var gridPts = FloatArray(512)
    var borderPts = FloatArray(512)
    val wrapCache = object : LinkedHashMap<Long, TextLayoutResult>(128, 0.75f, true) {
        override fun removeEldestEntry(eldest: MutableMap.MutableEntry<Long, TextLayoutResult>?) = size > 512
    }
    /** What numbers too wide for their cell show instead: fewer digits, or #s. */
    val fittedCache = object : LinkedHashMap<Long, String>(128, 0.75f, true) {
        override fun removeEldestEntry(eldest: MutableMap.MutableEntry<Long, String>?) = size > 4096
    }
    private val numberWidths = java.util.IdentityHashMap<CellStyle, FloatArray>()

    /** How wide numbers are in cells of [style], for which [textPaint] is set: told by their characters, as many are tried for one cell. */
    fun numberWidth(style: CellStyle): (String) -> Float {
        val widths = numberWidths.getOrPut(style) { FloatArray(NUMBER_CHARS.length).also { textPaint.getTextWidths(NUMBER_CHARS, it) } }
        return { text ->
            var sum = 0f
            for (ch in text) sum += widths[NUMBER_CHARS.indexOf(ch)]
            sum
        }
    }

    val widthCache = object : LinkedHashMap<Long, Float>(512, 0.75f, true) {
        override fun removeEldestEntry(eldest: MutableMap.MutableEntry<Long, Float>?) = size > 4096
    }
    private val dashes = HashMap<Int, android.graphics.DashPathEffect>()
    private val barShaders = HashMap<Int, android.graphics.LinearGradient>()
    private val fonts = HashMap<String, com.officeviewer.OfficeFonts.Resolved>()
    private val typefaces = HashMap<Long, android.graphics.Typeface>()
    private val colNames = HashMap<Int, String>()

    fun dash(on: Float, off: Float): android.graphics.DashPathEffect {
        val key = ((on * 100f).roundToInt() shl 16) xor (off * 100f).roundToInt()
        return dashes.getOrPut(key) { android.graphics.DashPathEffect(floatArrayOf(on, off), 0f) }
    }

    fun barGradient(color: Int): android.graphics.LinearGradient = barShaders.getOrPut(color) {
        val faded = Colors.mix(color, Colors.WHITE, 0.12f)
        android.graphics.LinearGradient(0f, 0f, 1f, 0f, color, faded, android.graphics.Shader.TileMode.CLAMP)
    }

    fun font(name: String?): com.officeviewer.OfficeFonts.Resolved {
        val k = name ?: "Calibri"
        return fonts.getOrPut(k) { OfficeFonts.resolve(k) }
    }

    fun typeface(family: FontFamily, bold: Boolean, italic: Boolean): android.graphics.Typeface {
        val key = (System.identityHashCode(family).toLong() shl 2) or (if (bold) 1L else 0L) or (if (italic) 2L else 0L)
        return typefaces.getOrPut(key) {
            val weight = if (bold) FontWeight.Bold else FontWeight.Normal
            val style = if (italic) FontStyle.Italic else FontStyle.Normal
            (resolver.resolve(family, weight, style).value as? android.graphics.Typeface) ?: android.graphics.Typeface.DEFAULT
        }
    }

    fun colName(c: Int): String = colNames.getOrPut(c) { columnName(c) }
}

@Composable
private fun SheetCanvas(
    sheet: Sheet,
    modifier: Modifier,
    marks: Set<Long>,
    current: CellMatch?,
    focus: CellMatch?,
    selected: CellMatch?,
    onLink: (LinkTarget) -> Unit,
    picked: CellMatch?,
    onPick: (Pair<Int, Int>?) -> Unit,
    commentCell: Pair<Int, Int>?,
    onComment: (Pair<Int, Int>?) -> Unit,
    onEditTap: ((Pair<Int, Int>) -> Unit)? = null,
    layout: SheetLayoutEdits? = null,
) {
    val follow by rememberUpdatedState(onLink)
    val pick by rememberUpdatedState(onPick)
    val pickedNow by rememberUpdatedState(picked)
    val showComment by rememberUpdatedState(onComment)
    val commentNow by rememberUpdatedState(commentCell)
    val editTapNow by rememberUpdatedState(onEditTap)
    val layoutNow by rememberUpdatedState(layout)
    val density = LocalDensity.current.density
    val resolver = LocalFontFamilyResolver.current
    val measurer = remember(resolver) { TextMeasurer(resolver, Density(U, 1f), LayoutDirection.Ltr, 0) }
    val geo = remember(sheet) { SheetGeometry(sheet) }
    val dc = remember(sheet, resolver) { SheetDrawCache(resolver) }
    val strings = officeStrings()
    val chartPainter = remember(measurer, strings) { ChartPainter(measurer, U, strings) }
    val diagramPainter = remember(measurer, chartPainter) { DiagramPainter(measurer, chartPainter) }
    val images = rememberImages(
        remember(sheet) { (sheet.images.map { it.image } + sheet.diagrams.flatMap { it.diagram.images() }).distinct() },
    )
    // Excel draws 1pt as 4/3 px at 100% zoom.
    val base = density * 4f / 3f
    // Keyed by name: the full sheet that replaces a preview keeps the zoom and scroll position.
    var zoom by remember(sheet.name) { mutableFloatStateOf(1f) }
    var fitted by remember(sheet.name) { mutableStateOf(false) }
    var scrollX by remember(sheet.name) { mutableFloatStateOf(0f) }
    var scrollY by remember(sheet.name) { mutableFloatStateOf(0f) }
    val digits = max(3, (geo.nRows + 30).toString().length)
    val hdrW = digits * 5.6f + 8f
    val hdrH = 15f

    fun clamp(viewW: Float, viewH: Float) {
        val maxX = max(0f, geo.colLeft(geo.nCols + 8) - viewW)
        val maxY = max(0f, geo.rowTop(geo.nRows + 30) - viewH)
        scrollX = scrollX.coerceIn(0f, maxX)
        scrollY = scrollY.coerceIn(0f, maxY)
    }

    /**
     * The frozen rows and columns for a view of [viewW] × [viewH] points of cells. A pane that
     * would take most of the view, zoomed in or on a narrow phone, scrolls like the rest instead.
     */
    fun panes(viewW: Float, viewH: Float): Pair<Int, Int> {
        val fr = sheet.frozenRows.takeIf { it > 0 && geo.rowTop(it) <= viewH * MAX_FROZEN } ?: 0
        val fc = sheet.frozenCols.takeIf { it > 0 && geo.colLeft(it) <= viewW * MAX_FROZEN } ?: 0
        return fr to fc
    }

    /** The row and column under [p], in pixels of the view of [w] × [h] pixels; null over the headers. */
    fun cellUnder(p: Offset, w: Float, h: Float): Pair<Int, Int>? {
        val s = base * zoom
        val x = p.x / s - hdrW
        val y = p.y / s - hdrH
        if (x < 0f || y < 0f) return null
        val (fr, fc) = panes(w / s - hdrW, h / s - hdrH)
        // Frozen cells stay put; the others have scrolled.
        val sx = if (x < geo.colLeft(fc)) x else x + scrollX
        val sy = if (y < geo.rowTop(fr)) y else y + scrollY
        return geo.rowAt(sy) to geo.colAt(sx)
    }

    // Scroll the cell moved to into view, a third of the way in, when it is not fully in view.
    var viewSize by remember { mutableStateOf(IntSize.Zero) }
    LaunchedEffect(focus, viewSize) {
        val f = focus ?: return@LaunchedEffect
        if (viewSize.width == 0) return@LaunchedEffect
        val s = base * zoom
        val viewW = viewSize.width / s - hdrW
        val viewH = viewSize.height / s - hdrH
        val m = geo.mergeAt[SheetGeometry.key(f.row, f.col)]
        val left = geo.colLeft(f.col)
        val right = geo.colLeft((m?.lastCol ?: f.col) + 1)
        val top = geo.rowTop(f.row)
        val bottom = geo.rowTop((m?.lastRow ?: f.row) + 1)
        // Frozen cells are always in view; the others scroll into the part of the view left to them.
        val (fr, fc) = panes(viewW, viewH)
        val fw = geo.colLeft(fc)
        val fh = geo.rowTop(fr)
        if (f.col >= fc && (left < fw + scrollX || right > scrollX + viewW)) scrollX = left - fw - (viewW - fw) / 3
        if (f.row >= fr && (top < fh + scrollY || bottom > scrollY + viewH)) scrollY = top - fh - (viewH - fh) / 3
        clamp(viewW, viewH)
    }

    /** Where the selection's last column (or row) starts and ends on the canvas, in pixels; the end is null when out of view. */
    fun columnEdges(col: Int): Pair<Float, Float?> {
        val s = base * zoom
        val viewW = viewSize.width / s - hdrW
        val (_, fc) = panes(viewW, viewSize.height / s - hdrH)
        val dx = if (col < fc) 0f else scrollX
        val end = geo.colLeft(col + 1) - dx
        val from = if (col < fc) 0f else geo.colLeft(fc)
        return (hdrW + geo.colLeft(col) - dx) * s to ((hdrW + end) * s).takeIf { end > from && end <= viewW }
    }

    fun rowEdges(row: Int): Pair<Float, Float?> {
        val s = base * zoom
        val viewH = viewSize.height / s - hdrH
        val (fr, _) = panes(viewSize.width / s - hdrW, viewH)
        val dy = if (row < fr) 0f else scrollY
        val end = geo.rowTop(row + 1) - dy
        val from = if (row < fr) 0f else geo.rowTop(fr)
        return (hdrH + geo.rowTop(row) - dy) * s to ((hdrH + end) * s).takeIf { end > from && end <= viewH }
    }

    /** Where grip [g] of the selection is, or null when it is out of view. */
    fun gripAt(g: SheetGrip, range: CellRange): Offset? {
        val s = base * zoom
        val x = if (g == SheetGrip.ROW) hdrW * s / 2 else columnEdges(range.lastCol).second
        val y = if (g == SheetGrip.COLUMN) hdrH * s / 2 else rowEdges(range.lastRow).second
        return if (x == null || y == null) null else Offset(x, y)
    }

    // The finger is on a grip; and it has dragged it since it went down.
    var onGrip by remember { mutableStateOf(false) }
    var gripped by remember { mutableStateOf(false) }
    // The new edge of the column (or row) being sized, in pixels.
    var guide by remember { mutableStateOf<Pair<SheetGrip, Float>?>(null) }

    // Picking a cell: a long press picks the cell under the finger, moving on picks the next.
    val haptic = LocalHapticFeedback.current
    var touching by remember { mutableStateOf(false) }
    var coords by remember { mutableStateOf<LayoutCoordinates?>(null) }
    fun cellAt(p: Offset): Pair<Int, Int>? {
        val (r0, c0) = cellUnder(p, viewSize.width.toFloat(), viewSize.height.toFloat()) ?: return null
        val (r, c) = geo.mergeStart(r0, c0)
        return if (geo.cell(r, c)?.text.isNullOrEmpty()) null else r to c
    }
    val picker = remember(sheet) {
        object : SelectionTarget {
            override val hasSelection get() = pickedNow != null
            override fun handleAt(p: Offset, touch: Float): Handle? = null
            override fun handlePoint(h: Handle): Offset? = null
            override fun selectAt(p: Offset): Boolean {
                if (onGrip) return false
                val cell = cellAt(p) ?: return false
                haptic.performHapticFeedback(HapticFeedbackType.LongPress)
                pick(cell)
                return true
            }
            override fun grab(h: Handle) = Unit
            override fun dragTo(p: Offset) {
                cellAt(p)?.let { if (pickedNow?.let { m -> m.row to m.col } != it) pick(it) }
            }
            override fun clear() = pick(null)
        }
    }
    // The toolbar waits until scrolling and zooming stop; snapshotFlow keeps scroll reads out of composition.
    var moving by remember { mutableStateOf(false) }
    val hasPick = picked != null
    LaunchedEffect(hasPick) {
        if (!hasPick) {
            moving = false
            return@LaunchedEffect
        }
        snapshotFlow { Triple(scrollX, scrollY, zoom) }
            .drop(1)
            .collectLatest {
                moving = true
                delay(200)
                moving = false
            }
    }
    val copyText = rememberCopyText()
    SelectionToolbar(
        visible = picked != null && !touching && !moving,
        key = picked,
        rect = rect@{
            val m = picked ?: return@rect null
            val c = coords?.takeIf { it.isAttached } ?: return@rect null
            val s = base * zoom
            val merge = geo.mergeAt[SheetGeometry.key(m.row, m.col)]
            val (fr, fc) = panes(c.size.width / s - hdrW, c.size.height / s - hdrH)
            val inFrozenCols = m.col < fc
            val inFrozenRows = m.row < fr
            val dx = if (inFrozenCols) 0f else scrollX
            val dy = if (inFrozenRows) 0f else scrollY
            val left = (hdrW + geo.colLeft(m.col) - dx) * s
            val top = (hdrH + geo.rowTop(m.row) - dy) * s
            val right = (hdrW + geo.colLeft((merge?.lastCol ?: m.col) + 1) - dx) * s
            val bottom = (hdrH + geo.rowTop((merge?.lastRow ?: m.row) + 1) - dy) * s
            val body = Rect(
                (hdrW + if (inFrozenCols) 0f else geo.colLeft(fc)) * s,
                (hdrH + if (inFrozenRows) 0f else geo.rowTop(fr)) * s,
                c.size.width.toFloat(),
                c.size.height.toFloat(),
            )
            val r = Rect(left, top, right, bottom).intersect(body)
            if (r.width <= 0f || r.height <= 0f) null else visibleInRoot(c, r)
        },
        onCopy = {
            picked?.let { m -> geo.cell(m.row, m.col)?.text }?.let(copyText)
            pick(null)
        },
        onSelectAll = null,
    )

    Canvas(
        modifier
            .clipToBounds()
            .onGloballyPositioned { coords = it }
            // Before all other gestures, so that a dragged grip does not scroll or pick; a tap goes on to the cell.
            .pointerInput(sheet) {
                val reach = 22.dp.toPx()
                awaitEachGesture {
                    val down = awaitFirstDown(requireUnconsumed = false, pass = PointerEventPass.Initial)
                    gripped = false
                    val range = layoutNow?.range ?: return@awaitEachGesture
                    val (grip, at) = SheetGrip.entries
                        .mapNotNull { g -> gripAt(g, range)?.let { g to it } }
                        .minByOrNull { (_, p) -> (p - down.position).getDistance() }
                        ?.takeIf { (_, p) -> (p - down.position).getDistance() <= reach } ?: return@awaitEachGesture
                    val from = Offset(scrollX, scrollY)
                    onGrip = true
                    try {
                        while (true) {
                            val ev = awaitPointerEvent(PointerEventPass.Initial)
                            val c = ev.changes.firstOrNull { it.id == down.id } ?: break
                            if (!gripped) {
                                if (!c.pressed || ev.changes.size > 1) break
                                if ((c.position - down.position).getDistance() <= viewConfiguration.touchSlop) continue
                                gripped = true
                                scrollX = from.x
                                scrollY = from.y
                            }
                            ev.changes.forEach { it.consume() }
                            val p = at + (c.position - down.position)
                            val s = base * zoom
                            if (grip == SheetGrip.RANGE) {
                                // Just inside the corner, so that a small move does not take in the next cell.
                                val inside = Offset(
                                    (p.x - 4.dp.toPx()).coerceIn(hdrW * s, max(hdrW * s, size.width - 1f)),
                                    (p.y - 4.dp.toPx()).coerceIn(hdrH * s, max(hdrH * s, size.height - 1f)),
                                )
                                if (c.pressed) cellUnder(inside, size.width.toFloat(), size.height.toFloat())?.let { layoutNow?.onRange?.invoke(it) }
                            } else {
                                val column = grip == SheetGrip.COLUMN
                                val start = if (column) columnEdges(range.lastCol).first else rowEdges(range.lastRow).first
                                val edge = max(if (column) p.x else p.y, start + 6f * s)
                                if (c.pressed) {
                                    guide = grip to edge
                                } else if (column) {
                                    layoutNow?.onColumnWidth?.invoke(range.lastCol, (edge - start) / s)
                                } else {
                                    layoutNow?.onRowHeight?.invoke(range.lastRow, (edge - start) / s)
                                }
                            }
                            if (!c.pressed) break
                        }
                    } finally {
                        onGrip = false
                        guide = null
                    }
                }
            }
            .selectionGestures(picker, onTouch = { touching = it })
            .onSizeChanged { sz ->
                viewSize = sz
                // Open like a PC screen shows it: fit the used columns, between 50% and 100%.
                if (!fitted && sz.width > 0) {
                    fitted = true
                    val used = hdrW + geo.colLeft(geo.nCols) + 4f
                    zoom = (sz.width / base / used).coerceIn(0.5f, 1f)
                }
            }
            .pointerInput(sheet) {
                val decay = splineBasedDecay<Float>(this)
                coroutineScope {
                    var fling: Job? = null
                    awaitEachGesture {
                        val down = awaitFirstDown(requireUnconsumed = false)
                        fling?.cancel()
                        val tracker = VelocityTracker()
                        tracker.addPosition(down.uptimeMillis, down.position)
                        var multi = false
                        do {
                            val ev = awaitPointerEvent()
                            // Used up by picking a cell.
                            if (ev.changes.any { it.isConsumed }) continue
                            if (ev.changes.count { it.pressed } > 1) multi = true
                            val oldS = base * zoom
                            val newZoom = (zoom * ev.calculateZoom()).coerceIn(0.25f, 4f)
                            val newS = base * newZoom
                            val c = ev.calculateCentroid(useCurrent = true)
                            if (c.isSpecified) {
                                scrollX += c.x / oldS - c.x / newS
                                scrollY += c.y / oldS - c.y / newS
                            }
                            zoom = newZoom
                            val pan = ev.calculatePan()
                            scrollX -= pan.x / newS
                            scrollY -= pan.y / newS
                            clamp(size.width / newS - hdrW, size.height / newS - hdrH)
                            ev.changes.forEach {
                                if (it.pressed) tracker.addPosition(it.uptimeMillis, it.position)
                                it.consume()
                            }
                        } while (ev.changes.any { it.pressed })
                        if (!multi && !gripped) {
                            val v = tracker.calculateVelocity()
                            fling = launch {
                                launch {
                                    var last = 0f
                                    AnimationState(0f, -v.x).animateDecay(decay) {
                                        val s = base * zoom
                                        scrollX += (value - last) / s
                                        last = value
                                        clamp(size.width / s - hdrW, size.height / s - hdrH)
                                    }
                                }
                                launch {
                                    var last = 0f
                                    AnimationState(0f, -v.y).animateDecay(decay) {
                                        val s = base * zoom
                                        scrollY += (value - last) / s
                                        last = value
                                        clamp(size.width / s - hdrW, size.height / s - hdrH)
                                    }
                                }
                            }
                        }
                    }
                }
            }
            // After the scrolling gestures in the chain, so it sees a tap before they use it up.
            .tapWhere(sheet) { pos ->
                val editTap = editTapNow
                val cell = cellUnder(pos, size.width.toFloat(), size.height.toFloat())
                if (editTap != null) {
                    if (cell != null) {
                        editTap(geo.mergeStart(cell.first, cell.second))
                        return@tapWhere true
                    }
                    // Tapping a row header selects column A of that row; tapping a col header selects row 1.
                    val s = base * zoom
                    val x = pos.x / s - hdrW
                    val y = pos.y / s - hdrH
                    val (fr, fc) = panes(size.width / s - hdrW, size.height / s - hdrH)
                    if (x < 0f && y >= 0f) {
                        val sy = if (y < geo.rowTop(fr)) y else y + scrollY
                        editTap(geo.rowAt(sy) to 0)
                        return@tapWhere true
                    }
                    if (y < 0f && x >= 0f) {
                        val sx = if (x < geo.colLeft(fc)) x else x + scrollX
                        editTap(0 to geo.colAt(sx))
                        return@tapWhere true
                    }
                    return@tapWhere false
                }
                val (r, c) = cell ?: return@tapWhere false
                val link = geo.linkAt(r, c)
                val hasComment = geo.hasComment(r, c)
                if (link != null && hasComment) {
                    // When a cell has both a link and a comment, tapping its top-right corner opens the comment.
                    val s = base * zoom
                    val (fr, fc) = panes(size.width / s - hdrW, size.height / s - hdrH)
                    val x = pos.x / s - hdrW
                    val y = pos.y / s - hdrH
                    val sx = if (x < geo.colLeft(fc)) x else x + scrollX
                    val sy = if (y < geo.rowTop(fr)) y else y + scrollY
                    val (mr, mc) = geo.mergeStart(r, c)
                    val m = geo.mergeAt[SheetGeometry.key(mr, mc)]
                    val right = geo.colLeft((m?.lastCol ?: mc) + 1)
                    val top = geo.rowTop(mr)
                    val corner = max(10f, 14f * density / s)
                    if (sx >= right - corner && sy <= top + corner) {
                        showComment(mr to mc)
                        return@tapWhere true
                    }
                    follow(link)
                    return@tapWhere true
                }
                if (link != null) {
                    follow(link)
                    return@tapWhere true
                }
                if (hasComment) {
                    showComment(geo.mergeStart(r, c))
                    return@tapWhere true
                }
                if (commentNow != null) {
                    showComment(null)
                    return@tapWhere true
                }
                false
            },
    ) {
        val s = base * zoom
        val viewW = size.width / s - hdrW
        val viewH = size.height / s - hdrH
        // Frozen panes: rows at the top and columns at the left stay put; the rest scrolls past them.
        val (fr, fc) = panes(viewW, viewH)
        val fw = geo.colLeft(fc)
        val fh = geo.rowTop(fr)
        val c0 = geo.colAt(fw + scrollX)
        val c1 = geo.colAt(scrollX + viewW)
        val r0 = geo.rowAt(fh + scrollY)
        val r1 = geo.rowAt(scrollY + viewH)
        val px = 1f / s
        drawRect(Color.White)
        scale(s, s, Offset.Zero) {
            /** Cells [rows] × [cols], shifted by [dx], [dy], in the part of the view from [left], [top] to [right], [bottom]. */
            fun pane(left: Float, top: Float, right: Float, bottom: Float, dx: Float, dy: Float, rows: IntRange, cols: IntRange) {
                val textCols = if (cols.first < fc) 0 until fc.coerceAtLeast(1) else fc..Int.MAX_VALUE
                clipRect(hdrW + left, hdrH + top, hdrW + right, hdrH + bottom) {
                    translate(hdrW - dx, hdrH - dy) {
                        SheetPainter(geo, measurer, dc, px, rows.first, rows.last, cols.first, cols.last, if (fc > 0) textCols else 0..Int.MAX_VALUE)
                            .drawBody(this, images, chartPainter, diagramPainter, marks, current, selected)
                    }
                }
            }
            pane(fw, fh, viewW, viewH, scrollX, scrollY, r0..r1, c0..c1)
            if (fr > 0) pane(fw, 0f, viewW, fh, scrollX, 0f, 0 until fr, c0..c1)
            if (fc > 0) pane(0f, fh, fw, viewH, 0f, scrollY, r0..r1, 0 until fc)
            if (fr > 0 && fc > 0) pane(0f, 0f, fw, fh, 0f, 0f, 0 until fr, 0 until fc)
            // Excel's freeze lines, under the frozen rows and right of the frozen columns.
            if (fr > 0) drawLine(FREEZE_LINE, Offset(hdrW, hdrH + fh), Offset(hdrW + viewW, hdrH + fh), px)
            if (fc > 0) drawLine(FREEZE_LINE, Offset(hdrW + fw, hdrH), Offset(hdrW + fw, hdrH + viewH), px)
            drawHeaders(geo, dc, hdrW, hdrH, viewW, viewH, scrollX, scrollY, r0, r1, c0, c1, fr, fc, px)
        }
        layout?.range?.let { range ->
            val pill = 4.dp.toPx()
            fun x(col: Int) = (hdrW + if (col <= fc) geo.colLeft(col) else max(fw, geo.colLeft(col) - scrollX)) * s
            fun y(row: Int) = (hdrH + if (row <= fr) geo.rowTop(row) else max(fh, geo.rowTop(row) - scrollY)) * s
            if (selected != null && geo.mergeAt[SheetGeometry.key(selected.row, selected.col)] != range &&
                (range.firstRow != range.lastRow || range.firstCol != range.lastCol)
            ) {
                val corner = Offset(x(range.firstCol), y(range.firstRow))
                val area = Size(x(range.lastCol + 1) - corner.x, y(range.lastRow + 1) - corner.y)
                drawRect(SELECTION.copy(alpha = 0.12f), corner, area)
                drawRect(SELECTION, corner, area, style = Stroke(1.5.dp.toPx()))
            }
            gripAt(SheetGrip.COLUMN, range)?.let {
                drawRoundRect(SELECTION, Offset(it.x - pill / 2, hdrH * s * 0.15f), Size(pill, hdrH * s * 0.7f), CornerRadius(pill / 2))
            }
            gripAt(SheetGrip.ROW, range)?.let {
                drawRoundRect(SELECTION, Offset(hdrW * s * 0.25f, it.y - pill / 2), Size(hdrW * s * 0.5f, pill), CornerRadius(pill / 2))
            }
            gripAt(SheetGrip.RANGE, range)?.let {
                drawCircle(Color.White, 7.dp.toPx(), it)
                drawCircle(SELECTION, 5.5.dp.toPx(), it)
            }
            guide?.let { (g, at) ->
                val end = if (g == SheetGrip.COLUMN) Offset(at, size.height) else Offset(size.width, at)
                drawLine(SELECTION, if (g == SheetGrip.COLUMN) Offset(at, 0f) else Offset(0f, at), end, 1.5.dp.toPx())
            }
        }
    }
}

private class SheetPainter(
    val geo: SheetGeometry,
    val measurer: TextMeasurer,
    val dc: SheetDrawCache,
    val px: Float,
    val r0: Int,
    val r1: Int,
    val c0: Int,
    val c1: Int,
    /** Columns whose text may overflow into the view: not those on the other side of a freeze line. */
    val textCols: IntRange = 0..Int.MAX_VALUE,
) {
    val sheet = geo.sheet

    inline fun forCells(rowFrom: Int, rowTo: Int, colFrom: Int, colTo: Int, f: (Int, Int, SheetCell) -> Unit) {
        for (r in rowFrom..min(rowTo, geo.nRows - 1)) {
            val row = sheet.rows.getOrNull(r) ?: continue
            if (sheet.rowHeightsPt[r] <= 0f) continue
            var i = row.columns.binarySearch(colFrom).let { if (it < 0) -it - 1 else it }
            while (i < row.columns.size && row.columns[i] <= colTo) {
                f(r, row.columns[i], row.cells[i])
                i++
            }
        }
    }

    fun drawBody(
        scope: DrawScope,
        images: Map<ImageData, ImageBitmap>,
        charts: ChartPainter,
        diagrams: DiagramPainter,
        marks: Set<Long> = emptySet(),
        focus: CellMatch? = null,
        selected: CellMatch? = null,
    ) {
        val merges = geo.visibleMerges(r0, r1, c0, c1)
        if (sheet.showGridLines) drawGrid(scope)
        drawFills(scope, merges)
        drawBars(scope)
        drawAllText(scope, merges)
        drawAllBorders(scope, merges)
        if (marks.isNotEmpty()) drawMarks(scope, marks, focus?.let { SheetGeometry.key(it.row, it.col) })
        if (geo.commentedSorted.isNotEmpty()) drawComments(scope)
        selected?.let { drawSelection(scope, it) }
        drawPictures(scope, images)
        drawCharts(scope, charts)
        drawDiagrams(scope, diagrams, images)
    }

    /** Red corner triangle on cells with comments, binary-searched to visible rows. */
    private fun drawComments(scope: DrawScope) {
        val nc = scope.drawContext.canvas.nativeCanvas
        val path = dc.triPath
        val sorted = geo.commentedSorted
        val startKey = SheetGeometry.key((r0 - geo.maxCommentRowSpan).coerceAtLeast(0), 0)
        var idx = sorted.binarySearch(startKey).let { if (it < 0) -it - 1 else it }
        while (idx < sorted.size) {
            val k = sorted[idx++]
            val r = (k ushr 16).toInt()
            if (r > r1) break
            val c = (k and 0xFFFF).toInt()
            val m = geo.mergeAt[k]
            val lastRow = m?.lastRow ?: r
            val lastCol = m?.lastCol ?: c
            if (lastRow < r0 || lastCol < c0 || c > c1) continue
            val cellW = geo.colLeft(lastCol + 1) - geo.colLeft(c)
            val cellH = geo.rowTop(lastRow + 1) - geo.rowTop(r)
            if (cellW <= 0f || cellH <= 0f) continue
            val right = geo.colLeft(lastCol + 1)
            val top = geo.rowTop(r)
            val tri = min(4.5f, min(cellW, cellH) * 0.45f).coerceAtLeast(2.5f)
            path.rewind()
            path.moveTo(right - tri, top)
            path.lineTo(right, top)
            path.lineTo(right, top + tri)
            path.close()
            nc.drawPath(path, dc.commentPaint)
        }
    }

    /** The cell a link went to, outlined like Excel's selected cell. */
    private fun drawSelection(scope: DrawScope, cell: CellMatch) = with(scope) {
        val m = geo.mergeAt[SheetGeometry.key(cell.row, cell.col)]
        val x = geo.colLeft(cell.col)
        val y = geo.rowTop(cell.row)
        val size = Size(geo.colLeft((m?.lastCol ?: cell.col) + 1) - x, geo.rowTop((m?.lastRow ?: cell.row) + 1) - y)
        drawRect(SELECTION, Offset(x, y), size, style = Stroke(2.5f * px))
    }

    /** Find matches: a yellow wash over each cell, orange with an outline for the one shown. */
    private fun drawMarks(scope: DrawScope, marks: Set<Long>, current: Long?) = with(scope) {
        forCells(r0, r1, c0, c1) { r, c, _ ->
            val k = SheetGeometry.key(r, c)
            if (k !in marks) return@forCells
            val m = geo.mergeAt[k]
            val x = geo.colLeft(c)
            val y = geo.rowTop(r)
            val size = Size(geo.colLeft((m?.lastCol ?: c) + 1) - x, geo.rowTop((m?.lastRow ?: r) + 1) - y)
            if (k == current) {
                drawRect(CURRENT_MARK, Offset(x, y), size)
                drawRect(CURRENT_OUTLINE, Offset(x, y), size, style = Stroke(2 * px))
            } else {
                drawRect(MARK, Offset(x, y), size)
            }
        }
    }

    private fun drawCharts(scope: DrawScope, painter: ChartPainter) {
        val vl = geo.colLeft(c0)
        val vr = geo.colLeft(c1 + 1)
        val vt = geo.rowTop(r0)
        val vb = geo.rowTop(r1 + 1)
        for (c in sheet.charts) {
            val x = geo.colLeft(c.col) + c.offsetXPt
            val y = geo.rowTop(c.row) + c.offsetYPt
            if (x > vr || y > vb || x + c.widthPt < vl || y + c.heightPt < vt) continue
            painter.draw(scope, c.chart, x, y, c.widthPt, c.heightPt, px)
        }
    }

    private fun drawDiagrams(scope: DrawScope, painter: DiagramPainter, images: Map<ImageData, ImageBitmap>) {
        val vl = geo.colLeft(c0)
        val vr = geo.colLeft(c1 + 1)
        val vt = geo.rowTop(r0)
        val vb = geo.rowTop(r1 + 1)
        for (d in sheet.diagrams) {
            val x = geo.colLeft(d.col) + d.offsetXPt
            val y = geo.rowTop(d.row) + d.offsetYPt
            if (x > vr || y > vb || x + d.widthPt < vl || y + d.heightPt < vt) continue
            painter.draw(scope, d.diagram, x, y, d.widthPt, d.heightPt, images, px)
        }
    }

    private fun drawGrid(scope: DrawScope) {
        val nc = scope.drawContext.canvas.nativeCanvas
        val top = geo.rowTop(r0)
        val bottom = geo.rowTop(r1 + 1)
        val left = geo.colLeft(c0)
        val right = geo.colLeft(c1 + 1)
        val needed = ((c1 - c0 + 2) + (r1 - r0 + 2)) * 4
        if (dc.gridPts.size < needed) dc.gridPts = FloatArray(needed * 2)
        val pts = dc.gridPts
        var n = 0
        for (c in c0..c1 + 1) {
            if (c > 0 && geo.colWidth(c - 1) <= 0f) continue
            val x = geo.colLeft(c)
            pts[n++] = x; pts[n++] = top; pts[n++] = x; pts[n++] = bottom
        }
        for (r in r0..r1 + 1) {
            if (r > 0 && geo.rowHeight(r - 1) <= 0f) continue
            val y = geo.rowTop(r)
            pts[n++] = left; pts[n++] = y; pts[n++] = right; pts[n++] = y
        }
        val paint = dc.linePaint
        paint.color = 0xFFDADCE0.toInt()
        paint.strokeWidth = px
        paint.pathEffect = null
        if (n > 0) nc.drawLines(pts, 0, n, paint)
    }

    private fun drawFills(scope: DrawScope, merges: List<CellRange>) {
        val nc = scope.drawContext.canvas.nativeCanvas
        val paint = dc.fillPaint
        forCells(r0, r1, c0, c1) { r, c, cell ->
            val fill = cell.style.fill ?: return@forCells
            val k = SheetGeometry.key(r, c)
            if (k in geo.covered || geo.mergeAt.containsKey(k)) return@forCells
            paint.color = fill
            val x = geo.colLeft(c)
            val y = geo.rowTop(r)
            nc.drawRect(x, y, x + geo.colWidth(c), y + geo.rowHeight(r), paint)
        }
        for (i in merges.indices) {
            val m = merges[i]
            // A merged area hides the gridlines inside it.
            val fill = geo.cell(m.firstRow, m.firstCol)?.style?.fill ?: if (sheet.showGridLines) WHITE else null
            if (fill != null) {
                paint.color = fill
                val x = geo.colLeft(m.firstCol)
                val y = geo.rowTop(m.firstRow)
                nc.drawRect(x + px, y + px, geo.colLeft(m.lastCol + 1), geo.rowTop(m.lastRow + 1), paint)
            }
        }
    }

    /** Conditional-formatting data bars, inset in their cells, under the values. */
    private fun drawBars(scope: DrawScope) {
        val nc = scope.drawContext.canvas.nativeCanvas
        val barPaint = dc.barPaint
        val linePaint = dc.linePaint
        forCells(r0, r1, c0, c1) { r, c, cell ->
            val bar = cell.bar ?: return@forCells
            val k = SheetGeometry.key(r, c)
            if (k in geo.covered) return@forCells
            val w = geo.colWidth(c) - 2 * BAR_INSET
            val h = geo.rowHeight(r) - 2 * BAR_INSET
            if (w <= 0f || h <= 0f) return@forCells
            val left = geo.colLeft(c) + BAR_INSET
            val top = geo.rowTop(r) + BAR_INSET
            val a = left + w * bar.from
            val b = left + w * bar.to
            val x0 = min(a, b)
            val x1 = max(a, b)
            if (x1 - x0 > 0f) {
                if (bar.gradient) {
                    val shader = dc.barGradient(bar.color)
                    dc.shaderMatrix.setScale(b - a, 1f)
                    dc.shaderMatrix.postTranslate(a, 0f)
                    shader.setLocalMatrix(dc.shaderMatrix)
                    barPaint.shader = shader
                    nc.drawRect(x0, top, x1, top + h, barPaint)
                    barPaint.shader = null
                } else {
                    barPaint.color = bar.color
                    nc.drawRect(x0, top, x1, top + h, barPaint)
                }
                bar.border?.let {
                    linePaint.color = it
                    linePaint.strokeWidth = px
                    linePaint.pathEffect = null
                    nc.drawRect(x0, top, x1, top + h, linePaint)
                }
            }
            bar.axis?.let { f ->
                val x = left + w * f
                linePaint.color = bar.axisColor
                linePaint.strokeWidth = px
                linePaint.pathEffect = dc.dash(2 * px, 2 * px)
                nc.drawLine(x, geo.rowTop(r), x, geo.rowTop(r) + geo.rowHeight(r), linePaint)
                linePaint.pathEffect = null
            }
        }
    }

    private fun drawAllBorders(scope: DrawScope, merges: List<CellRange>) {
        val nc = scope.drawContext.canvas.nativeCanvas
        val paint = dc.linePaint
        // Batch solid borders by (color, width) into nativeCanvas.drawLines; coalesce collinear
        // horizontal borders per row and vertical borders per column so dense tables draw ~10x fewer lines.
        var solidCount = 0
        var curColor = 0
        var curWidth = -1f
        fun flushSolid() {
            if (solidCount == 0) return
            paint.color = curColor
            paint.strokeWidth = curWidth
            paint.pathEffect = null
            nc.drawLines(dc.borderPts, 0, solidCount, paint)
            solidCount = 0
        }
        fun emitBorder(b: BorderLine, ax: Float, ay: Float, bx: Float, by: Float) {
            val w = max(b.widthPt, px)
            if (b.dashed) {
                flushSolid()
                paint.color = b.color
                paint.strokeWidth = w
                paint.pathEffect = dc.dash(w * 3f, w * 2f)
                nc.drawLine(ax, ay, bx, by, paint)
            } else {
                if (solidCount > 0 && (b.color != curColor || w != curWidth)) flushSolid()
                curColor = b.color
                curWidth = w
                if (solidCount + 4 > dc.borderPts.size) dc.borderPts = dc.borderPts.copyOf(dc.borderPts.size * 2)
                val pts = dc.borderPts
                pts[solidCount++] = ax; pts[solidCount++] = ay; pts[solidCount++] = bx; pts[solidCount++] = by
            }
        }
        // Horizontal borders: coalesce adjacent cells in each row with identical top/bottom borders.
        for (r in r0..min(r1, geo.nRows - 1)) {
            val row = sheet.rows.getOrNull(r) ?: continue
            if (sheet.rowHeightsPt[r] <= 0f) continue
            val yTop = geo.rowTop(r)
            val yBot = geo.rowTop(r + 1)
            val cols = row.columns
            val cells = row.cells
            var i = cols.binarySearch(c0).let { if (it < 0) -it - 1 else it }
            var topB: BorderLine? = null; var topX1 = 0f; var topX2 = 0f
            var botB: BorderLine? = null; var botX1 = 0f; var botX2 = 0f
            while (i < cols.size && cols[i] <= c1) {
                val c = cols[i]
                val cell = cells[i]
                i++
                val k = SheetGeometry.key(r, c)
                if (k in geo.covered) continue
                val m = geo.mergeAt[k]
                val bd = cell.style.borders
                if (m != null) {
                    // Merged cells draw their own exact bounding box below.
                    topB?.let { emitBorder(it, topX1, yTop, topX2, yTop); topB = null }
                    botB?.let { emitBorder(it, botX1, yBot, botX2, yBot); botB = null }
                    val x1 = geo.colLeft(m.firstCol); val x2 = geo.colLeft(m.lastCol + 1)
                    val my1 = geo.rowTop(m.firstRow); val my2 = geo.rowTop(m.lastRow + 1)
                    bd.top?.let { emitBorder(it, x1, my1, x2, my1) }
                    bd.bottom?.let { emitBorder(it, x1, my2, x2, my2) }
                    bd.left?.let { emitBorder(it, x1, my1, x1, my2) }
                    bd.right?.let { emitBorder(it, x2, my1, x2, my2) }
                    continue
                }
                val x1 = geo.colLeft(c)
                val x2 = geo.colLeft(c + 1)
                val tb = bd.top
                if (tb != null && tb == topB && x1 == topX2) {
                    topX2 = x2
                } else {
                    topB?.let { emitBorder(it, topX1, yTop, topX2, yTop) }
                    topB = tb; topX1 = x1; topX2 = x2
                }
                val bb = bd.bottom
                if (bb != null && bb == botB && x1 == botX2) {
                    botX2 = x2
                } else {
                    botB?.let { emitBorder(it, botX1, yBot, botX2, yBot) }
                    botB = bb; botX1 = x1; botX2 = x2
                }
            }
            topB?.let { emitBorder(it, topX1, yTop, topX2, yTop) }
            botB?.let { emitBorder(it, botX1, yBot, botX2, yBot) }
        }
        // Vertical borders: coalesce adjacent rows in each visible column.
        for (c in c0..min(c1, geo.nCols - 1)) {
            if (geo.colWidth(c) <= 0f) continue
            val xL = geo.colLeft(c)
            val xR = geo.colLeft(c + 1)
            var lB: BorderLine? = null; var lY1 = 0f; var lY2 = 0f
            var rB: BorderLine? = null; var rY1 = 0f; var rY2 = 0f
            for (r in r0..min(r1, geo.nRows - 1)) {
                if (sheet.rowHeightsPt[r] <= 0f) continue
                val cell = sheet.rows.getOrNull(r)?.get(c)
                val k = SheetGeometry.key(r, c)
                val skip = cell == null || k in geo.covered || geo.mergeAt.containsKey(k)
                val y1 = geo.rowTop(r)
                val y2 = geo.rowTop(r + 1)
                val lb = if (skip) null else cell!!.style.borders.left
                if (lb != null && lb == lB && y1 == lY2) {
                    lY2 = y2
                } else {
                    lB?.let { emitBorder(it, xL, lY1, xL, lY2) }
                    lB = lb; lY1 = y1; lY2 = y2
                }
                val rb = if (skip) null else cell!!.style.borders.right
                if (rb != null && rb == rB && y1 == rY2) {
                    rY2 = y2
                } else {
                    rB?.let { emitBorder(it, xR, rY1, xR, rY2) }
                    rB = rb; rY1 = y1; rY2 = y2
                }
            }
            lB?.let { emitBorder(it, xL, lY1, xL, lY2) }
            rB?.let { emitBorder(it, xR, rY1, xR, rY2) }
        }
        for (i in merges.indices) {
            val m = merges[i]
            if (m.firstRow in r0..r1 && m.firstCol in c0..c1) continue
            val cell = geo.cell(m.firstRow, m.firstCol) ?: continue
            val bd = cell.style.borders
            val x1 = geo.colLeft(m.firstCol); val x2 = geo.colLeft(m.lastCol + 1)
            val y1 = geo.rowTop(m.firstRow); val y2 = geo.rowTop(m.lastRow + 1)
            bd.top?.let { emitBorder(it, x1, y1, x2, y1) }
            bd.bottom?.let { emitBorder(it, x1, y2, x2, y2) }
            bd.left?.let { emitBorder(it, x1, y1, x1, y2) }
            bd.right?.let { emitBorder(it, x2, y1, x2, y2) }
        }
        flushSolid()
        paint.pathEffect = null
    }

    /**
     * Draws cell text: visible columns plus at most one adjacent offscreen cell per side when the
     * edge column is empty (overflow). Single-line cells draw directly via native Paint (no
     * TextMeasurer/StaticLayout per cell); wrapped/multiline cells use [measurer].
     */
    private fun drawAllText(scope: DrawScope, merges: List<CellRange>) {
        val nc = scope.drawContext.canvas.nativeCanvas
        var wrapped: ArrayList<Triple<Int, Int, Pair<SheetCell, CellRange?>>>? = null
        nc.save()
        nc.scale(1f / U, 1f / U)
        fun emit(r: Int, c: Int, cell: SheetCell, merge: CellRange?) {
            // A number never goes on to a second line.
            val wrap = (cell.style.wrap || cell.style.hAlign == CellHAlign.JUSTIFY) && cell.kind != CellKind.NUMBER || '\n' in cell.text
            if (wrap) {
                (wrapped ?: ArrayList<Triple<Int, Int, Pair<SheetCell, CellRange?>>>().also { wrapped = it })
                    .add(Triple(r, c, cell to merge))
            } else {
                drawSingleLineText(nc, r, c, cell, merge)
            }
        }
        val minOverflowCol = max(textCols.first, c0 - 30)
        val maxOverflowCol = min(textCols.last, c1 + 30)
        for (r in r0..min(r1, geo.nRows - 1)) {
            val row = sheet.rows.getOrNull(r) ?: continue
            if (sheet.rowHeightsPt[r] <= 0f) continue
            val cols = row.columns
            val cells = row.cells
            val startIdx = cols.binarySearch(c0).let { if (it < 0) -it - 1 else it }
            // Check nearest non-empty cell left of c0 ONLY if c0 itself is empty (can overflow right).
            if (c0 > minOverflowCol && geo.isEmpty(r, c0) && startIdx > 0) {
                val lc = cols[startIdx - 1]
                if (lc >= minOverflowCol) {
                    val cell = cells[startIdx - 1]
                    val k = SheetGeometry.key(r, lc)
                    if (cell.kind != CellKind.EMPTY && cell.bar?.hideValue != true && k !in geo.covered && !geo.mergeAt.containsKey(k)) {
                        emit(r, lc, cell, null)
                    }
                }
            }
            var i = startIdx
            while (i < cols.size && cols[i] <= c1) {
                val c = cols[i]
                val cell = cells[i]
                val k = SheetGeometry.key(r, c)
                if (cell.kind != CellKind.EMPTY && cell.bar?.hideValue != true && k !in geo.covered && !geo.mergeAt.containsKey(k)) {
                    emit(r, c, cell, null)
                }
                i++
            }
            // Check nearest non-empty cell right of c1 ONLY if c1 itself is empty (can overflow left).
            if (c1 < maxOverflowCol && geo.isEmpty(r, c1) && i < cols.size) {
                val rc = cols[i]
                if (rc <= maxOverflowCol) {
                    val cell = cells[i]
                    val k = SheetGeometry.key(r, rc)
                    if (cell.kind != CellKind.EMPTY && cell.bar?.hideValue != true && k !in geo.covered && !geo.mergeAt.containsKey(k)) {
                        emit(r, rc, cell, null)
                    }
                }
            }
        }
        for (i in merges.indices) {
            val m = merges[i]
            val cell = geo.cell(m.firstRow, m.firstCol) ?: continue
            if (cell.kind != CellKind.EMPTY) emit(m.firstRow, m.firstCol, cell, m)
        }
        nc.restore()
        wrapped?.let { list ->
            for (i in list.indices) {
                val (r, c, pair) = list[i]
                drawWrappedCellText(scope, r, c, pair.first, pair.second)
            }
        }
    }

    private var lastTextStyle: CellStyle? = null
    private var lastTextLinked = false
    private var lastTextColor = 1
    private var lastTextH = 0f
    private var lastBaseOff = 0f
    private var lastMaxCharW = 0f

    /** Fast single-line cell draw in U-scaled nativeCanvas coordinates (skips measureText when guaranteed to fit). */
    private fun drawSingleLineText(nc: android.graphics.Canvas, r: Int, c: Int, cell: SheetCell, merge: CellRange?) {
        val st = cell.style
        val x = geo.colLeft(c)
        val y = geo.rowTop(r)
        val w = geo.colLeft((merge?.lastCol ?: c) + 1) - x
        val h = geo.rowTop((merge?.lastRow ?: r) + 1) - y
        if (w <= 0f || h <= 0f) return
        val linked = geo.linkAt(r, c) != null
        val color = cell.formatColor ?: st.color?.takeUnless { linked && it == BLACK } ?: if (linked) LINK_BLUE else BLACK
        val paint = dc.textPaint
        if (st !== lastTextStyle || linked != lastTextLinked) {
            val font = dc.font(st.fontName)
            paint.textSize = st.fontSizePt * U
            paint.typeface = dc.typeface(font.family, st.bold, st.italic)
            paint.textScaleX = font.scaleX
            paint.isUnderlineText = st.underline || linked
            paint.isStrikeThruText = st.strike
            paint.getFontMetrics(dc.fm)
            lastTextH = (dc.fm.descent - dc.fm.ascent) / U
            lastBaseOff = -dc.fm.ascent / U
            // Conservative upper bound per glyph (Latin/Vietnamese; CJK/emoji fall through to measureText).
            lastMaxCharW = st.fontSizePt * font.scaleX * (if (st.bold) 0.85f else 0.78f)
            lastTextStyle = st
            lastTextLinked = linked
        }
        if (color != lastTextColor) {
            paint.color = color
            lastTextColor = color
        }

        val inner = (w - 2 * PAD_PT).coerceAtLeast(1f)
        val textH = lastTextH
        val align = when (st.hAlign) {
            CellHAlign.GENERAL -> when (cell.kind) {
                CellKind.NUMBER -> CellHAlign.RIGHT
                CellKind.BOOLEAN, CellKind.ERROR -> CellHAlign.CENTER
                else -> CellHAlign.LEFT
            }
            else -> st.hAlign
        }
        val indent = st.indent * 9f
        val topY = when (st.vAlign) {
            VAlign.TOP -> y + 1f
            VAlign.CENTER -> y + (h - textH) / 2
            VAlign.BOTTOM -> y + h - textH - 1f
        }
        val baseY = topY + lastBaseOff
        var text = cell.text

        // Fast path: when guaranteed to fit horizontally (and not FILL), draw with Paint.Align and zero measureText().
        val avail = inner - indent
        if (align != CellHAlign.FILL && text.length * lastMaxCharW <= avail && topY >= y + px && topY + textH <= y + h && isLatin(text)) {
            when (align) {
                CellHAlign.RIGHT -> {
                    paint.textAlign = android.graphics.Paint.Align.RIGHT
                    nc.drawText(text, (x + w - PAD_PT - indent) * U, baseY * U, paint)
                }
                CellHAlign.CENTER, CellHAlign.CENTER_CONTINUOUS -> {
                    paint.textAlign = android.graphics.Paint.Align.CENTER
                    nc.drawText(text, (x + w * 0.5f) * U, baseY * U, paint)
                }
                else -> {
                    paint.textAlign = android.graphics.Paint.Align.LEFT
                    nc.drawText(text, (x + PAD_PT + indent) * U, baseY * U, paint)
                }
            }
            return
        }

        paint.textAlign = android.graphics.Paint.Align.LEFT
        val cellKey = SheetGeometry.key(r, c)
        var textW = dc.widthCache.getOrPut(cellKey) { paint.measureText(text) / U }
        var left = x
        var right = x + w
        if (textW > inner) {
            if (cell.kind == CellKind.NUMBER) {
                text = dc.fittedCache.getOrPut(cellKey) {
                    val width = dc.numberWidth(st)
                    cell.fitted { width(it) / U <= inner } ?: run {
                        val one = (paint.measureText("#") / U).coerceAtLeast(1f)
                        "#".repeat(max(1, floor(inner / one).toInt()))
                    }
                }
                textW = paint.measureText(text) / U
            } else if (merge == null) {
                val need = textW + 2 * PAD_PT
                when (align) {
                    CellHAlign.RIGHT -> {
                        var cc = c - 1
                        while (cc >= 0 && right - left < need && geo.isEmpty(r, cc)) left = geo.colLeft(cc--)
                    }
                    CellHAlign.CENTER, CellHAlign.CENTER_CONTINUOUS -> {
                        var l = c - 1
                        var rr = c + 1
                        var steps = 0
                        while (right - left < need && steps++ < 60) {
                            var grew = false
                            if (geo.isEmpty(r, rr)) {
                                right = geo.colLeft(++rr)
                                grew = true
                            }
                            if (l >= 0 && geo.isEmpty(r, l)) {
                                left = geo.colLeft(l--)
                                grew = true
                            }
                            if (!grew) break
                        }
                    }
                    else -> {
                        var cc = c + 1
                        while (right - left < need && cc < c + 200 && geo.isEmpty(r, cc)) right = geo.colLeft(++cc)
                    }
                }
            }
        }
        val tx = when (align) {
            CellHAlign.RIGHT -> right - PAD_PT - textW - indent
            CellHAlign.CENTER, CellHAlign.CENTER_CONTINUOUS -> left + (right - left - textW) / 2
            else -> left + PAD_PT + indent
        }
        val needsClip = tx < left + px || tx + textW > right || topY < y + px || topY + textH > y + h
        if (needsClip) {
            nc.save()
            nc.clipRect((left + px) * U, (y + px) * U, right * U, (y + h) * U)
        }
        if (align == CellHAlign.FILL && textW > 0f) {
            var xx = x + PAD_PT
            while (xx + textW <= x + w - PAD_PT + 0.01f) {
                nc.drawText(text, xx * U, baseY * U, paint)
                xx += textW
            }
        } else {
            nc.drawText(text, tx * U, baseY * U, paint)
        }
        if (needsClip) nc.restore()
    }

    /** True when all code units are Latin/Vietnamese/symbols (not wide CJK or surrogate emoji). */
    private fun isLatin(s: String): Boolean {
        for (i in s.indices) if (s[i].code >= 0x2E80) return false
        return true
    }

    private fun textStyle(st: CellStyle, color: Int?, linked: Boolean): TextStyle {
        val font = OfficeFonts.resolve(st.fontName ?: "Calibri")
        val decorations = listOfNotNull(
            if (st.underline || linked) TextDecoration.Underline else null,
            if (st.strike) TextDecoration.LineThrough else null,
        )
        return TextStyle(
            // A link in the default black shows blue, as Excel's Hyperlink style does.
            color = Color(color ?: st.color?.takeUnless { linked && it == BLACK } ?: if (linked) LINK_BLUE else BLACK),
            fontSize = st.fontSizePt.sp,
            fontFamily = font.family,
            fontWeight = if (st.bold) FontWeight.Bold else FontWeight.Normal,
            fontStyle = if (st.italic) FontStyle.Italic else FontStyle.Normal,
            textDecoration = if (decorations.isEmpty()) null else TextDecoration.combine(decorations),
            textGeometricTransform = if (font.scaleX != 1f) TextGeometricTransform(scaleX = font.scaleX) else null,
            textAlign = when (st.hAlign) {
                CellHAlign.CENTER, CellHAlign.CENTER_CONTINUOUS -> TextAlign.Center
                CellHAlign.RIGHT -> TextAlign.Right
                CellHAlign.JUSTIFY -> TextAlign.Justify
                else -> TextAlign.Left
            },
        )
    }

    private fun drawPictures(scope: DrawScope, images: Map<ImageData, ImageBitmap>) = with(scope) {
        val vl = geo.colLeft(c0)
        val vr = geo.colLeft(c1 + 1)
        val vt = geo.rowTop(r0)
        val vb = geo.rowTop(r1 + 1)
        for (img in sheet.images) {
            val x = geo.colLeft(img.col) + img.offsetXPt
            val y = geo.rowTop(img.row) + img.offsetYPt
            if (x > vr || y > vb || x + img.widthPt < vl || y + img.heightPt < vt) continue
            val bmp = images[img.image]
            if (bmp != null) drawImageRect(bmp, x, y, img.widthPt, img.heightPt) else drawMissingImage(x, y, img.widthPt, img.heightPt, px)
        }
    }

    private fun drawWrappedCellText(scope: DrawScope, r: Int, c: Int, cell: SheetCell, merge: CellRange?): Unit = with(scope) {
        val st = cell.style
        val linked = geo.linkAt(r, c) != null
        val x = geo.colLeft(c)
        val y = geo.rowTop(r)
        val w = geo.colLeft((merge?.lastCol ?: c) + 1) - x
        val h = geo.rowTop((merge?.lastRow ?: r) + 1) - y
        if (w <= 0f || h <= 0f) return
        val wrap = st.wrap || st.hAlign == CellHAlign.JUSTIFY
        val inner = (w - 2 * PAD_PT).coerceAtLeast(1f)
        val key = SheetGeometry.key(r, c)
        val layout = dc.wrapCache.getOrPut(key) {
            measurer.measure(
                cell.text,
                textStyle(st, cell.formatColor, linked),
                softWrap = wrap,
                maxLines = Int.MAX_VALUE,
                constraints = if (wrap) Constraints.fixedWidth((inner * U).roundToInt()) else Constraints(),
            )
        }
        val textW = layout.size.width / U
        val textH = layout.size.height / U
        val align = when (st.hAlign) {
            CellHAlign.GENERAL -> when (cell.kind) {
                CellKind.NUMBER -> CellHAlign.RIGHT
                CellKind.BOOLEAN, CellKind.ERROR -> CellHAlign.CENTER
                else -> CellHAlign.LEFT
            }
            else -> st.hAlign
        }
        val indent = st.indent * 9f
        val tx = when (align) {
            CellHAlign.RIGHT -> x + w - PAD_PT - textW - indent
            CellHAlign.CENTER, CellHAlign.CENTER_CONTINUOUS -> if (wrap) x + PAD_PT else x + (w - textW) / 2
            CellHAlign.JUSTIFY -> x + PAD_PT
            else -> x + PAD_PT + indent
        }
        val ty = when (st.vAlign) {
            VAlign.TOP -> y + 1f
            VAlign.CENTER -> y + (h - textH) / 2
            VAlign.BOTTOM -> y + h - textH - 1f
        }
        clipRect(x + px, y + px, x + w, y + h) {
            translate(tx, ty) { scale(1f / U, 1f / U, Offset.Zero) { drawText(layout) } }
        }
    }

    companion object {
        const val WHITE = 0xFFFFFFFF.toInt()
    }
}

private fun DrawScope.drawHeaders(
    geo: SheetGeometry,
    dc: SheetDrawCache,
    hdrW: Float,
    hdrH: Float,
    viewW: Float,
    viewH: Float,
    scrollX: Float,
    scrollY: Float,
    r0: Int,
    r1: Int,
    c0: Int,
    c1: Int,
    frozenRows: Int,
    frozenCols: Int,
    px: Float,
) {
    val nc = drawContext.canvas.nativeCanvas
    val fill = dc.fillPaint
    val line = dc.linePaint
    val text = dc.headerPaint
    text.textAlign = android.graphics.Paint.Align.CENTER
    text.getFontMetrics(dc.fm)
    val textH = (dc.fm.descent - dc.fm.ascent) / U
    val baseOff = -dc.fm.ascent / U

    fill.color = 0xFFF3F3F3.toInt()
    nc.drawRect(0f, 0f, hdrW + viewW, hdrH, fill)
    nc.drawRect(0f, 0f, hdrW, hdrH + viewH, fill)
    line.color = 0xFFC8C8C8.toInt()
    line.strokeWidth = px
    line.pathEffect = null

    val fw = geo.colLeft(frozenCols)
    val fh = geo.rowTop(frozenRows)

    fun drawColPart(cols: IntRange, dx: Float, left: Float, right: Float) {
        if (cols.isEmpty() || right <= left) return
        nc.save()
        nc.clipRect(hdrW + left, 0f, hdrW + right, hdrH)
        for (c in cols) {
            val w = geo.colWidth(c)
            if (w <= 0f) continue
            val x = hdrW + geo.colLeft(c) - dx
            nc.drawLine(x, 0f, x, hdrH, line)
        }
        nc.scale(1f / U, 1f / U)
        val by = ((hdrH - textH) / 2f + baseOff) * U
        for (c in cols) {
            val w = geo.colWidth(c)
            if (w <= 0f) continue
            val lbl = dc.colName(c)
            if (lbl.length * 6.5f < w) {
                val x = hdrW + geo.colLeft(c) - dx
                nc.drawText(lbl, (x + w * 0.5f) * U, by, text)
            }
        }
        nc.restore()
    }

    fun drawRowPart(rows: IntRange, dy: Float, top: Float, bottom: Float) {
        if (rows.isEmpty() || bottom <= top) return
        nc.save()
        nc.clipRect(0f, hdrH + top, hdrW, hdrH + bottom)
        for (r in rows) {
            val h = geo.rowHeight(r)
            if (h <= 0f) continue
            val y = hdrH + geo.rowTop(r) - dy
            nc.drawLine(0f, y, hdrW, y, line)
        }
        nc.scale(1f / U, 1f / U)
        val cx = hdrW * 0.5f * U
        for (r in rows) {
            val h = geo.rowHeight(r)
            if (h <= 0f || textH > h + 2f) continue
            val y = hdrH + geo.rowTop(r) - dy
            nc.drawText((r + 1).toString(), cx, (y + (h - textH) / 2f + baseOff) * U, text)
        }
        nc.restore()
    }

    drawColPart(0 until frozenCols, 0f, 0f, fw)
    drawColPart(c0..c1, scrollX, fw, viewW)
    drawRowPart(0 until frozenRows, 0f, 0f, fh)
    drawRowPart(r0..r1, scrollY, fh, viewH)

    nc.drawLine(0f, hdrH, hdrW + viewW, hdrH, line)
    nc.drawLine(hdrW, 0f, hdrW, hdrH + viewH, line)
    val tri = dc.triPath
    tri.rewind()
    tri.moveTo(hdrW - 2f, 2f)
    tri.lineTo(hdrW - 2f, hdrH - 2f)
    tri.lineTo(hdrW - hdrH + 4f, hdrH - 2f)
    tri.close()
    fill.color = 0xFFBDBDBD.toInt()
    nc.drawPath(tri, fill)
}

/** Space between a data bar and its cell's edges, in points. */
private const val BAR_INSET = 1.5f

/** Excel's line between frozen and scrolling cells. */
private val FREEZE_LINE = Color(0xFF7A7A7A)

/** A frozen pane may take at most this share of the view; a larger one scrolls. */
private const val MAX_FROZEN = 0.6f

private fun columnName(c: Int): String {
    var n = c + 1
    val sb = StringBuilder()
    while (n > 0) {
        val m = (n - 1) % 26
        sb.append('A' + m)
        n = (n - 1) / 26
    }
    return sb.reverse().toString()
}
