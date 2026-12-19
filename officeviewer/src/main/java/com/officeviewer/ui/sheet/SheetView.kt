package com.officeviewer.ui.sheet

import androidx.compose.ui.geometry.Rect
import androidx.compose.ui.hapticfeedback.HapticFeedbackType
import androidx.compose.ui.layout.LayoutCoordinates
import androidx.compose.ui.layout.onGloballyPositioned
import androidx.compose.ui.platform.LocalHapticFeedback
import com.officeviewer.ui.Handle
import com.officeviewer.ui.SelectionTarget
import com.officeviewer.ui.SelectionToolbar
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
import androidx.compose.foundation.clickable
import androidx.compose.foundation.gestures.awaitEachGesture
import androidx.compose.foundation.gestures.awaitFirstDown
import androidx.compose.foundation.gestures.calculateCentroid
import androidx.compose.foundation.gestures.calculatePan
import androidx.compose.foundation.gestures.calculateZoom
import androidx.compose.foundation.horizontalScroll
import androidx.compose.foundation.layout.Box
import androidx.compose.foundation.layout.Column
import androidx.compose.foundation.layout.Row
import androidx.compose.foundation.layout.fillMaxHeight
import androidx.compose.foundation.layout.fillMaxWidth
import androidx.compose.foundation.layout.height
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
import androidx.compose.ui.Alignment
import androidx.compose.ui.Modifier
import androidx.compose.ui.draw.clipToBounds
import androidx.compose.ui.geometry.Offset
import androidx.compose.ui.geometry.Size
import androidx.compose.ui.geometry.isSpecified
import androidx.compose.ui.graphics.Brush
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.graphics.ImageBitmap
import androidx.compose.ui.graphics.Path
import androidx.compose.ui.graphics.PathEffect
import androidx.compose.ui.graphics.drawscope.DrawScope
import androidx.compose.ui.graphics.drawscope.clipRect
import androidx.compose.ui.graphics.drawscope.scale
import androidx.compose.ui.graphics.drawscope.translate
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
import androidx.compose.ui.graphics.drawscope.Stroke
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
import com.officeviewer.model.CellRange
import com.officeviewer.model.CellStyle
import com.officeviewer.model.ImageData
import com.officeviewer.model.Sheet
import com.officeviewer.model.SheetCell
import com.officeviewer.model.SheetComment
import com.officeviewer.model.VAlign
import com.officeviewer.model.Workbook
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
internal fun WorkbookView(book: Workbook, modifier: Modifier = Modifier, find: OfficeFindState? = null) {
    // Keyed by the sheet names, so the sheet shown stays when a preview is replaced by the full workbook.
    var index by rememberSaveable(book.sheets.map { it.name }) { mutableIntStateOf(book.activeSheet.coerceIn(0, max(0, book.sheets.size - 1))) }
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
                    SheetCanvas(
                        sheet,
                        Modifier.fillMaxWidth().fillMaxHeight(),
                        marks,
                        current = current?.takeIf { it.sheet == index },
                        focus = shownFocus,
                        selected = picked ?: commentCell?.let { (r, c) -> CellMatch(index, r, c) } ?: shownFocus?.takeIf { it !== current },
                        onLink = { commentCell = null; follow(it) },
                        picked = picked,
                        onPick = { cell ->
                            if (cell != null) commentCell = null
                            picked = cell?.let { (r, c) -> CellMatch(index, r, c) }
                        },
                        commentCell = commentCell,
                        onComment = { commentCell = it },
                    )
                }
                if (openComments.isNotEmpty() && commentCell != null) {
                    val (r, c) = commentCell!!
                    val ref = "${columnName(c)}${r + 1}"
                    CommentPanel(
                        title = if (openComments.size == 1) "Bình luận · $ref" else "Bình luận · $ref (${openComments.size})",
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
    private val cellLinks = HashMap<Long, LinkTarget>()
    private val rangeLinks = ArrayList<SheetLink>()
    /** Cells (keyed by merge-start) that have at least one comment, for drawing markers and hit testing. */
    val commentedCells = HashSet<Long>()

    init {
        for (l in sheet.links) {
            val r = l.range
            if (r.firstRow == r.lastRow && r.firstCol == r.lastCol) cellLinks.putIfAbsent(key(r.firstRow, r.firstCol), l.target) else rangeLinks.add(l)
        }
        var cells = 0
        for (m in sheet.merges) {
            mergeAt[key(m.firstRow, m.firstCol)] = m
            for (r in m.firstRow..m.lastRow) {
                for (c in m.firstCol..m.lastCol) {
                    if (r != m.firstRow || c != m.firstCol) covered.add(key(r, c))
                    if (++cells > 500_000) break
                }
            }
        }
        for (cm in sheet.comments) {
            val (r, c) = mergeStart(cm.row, cm.col)
            commentedCells.add(key(r, c))
        }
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
        fun key(r: Int, c: Int): Long = (r.toLong() shl 16) or c.toLong()
    }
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
) {
    val follow by rememberUpdatedState(onLink)
    val pick by rememberUpdatedState(onPick)
    val pickedNow by rememberUpdatedState(picked)
    val showComment by rememberUpdatedState(onComment)
    val commentNow by rememberUpdatedState(commentCell)
    val density = LocalDensity.current.density
    val resolver = LocalFontFamilyResolver.current
    val measurer = remember(resolver) { TextMeasurer(resolver, Density(U, 1f), LayoutDirection.Ltr, 0) }
    val geo = remember(sheet) { SheetGeometry(sheet) }
    val cache = remember(sheet) {
        object : LinkedHashMap<Long, TextLayoutResult>(256, 0.75f, true) {
            override fun removeEldestEntry(eldest: MutableMap.MutableEntry<Long, TextLayoutResult>?) = size > 4000
        }
    }
    val headerCache = remember { HashMap<String, TextLayoutResult>() }
    val chartPainter = remember(measurer) { ChartPainter(measurer, U) }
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
    // The toolbar waits until scrolling and zooming stop.
    var moving by remember { mutableStateOf(false) }
    LaunchedEffect(scrollX, scrollY, zoom) {
        moving = true
        delay(200)
        moving = false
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
                        if (!multi) {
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
                val (r, c) = cellUnder(pos, size.width.toFloat(), size.height.toFloat()) ?: return@tapWhere false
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
                        SheetPainter(geo, measurer, cache, px, rows.first, rows.last, cols.first, cols.last, if (fc > 0) textCols else 0..Int.MAX_VALUE)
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
            drawHeaders(geo, measurer, headerCache, hdrW, hdrH, viewW, viewH, scrollX, scrollY, r0, r1, c0, c1, fr, fc, px)
        }
    }
}

private class SheetPainter(
    val geo: SheetGeometry,
    val measurer: TextMeasurer,
    val cache: MutableMap<Long, TextLayoutResult>,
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
        val merges = sheet.merges.filter { it.lastRow >= r0 && it.firstRow <= r1 && it.lastCol >= c0 && it.firstCol <= c1 }
        if (sheet.showGridLines) drawGrid(scope)
        drawFills(scope, merges)
        drawBars(scope)
        // Text, including text overflowing in from cells just outside the view.
        forCells(r0, r1, max(textCols.first, c0 - 30), min(textCols.last, c1 + 30)) { r, c, cell ->
            val k = SheetGeometry.key(r, c)
            if (cell.kind != CellKind.EMPTY && cell.bar?.hideValue != true && k !in geo.covered && !geo.mergeAt.containsKey(k)) {
                drawCellText(scope, r, c, cell, null)
            }
        }
        for (m in merges) {
            val cell = geo.cell(m.firstRow, m.firstCol) ?: continue
            if (cell.kind != CellKind.EMPTY) drawCellText(scope, m.firstRow, m.firstCol, cell, m)
        }
        forCells(r0, r1, c0, c1) { r, c, cell ->
            val k = SheetGeometry.key(r, c)
            if (k in geo.covered) return@forCells
            val m = geo.mergeAt[k]
            drawBorders(
                scope, cell.style, geo.colLeft(c), geo.rowTop(r),
                geo.colLeft((m?.lastCol ?: c) + 1), geo.rowTop((m?.lastRow ?: r) + 1),
            )
        }
        for (m in merges) {
            if (m.firstRow in r0..r1 && m.firstCol in c0..c1) continue
            val cell = geo.cell(m.firstRow, m.firstCol) ?: continue
            drawBorders(scope, cell.style, geo.colLeft(m.firstCol), geo.rowTop(m.firstRow), geo.colLeft(m.lastCol + 1), geo.rowTop(m.lastRow + 1))
        }
        if (marks.isNotEmpty()) drawMarks(scope, marks, focus?.let { SheetGeometry.key(it.row, it.col) })
        if (geo.commentedCells.isNotEmpty()) drawComments(scope)
        selected?.let { drawSelection(scope, it) }
        drawPictures(scope, images)
        drawCharts(scope, charts)
        drawDiagrams(scope, diagrams, images)
    }

    /** Red corner triangle on cells with comments, as in Excel. */
    private fun drawComments(scope: DrawScope) = with(scope) {
        val path = Path()
        for (k in geo.commentedCells) {
            val r = (k ushr 16).toInt()
            val c = (k and 0xFFFF).toInt()
            val m = geo.mergeAt[k]
            val lastRow = m?.lastRow ?: r
            val lastCol = m?.lastCol ?: c
            if (lastRow < r0 || r > r1 || lastCol < c0 || c > c1) continue
            val cellW = geo.colLeft(lastCol + 1) - geo.colLeft(c)
            val cellH = geo.rowTop(lastRow + 1) - geo.rowTop(r)
            if (cellW <= 0f || cellH <= 0f) continue
            val right = geo.colLeft(lastCol + 1)
            val top = geo.rowTop(r)
            val tri = min(4.5f, min(cellW, cellH) * 0.45f).coerceAtLeast(2.5f)
            path.reset()
            path.moveTo(right - tri, top)
            path.lineTo(right, top)
            path.lineTo(right, top + tri)
            path.close()
            drawPath(path, COMMENT_TRIANGLE)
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

    private fun drawGrid(scope: DrawScope) = with(scope) {
        val grid = Color(0xFFDADCE0)
        val top = geo.rowTop(r0)
        val bottom = geo.rowTop(r1 + 1)
        val left = geo.colLeft(c0)
        val right = geo.colLeft(c1 + 1)
        for (c in c0..c1 + 1) {
            if (c > 0 && geo.colWidth(c - 1) <= 0f) continue
            val x = geo.colLeft(c)
            drawLine(grid, Offset(x, top), Offset(x, bottom), px)
        }
        for (r in r0..r1 + 1) {
            if (r > 0 && geo.rowHeight(r - 1) <= 0f) continue
            val y = geo.rowTop(r)
            drawLine(grid, Offset(left, y), Offset(right, y), px)
        }
    }

    private fun drawFills(scope: DrawScope, merges: List<CellRange>) = with(scope) {
        forCells(r0, r1, c0, c1) { r, c, cell ->
            val fill = cell.style.fill ?: return@forCells
            val k = SheetGeometry.key(r, c)
            if (k in geo.covered || geo.mergeAt.containsKey(k)) return@forCells
            drawRect(Color(fill), Offset(geo.colLeft(c), geo.rowTop(r)), Size(geo.colWidth(c), geo.rowHeight(r)))
        }
        for (m in merges) {
            // A merged area hides the gridlines inside it.
            val fill = geo.cell(m.firstRow, m.firstCol)?.style?.fill ?: if (sheet.showGridLines) WHITE else null
            if (fill != null) {
                val x = geo.colLeft(m.firstCol)
                val y = geo.rowTop(m.firstRow)
                drawRect(Color(fill), Offset(x + px, y + px), Size(geo.colLeft(m.lastCol + 1) - x - px, geo.rowTop(m.lastRow + 1) - y - px))
            }
        }
    }

    /** Conditional-formatting data bars, inset in their cells, under the values. */
    private fun drawBars(scope: DrawScope) = with(scope) {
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
                val solid = Color(bar.color)
                if (bar.gradient) {
                    // Excel's gradient bar fades from the start of the bar to nearly white.
                    val faded = Color(Colors.mix(bar.color, Colors.WHITE, 0.12f))
                    drawRect(Brush.horizontalGradient(listOf(solid, faded), startX = a, endX = b), Offset(x0, top), Size(x1 - x0, h))
                } else {
                    drawRect(solid, Offset(x0, top), Size(x1 - x0, h))
                }
                bar.border?.let { drawRect(Color(it), Offset(x0, top), Size(x1 - x0, h), style = Stroke(px)) }
            }
            bar.axis?.let { f ->
                val x = left + w * f
                drawLine(
                    Color(bar.axisColor), Offset(x, geo.rowTop(r)), Offset(x, geo.rowTop(r) + geo.rowHeight(r)), px,
                    pathEffect = PathEffect.dashPathEffect(floatArrayOf(2 * px, 2 * px)),
                )
            }
        }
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

    private fun drawBorders(scope: DrawScope, st: CellStyle, x1: Float, y1: Float, x2: Float, y2: Float) = with(scope) {
        fun line(b: BorderLine?, ax: Float, ay: Float, bx: Float, by: Float) {
            if (b == null) return
            val w = max(b.widthPt, px)
            drawLine(
                Color(b.color), Offset(ax, ay), Offset(bx, by), w,
                pathEffect = if (b.dashed) PathEffect.dashPathEffect(floatArrayOf(w * 3, w * 2)) else null,
            )
        }
        val bd = st.borders
        line(bd.top, x1, y1, x2, y1)
        line(bd.bottom, x1, y2, x2, y2)
        line(bd.left, x1, y1, x1, y2)
        line(bd.right, x2, y1, x2, y2)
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

    private fun drawCellText(scope: DrawScope, r: Int, c: Int, cell: SheetCell, merge: CellRange?): Unit = with(scope) {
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
        var layout = cache.getOrPut(key) {
            measurer.measure(
                cell.text,
                textStyle(st, cell.formatColor, linked),
                softWrap = wrap,
                maxLines = if (wrap) Int.MAX_VALUE else 1,
                constraints = if (wrap) Constraints.fixedWidth((inner * U).roundToInt()) else Constraints(),
            )
        }
        var textW = layout.size.width / U
        val textH = layout.size.height / U
        val align = when (st.hAlign) {
            CellHAlign.GENERAL -> when (cell.kind) {
                CellKind.NUMBER -> CellHAlign.RIGHT
                CellKind.BOOLEAN, CellKind.ERROR -> CellHAlign.CENTER
                else -> CellHAlign.LEFT
            }
            else -> st.hAlign
        }
        var left = x
        var right = x + w
        if (!wrap && textW > inner) {
            if (cell.kind == CellKind.NUMBER) {
                // Numbers never overflow: Excel fills the cell with #.
                layout = cache.getOrPut(key xor (1L shl 62)) {
                    val one = measurer.measure("#", textStyle(st, cell.formatColor, linked)).size.width / U
                    measurer.measure("#".repeat(max(1, floor(inner / one).toInt())), textStyle(st, cell.formatColor, linked))
                }
                textW = layout.size.width / U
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
        val indent = st.indent * 9f
        val tx = when (align) {
            CellHAlign.RIGHT -> right - PAD_PT - textW - indent
            CellHAlign.CENTER, CellHAlign.CENTER_CONTINUOUS -> if (wrap) x + PAD_PT else left + (right - left - textW) / 2
            CellHAlign.JUSTIFY -> x + PAD_PT
            else -> left + PAD_PT + indent
        }
        val ty = when (st.vAlign) {
            VAlign.TOP -> y + 1f
            VAlign.CENTER -> y + (h - textH) / 2
            VAlign.BOTTOM -> y + h - textH - 1f
        }
        val drawn = layout
        clipRect(left + px, y + px, right, y + h) {
            if (align == CellHAlign.FILL && textW > 0f && !wrap) {
                var xx = x + PAD_PT
                while (xx + textW <= x + w - PAD_PT + 0.01f) {
                    translate(xx, ty) { scale(1f / U, 1f / U, Offset.Zero) { drawText(drawn) } }
                    xx += textW
                }
            } else {
                translate(tx, ty) { scale(1f / U, 1f / U, Offset.Zero) { drawText(drawn) } }
            }
        }
    }

    companion object {
        const val WHITE = 0xFFFFFFFF.toInt()
    }
}

private fun DrawScope.drawHeaders(
    geo: SheetGeometry,
    measurer: TextMeasurer,
    cache: MutableMap<String, TextLayoutResult>,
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
    val bg = Color(0xFFF3F3F3)
    val line = Color(0xFFC8C8C8)
    val style = TextStyle(color = Color(0xFF404040), fontSize = 10.sp, fontFamily = FontFamily.SansSerif)
    fun label(t: String) = cache.getOrPut(t) { measurer.measure(t, style) }

    drawRect(bg, Offset.Zero, Size(hdrW + viewW, hdrH))
    drawRect(bg, Offset.Zero, Size(hdrW, hdrH + viewH))
    val fw = geo.colLeft(frozenCols)
    val fh = geo.rowTop(frozenRows)
    // Frozen columns, then those that scroll, each in its own part of the header.
    for ((cols, dx, left, right) in listOf(Quad(0 until frozenCols, 0f, 0f, fw), Quad(c0..c1, scrollX, fw, viewW))) clipRect(hdrW + left, 0f, hdrW + right, hdrH) {
        for (c in cols) {
            val w = geo.colWidth(c)
            if (w <= 0f) continue
            val x = hdrW + geo.colLeft(c) - dx
            drawLine(line, Offset(x, 0f), Offset(x, hdrH), px)
            val t = label(columnName(c))
            if (t.size.width / U < w) {
                translate(x + (w - t.size.width / U) / 2, (hdrH - t.size.height / U) / 2) {
                    scale(1f / U, 1f / U, Offset.Zero) { drawText(t) }
                }
            }
        }
    }
    for ((rows, dy, top, bottom) in listOf(Quad(0 until frozenRows, 0f, 0f, fh), Quad(r0..r1, scrollY, fh, viewH))) clipRect(0f, hdrH + top, hdrW, hdrH + bottom) {
        for (r in rows) {
            val h = geo.rowHeight(r)
            if (h <= 0f) continue
            val y = hdrH + geo.rowTop(r) - dy
            drawLine(line, Offset(0f, y), Offset(hdrW, y), px)
            val t = label((r + 1).toString())
            if (t.size.height / U <= h + 2f) {
                translate((hdrW - t.size.width / U) / 2, y + (h - t.size.height / U) / 2) {
                    scale(1f / U, 1f / U, Offset.Zero) { drawText(t) }
                }
            }
        }
    }
    drawLine(line, Offset(0f, hdrH), Offset(hdrW + viewW, hdrH), px)
    drawLine(line, Offset(hdrW, 0f), Offset(hdrW, hdrH + viewH), px)
    // The corner triangle Excel draws above the row numbers.
    val tri = Path().apply {
        moveTo(hdrW - 2f, 2f)
        lineTo(hdrW - 2f, hdrH - 2f)
        lineTo(hdrW - hdrH + 4f, hdrH - 2f)
        close()
    }
    drawPath(tri, Color(0xFFBDBDBD))
}

private data class Quad(val range: IntRange, val shift: Float, val from: Float, val to: Float)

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
