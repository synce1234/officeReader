package com.officeviewer.ui.word

import androidx.compose.foundation.gestures.scrollBy
import androidx.compose.runtime.DisposableEffect
import androidx.compose.ui.hapticfeedback.HapticFeedbackType
import androidx.compose.ui.layout.onGloballyPositioned
import androidx.compose.ui.platform.LocalHapticFeedback
import com.officeviewer.ui.CommentItem
import com.officeviewer.ui.CommentPanel
import com.officeviewer.ui.HANDLE_RADIUS
import com.officeviewer.ui.Handle
import com.officeviewer.ui.ItemPlaces
import com.officeviewer.ui.SELECTION
import com.officeviewer.ui.SelectionToolbar
import com.officeviewer.ui.ZoomState
import com.officeviewer.ui.drawSelectionHandle
import com.officeviewer.ui.officeStrings
import com.officeviewer.ui.rememberCopyText
import com.officeviewer.ui.selectionGestures
import androidx.compose.runtime.rememberCoroutineScope
import androidx.compose.runtime.rememberUpdatedState
import com.officeviewer.model.LinkTarget
import com.officeviewer.ui.LocalOpenLink
import com.officeviewer.ui.tapWhere
import kotlinx.coroutines.launch
import androidx.compose.foundation.Canvas
import androidx.compose.foundation.background
import androidx.compose.foundation.layout.Arrangement
import androidx.compose.foundation.layout.Box
import androidx.compose.foundation.layout.Column
import androidx.compose.foundation.layout.imePadding
import androidx.compose.foundation.lazy.LazyListState
import androidx.compose.ui.graphics.drawscope.Stroke
import com.officeviewer.ui.OfficeEditState
import androidx.compose.foundation.layout.PaddingValues
import androidx.compose.foundation.layout.aspectRatio
import androidx.compose.foundation.layout.fillMaxSize
import androidx.compose.foundation.layout.fillMaxWidth
import androidx.compose.foundation.layout.padding
import androidx.compose.foundation.lazy.rememberLazyListState
import androidx.compose.foundation.shape.RoundedCornerShape
import androidx.compose.material3.CircularProgressIndicator
import androidx.compose.material3.Text
import androidx.compose.runtime.Composable
import androidx.compose.runtime.derivedStateOf
import androidx.compose.runtime.getValue
import androidx.compose.runtime.produceState
import androidx.compose.runtime.remember
import androidx.compose.ui.Alignment
import androidx.compose.ui.Modifier
import androidx.compose.ui.draw.drawWithCache
import androidx.compose.ui.draw.shadow
import androidx.compose.ui.geometry.Offset
import androidx.compose.ui.geometry.Size
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.graphics.ImageBitmap
import androidx.compose.ui.graphics.PathEffect
import androidx.compose.ui.graphics.drawscope.DrawScope
import androidx.compose.ui.graphics.drawscope.clipRect
import androidx.compose.ui.graphics.drawscope.rotate
import androidx.compose.ui.graphics.drawscope.scale
import androidx.compose.ui.graphics.drawscope.withTransform
import androidx.compose.ui.graphics.drawscope.translate
import androidx.compose.ui.graphics.layer.CompositingStrategy
import androidx.compose.ui.graphics.layer.drawLayer
import androidx.compose.ui.graphics.rememberGraphicsLayer
import androidx.compose.ui.platform.LocalFontFamilyResolver
import androidx.compose.ui.text.TextMeasurer
import androidx.compose.ui.text.drawText
import androidx.compose.ui.unit.Density
import androidx.compose.ui.unit.LayoutDirection
import androidx.compose.ui.unit.dp
import androidx.compose.ui.unit.sp
import androidx.compose.foundation.gestures.animateScrollBy
import androidx.compose.runtime.LaunchedEffect
import androidx.compose.runtime.mutableStateOf
import androidx.compose.runtime.setValue
import androidx.compose.ui.geometry.Rect
import androidx.compose.ui.layout.onSizeChanged
import androidx.compose.ui.platform.LocalDensity
import androidx.compose.ui.text.TextLayoutResult
import androidx.compose.ui.unit.IntSize
import com.officeviewer.internal.TextSearch
import com.officeviewer.model.ImageData
import com.officeviewer.ui.OfficeFindState
import com.officeviewer.ui.rememberFindMatches
import kotlin.math.max
import kotlin.math.min
import kotlin.math.roundToInt
import com.officeviewer.model.WordDocument
import com.officeviewer.ui.ZoomableLazyColumn
import com.officeviewer.ui.chart.ChartPainter
import com.officeviewer.ui.slide.DiagramPainter
import com.officeviewer.ui.ImageCache
import com.officeviewer.ui.drawPicture
import com.officeviewer.ui.rememberImages
import androidx.compose.runtime.snapshotFlow
import kotlinx.coroutines.Dispatchers
import kotlinx.coroutines.flow.collectLatest
import kotlinx.coroutines.flow.distinctUntilChanged
import kotlinx.coroutines.withContext

/**
 * Shows a Word document as pages, like Word's print layout. While [edit] is on, a tapped paragraph
 * opens in an editor over the page, and the document can be shown as one flow of text to edit in place.
 */
@Composable
internal fun WordView(doc: WordDocument, modifier: Modifier = Modifier, find: OfficeFindState? = null, edit: OfficeEditState? = null) {
    val pagesState = rememberLazyListState()
    // Kept here, so that it is there again on coming back from the flow of text.
    val resolver = LocalFontFamilyResolver.current
    val engine = remember(resolver) {
        WordLayoutEngine(TextParagraphMeasurer(TextMeasurer(resolver, Density(U, 1f), LayoutDirection.Ltr, 0)))
    }
    val editor = edit?.takeIf { it.wordSession != null }?.let { rememberWordEditor(it) }
    if (editor == null || !edit.enabled) {
        WordPages(doc, engine, modifier, find, pagesState, null)
        return
    }
    Column(modifier) {
        WordModeBar(doc, editor)
        if (editor.flow) {
            WordFlowEditor(doc, editor, Modifier.weight(1f).fillMaxWidth())
        } else {
            WordPages(doc, engine, Modifier.weight(1f).fillMaxWidth(), find, pagesState, editor)
        }
    }
}

@Composable
private fun WordPages(doc: WordDocument, engine: WordLayoutEngine, modifier: Modifier, find: OfficeFindState?, state: LazyListState, editor: WordEditor?) {
    val resolver = LocalFontFamilyResolver.current
    val strings = officeStrings()
    val charts = remember(resolver, strings) { ChartPainter(TextMeasurer(resolver, Density(U, 1f), LayoutDirection.Ltr, 0), U, strings) }
    val diagrams = remember(resolver, charts) { DiagramPainter(TextMeasurer(resolver, Density(U, 1f), LayoutDirection.Ltr, 0), charts) }
    val pages by produceState<List<Page>?>(null, doc, engine) {
        value = withContext(Dispatchers.Default) { engine.layout(doc) }
    }
    var viewport by remember { mutableStateOf(IntSize.Zero) }
    val padPx = with(LocalDensity.current) { PAGE_GAP.toPx() }

    // Find: start at the first match on or after the page in view.
    val matches = rememberFindMatches(
        find,
        pages,
        first = { found -> found.indexOfFirst { it.page >= state.firstVisibleItemIndex } },
        search = { folded -> findInPages(pages.orEmpty(), folded) },
    )
    val current = find?.current ?: -1

    /** Scrolls so that [yPt] (points from the top of page [index]) is a quarter of the way down the screen. */
    suspend fun scrollTo(index: Int, yPt: Float) {
        val page = pages?.getOrNull(index) ?: return
        if (viewport.width == 0) return
        val s = (viewport.width - 2 * padPx) / page.widthPt
        val offset = (yPt * s - viewport.height / 4f).roundToInt()
        state.animateScrollToItem(index, offset.coerceAtLeast(0))
        if (offset < 0) state.animateScrollBy(offset.toFloat())
    }
    LaunchedEffect(matches, current) {
        val m = matches.getOrNull(current) ?: return@LaunchedEffect
        scrollTo(m.page, m.rects[0].top)
    }

    // Editing: bring the paragraph being edited or reviewed above the editor and the keyboard.
    val active = editor?.active ?: editor?.change?.paragraph
    LaunchedEffect(active, pages != null) {
        val (page, y) = active?.let { id -> pages?.let { paragraphAt(it, id) } } ?: return@LaunchedEffect
        scrollTo(page, y)
    }

    // Comments: tapping highlighted text opens a card with its comments.
    var openComments by remember(doc) { mutableStateOf<List<Int>?>(null) }
    val resolved = remember(doc) { doc.comments.indices.filterTo(HashSet()) { doc.comments[it].resolved } }

    // Links: a bookmark scrolls to its paragraph, any other address leaves the document.
    val openLink = LocalOpenLink.current
    val scope = rememberCoroutineScope()
    val follow: (LinkTarget) -> Unit = remember(pages, openLink) {
        { link ->
            openComments = null
            when (link) {
                is LinkTarget.Url -> openLink(link.url)
                is LinkTarget.Bookmark -> pages?.let { bookmarkAt(it, link.name) }?.let { (page, y) ->
                    scope.launch { scrollTo(page, y) }
                }
                else -> Unit
            }
        }
    }
    val onOpenComments: (List<Int>?) -> Unit = remember(doc) { { ids -> openComments = ids } }
    val marksByPage = remember(matches, current) {
        if (matches.isEmpty()) emptyMap()
        else matches.withIndex().groupBy { it.value.page }.mapValues { (_, list) ->
            list.filter { it.index != current }.flatMap { it.value.rects } to
                list.firstOrNull { it.index == current }?.value?.rects.orEmpty()
        }
    }
    // Prefetch images for adjacent pages off the main thread; collectLatest cancels stale work on fast fling.
    LaunchedEffect(pages) {
        val list = pages ?: return@LaunchedEffect
        snapshotFlow { state.firstVisibleItemIndex }.distinctUntilChanged().collectLatest { idx ->
            val imgs = ArrayList<ImageData>()
            for (p in (idx + 1)..minOf(idx + 3, list.lastIndex)) {
                imgs.addAll(list[p].images)
            }
            if (imgs.isNotEmpty()) withContext(Dispatchers.IO) { ImageCache.prefetch(imgs) }
        }
    }

    // Selection: a long press selects a word, handles move its ends, the toolbar copies it.
    val zoom = remember { ZoomState() }
    val zoomed by remember { derivedStateOf { zoom.scale > 1.05f } }
    val places = remember { ItemPlaces() }
    var selection by remember(pages) { mutableStateOf<WordSelection?>(null) }
    var touching by remember { mutableStateOf(false) }
    val haptic = LocalHapticFeedback.current
    val density = LocalDensity.current
    val handleRadius = with(density) { HANDLE_RADIUS.toPx() }
    val selector = remember(pages, density) {
        pages?.let { list ->
            WordSelector(
                list,
                places,
                get = { selection },
                set = { selection = it },
                onSelected = { haptic.performHapticFeedback(HapticFeedbackType.LongPress) },
                handleRadius = handleRadius,
                slop = with(density) { SELECT_SLOP.toPx() },
            )
        }
    }
    val copyText = rememberCopyText()
    SelectionToolbar(
        visible = selection != null && !touching && !state.isScrollInProgress,
        key = selection,
        rect = { selector?.toolbarRect() },
        onCopy = {
            val list = pages
            val sel = selection
            if (list != null && sel != null) copyText(selectedText(list, sel))
            selection = null
        },
        onSelectAll = { pages?.let { selectAll(it) }?.let { selection = it } },
    )

    Box(modifier.background(Color(0xFFE3E3E3))) {
        Box(
            Modifier
                .fillMaxSize()
                .onSizeChanged { viewport = it }
                .onGloballyPositioned { places.box = it }
                .then(
                    if (selector == null) Modifier
                    else Modifier.selectionGestures(selector, onTouch = { touching = it }) { d -> state.scrollBy(d / zoom.scale) },
                ),
        ) {
            val list = pages
            if (list == null) {
                CircularProgressIndicator(Modifier.align(Alignment.Center))
            } else {
                ZoomableLazyColumn(
                    modifier = Modifier.fillMaxSize(),
                    state = state,
                    zoom = zoom,
                    contentPadding = PaddingValues(PAGE_GAP),
                    verticalArrangement = Arrangement.spacedBy(PAGE_GAP),
                ) {
                    items(list.size, key = { it }) { i ->
                        val pair = marksByPage[i]
                        DisposableEffect(i) { onDispose { places.remove(i) } }
                        PageView(
                            list,
                            i,
                            charts,
                            diagrams,
                            marks = pair?.first ?: emptyList(),
                            currentMarks = pair?.second ?: emptyList(),
                            activeComments = openComments,
                            resolved = resolved,
                            onLink = follow,
                            onComment = onOpenComments,
                            selection = selection,
                            zoomed = zoomed,
                            handleRadius = { handleRadius / zoom.scale },
                            editor = editor,
                            modifier = Modifier.onGloballyPositioned { places.set(i, it) },
                        )
                    }
                }
                if (openComments == null && active == null) {
                    val pageNum by remember(state) { derivedStateOf { state.firstVisibleItemIndex + 1 } }
                    Text(
                        text = "$pageNum / ${list.size}",
                        color = Color.White,
                        fontSize = 12.sp,
                        modifier = Modifier
                            .align(Alignment.BottomCenter)
                            .padding(12.dp)
                            .background(Color(0x99000000), RoundedCornerShape(12.dp))
                            .padding(horizontal = 10.dp, vertical = 4.dp),
                    )
                }
            }
        }
        if (editor != null) {
            WordEditorPanel(doc, editor, Modifier.align(Alignment.BottomCenter).imePadding())
            WordCommentCards(doc, editor, Modifier.align(Alignment.BottomCenter).imePadding())
            WordChangeCard(editor, Modifier.align(Alignment.BottomCenter))
            WordNotice(editor, Modifier.align(Alignment.TopCenter))
        }
        val items = openComments?.mapNotNull { doc.comments.getOrNull(it) }.orEmpty()
        if (items.isNotEmpty()) {
            CommentPanel(
                title = officeStrings().comments(items.size, null),
                comments = items.map { CommentItem(it.author, it.date, it.text, it.resolved) },
                accent = COMMENT_LINE,
                onDismiss = { openComments = null },
                modifier = Modifier.align(Alignment.BottomCenter),
            )
        }
    }
}

private val PAGE_GAP = 12.dp
private val MARK = Color(0x66FFD600)
private val CURRENT_MARK = Color(0x99FF8C00)
private val COMMENT_MARK = Color(0x38FFB300)
/** For text whose comments are all resolved. */
private val RESOLVED_MARK = Color(0x1F757575)
private val RESOLVED_LINE = Color(0xFF9E9E9E)
private val COMMENT_ACTIVE = Color(0x66FFB300)
internal val COMMENT_LINE = Color(0xFFE69500)

private const val TAP_SLOP_DP = 6f

/** How near a long press must be to text to select it. */
private val SELECT_SLOP = 12.dp

/**
 * The hyperlink under ([x], [y]), in points on [page], if any. Text within [slop] points of a
 * link counts, as a finger is wider than the text.
 */
internal fun linkAt(page: Page, x: Float, y: Float, slop: Float): LinkTarget? =
    spanAt(page, x, y, slop) { it.links }

/** Comment indices under ([x], [y]), in points on [page], if any. */
internal fun commentsAt(page: Page, x: Float, y: Float, slop: Float): List<Int>? =
    spanAt(page, x, y, slop) { it.comments }

private inline fun <T> spanAt(page: Page, x: Float, y: Float, slop: Float, spans: (TextOp) -> List<Pair<IntRange, T>>): T? {
    for (op in page.ops.asReversed()) {
        if (op !is TextOp) continue
        val list = spans(op)
        if (list.isEmpty()) continue
        val p = op.local(Offset(x, y))
        val ly = p.y - op.y
        if (ly < op.clipTop - slop || ly > op.clipBottom + slop) continue
        val layout = op.layout
        val line = layout.getLineForVerticalPosition(ly * U)
        if (ly < layout.getLineTop(line) / U - slop || ly > layout.getLineBottom(line) / U + slop) continue
        val lx = (p.x - op.x) * U
        for ((range, value) in list) {
            for (i in range) {
                if (i >= layout.layoutInput.text.length || layout.getLineForOffset(i) != line) continue
                val b = layout.getBoundingBox(i)
                if (lx >= b.left - slop * U && lx <= b.right + slop * U) return value
            }
        }
    }
    return null
}

/** The page and the height (points from the page top) where bookmark [name] starts. */
internal fun bookmarkAt(pages: List<Page>, name: String): Pair<Int, Float>? {
    pages.forEachIndexed { i, page ->
        for (op in page.ops) {
            if (op is TextOp && op.bookmarks.any { it.equals(name, ignoreCase = true) }) return i to op.onPage(Rect(op.x, op.y + op.clipTop, op.x + op.layout.size.width / U, op.y + op.clipBottom)).top
        }
    }
    return null
}

/** One match of a find: its page and the boxes to highlight, in points on that page. */
internal class WordMatch(val page: Int, val rects: List<Rect>)

/** One box per visible line covered by character [range] of [op], in points on its page. */
private fun rangeBoxes(op: TextOp, range: IntRange): List<Rect> {
    val layout = op.layout
    val len = layout.layoutInput.text.length
    val boxes = ArrayList<Rect>()
    var line = -1
    var box: Rect? = null
    for (i in range) {
        if (i >= len) break
        val l = layout.getLineForOffset(i)
        val top = layout.getLineTop(l)
        val bottom = layout.getLineBottom(l)
        val middle = (top + bottom) / 2f / U
        if (middle < op.clipTop || middle >= op.clipBottom) continue
        val b = layout.getBoundingBox(i)
        val cur = box
        if (l != line || cur == null) {
            cur?.let { boxes.add(it) }
            line = l
            box = Rect(b.left, top, b.right, bottom)
        } else {
            box = Rect(min(cur.left, b.left), top, max(cur.right, b.right), bottom)
        }
    }
    box?.let { boxes.add(it) }
    return boxes.map { op.onPage(Rect(op.x + it.left / U, op.y + it.top / U, op.x + it.right / U, op.y + it.bottom / U)) }
}

/** Matches of [folded] (see [TextSearch.query]) in the text of [pages], in reading order. */
internal fun findInPages(pages: List<Page>, folded: String): List<WordMatch> {
    val out = ArrayList<WordMatch>()
    pages.forEachIndexed { pi, page ->
        // Where in [out] a match is, by its place in a paragraph: one from a text box to the next on the page is one match.
        val known = HashMap<Pair<TextLayoutResult, Int>, Int>()
        for (op in page.ops) {
            if (op !is TextOp) continue
            for (range in TextSearch.findAll(op.layout.layoutInput.text.text, folded)) {
                val rects = rangeBoxes(op, range)
                if (rects.isEmpty()) continue
                val i = known.getOrPut(op.layout to range.first) { out.size }
                if (i == out.size) out.add(WordMatch(pi, rects)) else out[i] = WordMatch(pi, out[i].rects + rects)
            }
        }
    }
    return out
}

/** The boxes of tracked change [id] on [page], in points. */
private fun changeBoxes(page: Page, id: Int): List<Rect> = page.ops.flatMap { op ->
    when (op) {
        is TextOp -> {
            val text = op.layout.layoutInput.text
            text.getStringAnnotations(CHANGE, 0, text.length).filter { it.item == id.toString() }.flatMap { rangeBoxes(op, it.start until it.end) }
        }
        is RectOp -> if (id in op.changes) listOf(Rect(op.x, op.y, op.x + op.w, op.y + op.h)) else emptyList()
        else -> emptyList()
    }
}

/** Commented ranges on [page]: each pair holds the comment indices and their highlight boxes in points. */
private fun commentBoxes(page: Page): List<Pair<List<Int>, List<Rect>>> {
    val out = ArrayList<Pair<List<Int>, List<Rect>>>()
    for (op in page.ops) {
        if (op !is TextOp || op.comments.isEmpty()) continue
        for ((range, ids) in op.comments) {
            val rects = rangeBoxes(op, range)
            if (rects.isNotEmpty()) out.add(ids to rects)
        }
    }
    return out
}

/**
 * Page [index] of [pages]. [handleRadius] gives the selection handles' grip radius in pixels of
 * the unzoomed page, so they keep their size on screen when the pages are zoomed.
 */
@Composable
private fun PageView(
    pages: List<Page>,
    index: Int,
    charts: ChartPainter,
    diagrams: DiagramPainter,
    marks: List<Rect>,
    currentMarks: List<Rect>,
    activeComments: List<Int>?,
    resolved: Set<Int>,
    onLink: (LinkTarget) -> Unit,
    onComment: (List<Int>?) -> Unit,
    selection: WordSelection?,
    zoomed: Boolean,
    handleRadius: () -> Float,
    editor: WordEditor?,
    modifier: Modifier,
) {
    val page = pages[index]
    val images = rememberImages(page.images)
    val follow by rememberUpdatedState(onLink)
    val showComment by rememberUpdatedState(onComment)
    val activeNow by rememberUpdatedState(activeComments)
    val editing by rememberUpdatedState(editor)
    val outline = editor?.active?.let { id -> remember(page, id) { paragraphBox(page, id) } }
    val reviewed = editor?.change?.id?.let { id -> remember(page, id) { changeBoxes(page, id) } }.orEmpty()
    val pageLayer = rememberGraphicsLayer()
    val comments = remember(page) { commentBoxes(page) }
    val selected = remember(pages, index, selection) { selection?.let { selectionPaths(pages, it, index) }.orEmpty() }
    val handles = remember(pages, index, selection) {
        selection?.let { sel -> Handle.entries.mapNotNull { h -> handleLine(pages, sel, h)?.takeIf { it.page == index }?.let { h to it } } }.orEmpty()
    }
    Box(
        modifier
            .fillMaxWidth()
            .aspectRatio(page.widthPt / page.heightPt)
            .tapWhere(page) { pos ->
                val s = size.width / page.widthPt
                val px = pos.x / s
                val py = pos.y / s
                val slop = TAP_SLOP_DP * density / s
                editing?.let { e ->
                    // While editing, a tap edits the text under it instead of following a link.
                    val op = textAt(page, px, py, slop) ?: lastTextAbove(page, py)?.let { last ->
                        val text = last.layout.layoutInput.text
                        e.openAt(last.source, text, text.length)
                        return@tapWhere true
                    } ?: return@tapWhere false
                    val offset = op.layout.getOffsetForPosition((op.local(Offset(px, py)) - Offset(op.x, op.y)) * U)
                    e.openAt(op.source, op.layout.layoutInput.text, offset)
                    return@tapWhere true
                }
                linkAt(page, px, py, slop)?.let { follow(it); return@tapWhere true }
                commentsAt(page, px, py, slop)?.let { showComment(it); return@tapWhere true }
                if (activeNow != null) {
                    showComment(null)
                    return@tapWhere true
                }
                false
            }
            .shadow(3.dp)
            .background(Color.White)
            .drawWithCache {
                // Record static page content once per (page, images, size): Offscreen texture blit at 1x scroll
                // avoids per-frame re-rasterization, switching to Auto when zoomed so text stays razor-sharp.
                val s = size.width / page.widthPt
                pageLayer.compositingStrategy = if (zoomed) CompositingStrategy.Auto else CompositingStrategy.Offscreen
                pageLayer.record {
                    scale(s, s, pivot = Offset.Zero) {
                        for (op in page.behind) turned(op) { drawOp(op, images, page, s, charts, diagrams) }
                        for (op in page.ops) turned(op) { drawOp(op, images, page, s, charts, diagrams) }
                    }
                }
                onDrawBehind {
                    drawLayer(pageLayer)
                    outline?.let { r ->
                        val pad = 3f
                        drawRect(
                            WORD_ACCENT,
                            Offset((r.left - pad) * s, (r.top - pad) * s),
                            Size((r.width + 2 * pad) * s, (r.height + 2 * pad) * s),
                            style = Stroke(1.5.dp.toPx()),
                        )
                    }
                    if (reviewed.isNotEmpty() || comments.isNotEmpty() || marks.isNotEmpty() || currentMarks.isNotEmpty() || selected.isNotEmpty() || handles.isNotEmpty()) {
                        scale(s, s, pivot = Offset.Zero) {
                            for ((ids, rects) in comments) {
                                val active = activeComments != null && ids.any { it in activeComments }
                                val done = resolved.isNotEmpty() && ids.all { it in resolved }
                                val fill = if (active) COMMENT_ACTIVE else if (done) RESOLVED_MARK else COMMENT_MARK
                                val line = if (done) RESOLVED_LINE else COMMENT_LINE
                                for (r in rects) {
                                    drawRect(fill, r.topLeft, r.size)
                                    drawLine(line, Offset(r.left, r.bottom), Offset(r.right, r.bottom), if (active) 1.5f else 0.9f)
                                }
                            }
                            for (r in reviewed) drawRect(REVIEWED, r.topLeft, r.size)
                            for (r in marks) drawRect(MARK, r.topLeft, r.size)
                            for (r in currentMarks) drawRect(CURRENT_MARK, r.topLeft, r.size)
                            for ((op, path) in selected) {
                                asShown(op) {
                                    clipRect(-page.widthPt, op.y + op.clipTop, page.widthPt * 2, op.y + op.clipBottom) {
                                        translate(op.x, op.y) { scale(1f / U, 1f / U, pivot = Offset.Zero) { drawPath(path, SELECTION) } }
                                    }
                                }
                            }
                            if (handles.isNotEmpty()) {
                                val r = handleRadius() / s
                                for ((h, line) in handles) drawSelectionHandle(h, line.x, line.bottom, r)
                            }
                        }
                    }
                }
            },
    )
}

private val wordDashCache = HashMap<Int, PathEffect>()

private fun cachedDash(on: Float, off: Float): PathEffect {
    val k = ((on * 100f).roundToInt() shl 16) xor (off * 100f).roundToInt()
    return wordDashCache.getOrPut(k) { PathEffect.dashPathEffect(floatArrayOf(on, off)) }
}

/** Draws [op] by [draw], turned as it is on the page. */
private inline fun DrawScope.turned(op: PageOp, draw: DrawScope.() -> Unit) {
    val turn = op.stance.turn
    if (turn == null) draw() else rotate(turn.degrees, Offset(turn.x, turn.y), draw)
}

/** The same for what is drawn over the text of [op], which may be stretched too. */
private inline fun DrawScope.asShown(op: TextOp, draw: DrawScope.() -> Unit) = turned(op) {
    val s = op.stretch
    if (s == null) draw() else withTransform({
        translate(s.to.left, s.to.top)
        scale(s.scaleX, s.scaleY, Offset.Zero)
        translate(-s.from.left, -s.from.top)
    }, draw)
}

private fun DrawScope.drawOp(op: PageOp, images: Map<ImageData, ImageBitmap>, page: Page, scale: Float, charts: ChartPainter, diagrams: DiagramPainter) {
    when (op) {
        is RectOp -> drawRect(Color(op.color), Offset(op.x, op.y), Size(op.w, op.h))
        is LineOp -> drawLine(
            color = Color(op.color),
            start = Offset(op.x1, op.y1),
            end = Offset(op.x2, op.y2),
            strokeWidth = op.width,
            pathEffect = if (op.dashed) cachedDash(op.width * 3, op.width * 2) else null,
        )
        is ArtOp -> drawWordArt(op)
        is ImageOp -> {
            if (op.chart != null) {
                charts.draw(this, op.chart, op.x, op.y, op.w, op.h, 1f / scale)
                return
            }
            if (op.diagram != null) {
                diagrams.draw(this, op.diagram, op.x, op.y, op.w, op.h, images, 1f / scale)
                return
            }
            val bmp = op.image?.let { images[it] }
            drawPicture(bmp, op.look, op.x, op.y, op.w, op.h, 1f, 1f / scale)
        }
        is TextOp -> {
            if (op.stretch != null) return
            // Clip only where a paragraph was split across pages, so tall accents are never cut.
            val full = op.layout.size.height / U
            val top = if (op.clipTop > 0.01f) op.y + op.clipTop - op.spareAbove else -page.heightPt
            val bottom = if (op.clipBottom < full - 0.01f) op.y + op.clipBottom + op.spareBelow else page.heightPt * 2
            clipRect(-page.widthPt, top, page.widthPt * 2, bottom) {
                translate(op.x, op.y) {
                    scale(1f / U, 1f / U, pivot = Offset.Zero) {
                        drawText(op.layout)
                        if (op.effects.isNotEmpty()) drawEffects(op)
                        for (p in op.images) {
                            val r = p.room
                            drawPicture(images[p.image], p.look, r.left, r.top, r.width, r.height, U, U / scale)
                        }
                        for (l in op.leaders) drawLeader(l)
                    }
                    for ((r, chart) in op.charts) {
                        charts.draw(this, chart, r.left / U, r.top / U, r.width / U, r.height / U, 1f / scale)
                    }
                    for ((r, diagram) in op.diagrams) {
                        diagrams.draw(this, diagram, r.left / U, r.top / U, r.width / U, r.height / U, images, 1f / scale)
                    }
                }
            }
        }
    }
}

private fun DrawScope.drawLeader(l: Leader) {
    val r = l.rect
    val h = r.height.coerceAtLeast(1f)
    val black = Color.Black
    when (l.char) {
        '_' -> drawLine(black, Offset(r.left, r.bottom), Offset(r.right, r.bottom), h * 0.06f)
        '-' -> drawLine(
            black, Offset(r.left, r.bottom - h * 0.3f), Offset(r.right, r.bottom - h * 0.3f), h * 0.06f,
            pathEffect = cachedDash(h * 0.3f, h * 0.2f),
        )
        else -> {
            val step = h * 0.4f
            val radius = h * 0.055f
            val yy = if (l.char == '·') r.bottom - h * 0.35f else r.bottom - radius
            var x = r.left + step / 2
            while (x < r.right - radius) {
                drawCircle(black, radius, Offset(x, yy))
                x += step
            }
        }
    }
}
