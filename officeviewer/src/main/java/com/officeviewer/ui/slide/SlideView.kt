package com.officeviewer.ui.slide

import androidx.compose.runtime.DisposableEffect
import androidx.compose.foundation.gestures.detectTapGestures
import androidx.compose.foundation.gestures.detectDragGestures
import androidx.compose.ui.graphics.graphicsLayer
import androidx.compose.ui.zIndex
import com.officeviewer.model.SlideElement
import com.officeviewer.model.source
import androidx.compose.foundation.layout.imePadding
import androidx.compose.foundation.text.input.rememberTextFieldState
import androidx.compose.foundation.text.input.setTextAndPlaceCursorAtEnd
import com.officeviewer.ui.officeStrings
import com.officeviewer.ui.rememberImagePicker
import com.officeviewer.ui.CommentEditorPanel
import com.officeviewer.ui.OfficeEditState
import kotlinx.coroutines.delay
import androidx.compose.runtime.SideEffect
import androidx.compose.runtime.mutableStateOf
import androidx.compose.runtime.setValue
import androidx.compose.ui.hapticfeedback.HapticFeedbackType
import androidx.compose.ui.layout.onGloballyPositioned
import androidx.compose.ui.platform.LocalDensity
import androidx.compose.ui.platform.LocalHapticFeedback
import com.officeviewer.ui.HANDLE_RADIUS
import com.officeviewer.ui.Handle
import com.officeviewer.ui.ItemPlaces
import com.officeviewer.ui.SELECTION
import com.officeviewer.ui.SelectionToolbar
import com.officeviewer.ui.ZoomState
import com.officeviewer.ui.drawSelectionHandle
import com.officeviewer.ui.rememberCopyText
import com.officeviewer.ui.selectionGestures
import androidx.compose.runtime.rememberCoroutineScope
import androidx.compose.runtime.rememberUpdatedState
import com.officeviewer.model.LinkTarget
import com.officeviewer.ui.LocalOpenLink
import com.officeviewer.ui.tapWhere
import kotlinx.coroutines.launch
import androidx.compose.runtime.LaunchedEffect
import com.officeviewer.internal.TextSearch
import com.officeviewer.model.TextParagraph
import com.officeviewer.ui.OfficeFindState
import com.officeviewer.ui.rememberFindMatches
import androidx.compose.foundation.Canvas
import androidx.compose.foundation.background
import androidx.compose.foundation.layout.Arrangement
import androidx.compose.foundation.layout.Box
import androidx.compose.foundation.gestures.awaitEachGesture
import androidx.compose.foundation.gestures.awaitFirstDown
import androidx.compose.ui.input.pointer.PointerEventPass
import androidx.compose.ui.input.pointer.pointerInput
import kotlinx.coroutines.withTimeoutOrNull
import androidx.compose.foundation.layout.Column
import androidx.compose.foundation.layout.PaddingValues
import androidx.compose.foundation.layout.aspectRatio
import androidx.compose.foundation.layout.fillMaxSize
import androidx.compose.foundation.layout.fillMaxWidth
import androidx.compose.foundation.layout.padding
import androidx.compose.foundation.lazy.rememberLazyListState
import androidx.compose.foundation.shape.RoundedCornerShape
import androidx.compose.material3.Text
import androidx.compose.runtime.Composable
import androidx.compose.runtime.derivedStateOf
import androidx.compose.runtime.getValue
import androidx.compose.runtime.produceState
import androidx.compose.runtime.remember
import androidx.compose.ui.Alignment
import androidx.compose.ui.Modifier
import androidx.compose.ui.draw.clipToBounds
import androidx.compose.ui.draw.drawWithCache
import androidx.compose.ui.draw.shadow
import androidx.compose.ui.graphics.layer.CompositingStrategy
import androidx.compose.ui.graphics.layer.drawLayer
import androidx.compose.ui.graphics.rememberGraphicsLayer
import androidx.compose.ui.geometry.Offset
import androidx.compose.ui.graphics.Brush
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.graphics.ImageBitmap
import androidx.compose.ui.graphics.Path
import androidx.compose.ui.graphics.PathEffect
import androidx.compose.ui.graphics.StrokeCap
import androidx.compose.ui.graphics.StrokeJoin
import androidx.compose.ui.graphics.drawscope.DrawScope
import androidx.compose.ui.graphics.drawscope.Stroke
import androidx.compose.ui.graphics.drawscope.clipPath
import androidx.compose.ui.graphics.drawscope.clipRect
import androidx.compose.ui.graphics.drawscope.scale
import androidx.compose.ui.graphics.drawscope.translate
import androidx.compose.ui.graphics.drawscope.withTransform
import androidx.compose.ui.platform.LocalFontFamilyResolver
import androidx.compose.ui.text.AnnotatedString
import androidx.compose.ui.text.SpanStyle
import androidx.compose.ui.text.TextLayoutResult
import androidx.compose.ui.text.TextMeasurer
import androidx.compose.ui.text.rememberTextMeasurer
import androidx.compose.ui.text.TextStyle
import androidx.compose.ui.text.buildAnnotatedString
import androidx.compose.ui.text.drawText
import androidx.compose.ui.text.font.FontStyle
import androidx.compose.ui.text.font.FontWeight
import androidx.compose.ui.text.style.BaselineShift
import androidx.compose.ui.text.style.LineHeightStyle
import androidx.compose.ui.text.style.TextAlign
import androidx.compose.ui.text.style.TextDecoration
import androidx.compose.ui.text.style.TextGeometricTransform
import androidx.compose.ui.text.style.TextIndent
import androidx.compose.ui.text.withStyle
import androidx.compose.ui.unit.Constraints
import androidx.compose.ui.unit.Density
import androidx.compose.ui.unit.IntOffset
import androidx.compose.ui.unit.IntSize
import androidx.compose.ui.unit.LayoutDirection
import androidx.compose.ui.unit.dp
import androidx.compose.ui.unit.sp
import com.officeviewer.OfficeFonts
import com.officeviewer.ui.chart.ChartPainter
import com.officeviewer.model.BorderLine
import com.officeviewer.model.ChartElement
import com.officeviewer.model.Diagram
import com.officeviewer.model.Fill
import com.officeviewer.model.HAlign
import com.officeviewer.model.ImageData
import com.officeviewer.model.PictureElement
import com.officeviewer.model.Presentation
import com.officeviewer.model.ShapeElement
import com.officeviewer.model.Slide
import com.officeviewer.model.Spacing
import com.officeviewer.model.TableElement
import com.officeviewer.model.TextBody
import com.officeviewer.model.TextRun
import com.officeviewer.model.Transform
import com.officeviewer.model.VAlign
import androidx.compose.runtime.snapshotFlow
import com.officeviewer.ui.ImageCache
import com.officeviewer.ui.ZoomableLazyColumn
import com.officeviewer.ui.drawImageRect
import com.officeviewer.ui.drawMissingImage
import com.officeviewer.ui.rememberImages
import kotlinx.coroutines.Dispatchers
import kotlinx.coroutines.flow.collectLatest
import kotlinx.coroutines.flow.distinctUntilChanged
import kotlinx.coroutines.withContext
import kotlin.math.abs
import kotlin.math.cos
import kotlin.math.hypot
import kotlin.math.max
import kotlin.math.min
import kotlin.math.roundToInt
import kotlin.math.sin

/** Text is measured with 1pt = [U] pixels, then drawn scaled. */
internal const val U = 4f
internal const val EMU_PT = 12700f
private const val BLACK = 0xFF000000.toInt()

internal val MARK = Color(0xCCFFE14D)
internal val CURRENT_MARK = Color(0xCCFF9A3C)

/** A find match: characters [range] of paragraph [para] of [body], on slide [slide]. */
internal class SlideMatch(val slide: Int, val body: TextBody, val para: Int, val range: IntRange)

/** A paragraph's text as it is laid out: its runs, with tabs as spaces. */
internal fun paragraphText(p: TextParagraph): String =
    p.runs.joinToString("") { it.text.replace('\t', ' ') }

/** Matches of [folded] (see [TextSearch.query]) in the text of shapes and tables, then the notes, slide by slide. */
internal fun findInSlides(p: Presentation, folded: String, notes: Boolean = true): List<SlideMatch> {
    val out = ArrayList<SlideMatch>()
    p.slides.forEachIndexed { si, slide ->
        fun body(b: TextBody) = b.paragraphs.forEachIndexed { pi, para ->
            for (r in TextSearch.findAll(paragraphText(para), folded)) out.add(SlideMatch(si, b, pi, r))
        }
        for (el in slide.elements) {
            when (el) {
                is ShapeElement -> el.text?.let { body(it) }
                is TableElement -> el.rows.forEach { row -> row.cells.forEach { if (!it.merged) body(it.text) } }
                else -> Unit
            }
        }
        if (notes) slide.notes?.let { body(it) }
    }
    return out
}

private const val TAP_SLOP_DP = 6f

/** Left and top edges of a table's columns and rows, in points from its top-left corner. */
internal fun tableGrid(scene: SlideScene, t: TableElement): Pair<FloatArray, FloatArray> {
    val colX = FloatArray(t.columnWidthsEmu.size + 1)
    t.columnWidthsEmu.forEachIndexed { i, wEmu -> colX[i + 1] = colX[i] + wEmu / EMU_PT }
    val heights = scene.rowHeights[t] ?: FloatArray(t.rows.size) { t.rows[it].heightEmu / EMU_PT }
    val rowY = FloatArray(heights.size + 1)
    heights.forEachIndexed { i, hh -> rowY[i + 1] = rowY[i] + hh }
    return colX to rowY
}

/** Where the laid-out text of [body] starts, in points from the top of its box of height [h]. */
internal fun textTop(body: TextBody, laid: LaidText, h: Float): Float {
    val top = body.insetTop / EMU_PT
    val bottom = body.insetBottom / EMU_PT
    return when (body.anchor) {
        VAlign.TOP -> top
        VAlign.CENTER -> top + (h - top - bottom - laid.height) / 2
        VAlign.BOTTOM -> h - bottom - laid.height
    }
}

private fun hasLinks(body: TextBody) = body.paragraphs.any { p -> p.runs.any { it.link != null } }

/**
 * The hyperlink under ([x], [y]), in points on [slide], if any; text in front wins. Text within
 * [slop] points of a link counts, as a finger is wider than the text.
 */
internal fun slideLinkAt(slide: Slide, scene: SlideScene, x: Float, y: Float, slop: Float): LinkTarget? {
    for (f in bodyFrames(slide, scene).asReversed()) {
        if (!hasLinks(f.body)) continue
        val b = f.toBox(x, y)
        // A table cell counts only under the finger; a shape's text may stand out of its box.
        if (f.cell && (b.x < 0f || b.x > f.w || b.y < 0f || b.y > f.h)) continue
        bodyLinkAt(f.body, f.laid, f.h, b.x, b.y, slop)?.let { return it }
    }
    return null
}

/** The hyperlink under ([x], [y]), in points from the top-left of [body]'s box of height [h]. */
private fun bodyLinkAt(body: TextBody, laid: LaidText, h: Float, x: Float, y: Float, slop: Float): LinkTarget? {
    val tx = x - body.insetLeft / EMU_PT
    val ty = y - textTop(body, laid, h)
    laid.paras.forEachIndexed { i, p ->
        val para = body.paragraphs.getOrNull(i) ?: return@forEachIndexed
        if (!p.visible || para.runs.none { it.link != null }) return@forEachIndexed
        val layout = p.layout
        val px = (tx - p.x) * U
        val py = (ty - p.y) * U
        if (py < -slop * U || py > layout.size.height + slop * U) return@forEachIndexed
        val line = layout.getLineForVerticalPosition(py)
        // Runs follow one another in the laid-out text, as paragraphText joins them.
        var start = 0
        for (run in para.runs) {
            val end = start + run.text.length
            val link = run.link
            if (link != null) {
                for (k in start until minOf(end, layout.layoutInput.text.length)) {
                    if (layout.getLineForOffset(k) != line) continue
                    val b = layout.getBoundingBox(k)
                    if (px >= b.left - slop * U && px <= b.right + slop * U) return link
                }
            }
            start = end
        }
    }
    return null
}

/** A match to highlight in a laid-out paragraph. */
internal class Mark(val para: Int, val range: IntRange, val current: Boolean)

/** Shows the slides of a presentation one under another, each with its speaker's notes under it when [showNotes]. */
@Composable
internal fun PresentationView(
    p: Presentation,
    modifier: Modifier = Modifier,
    find: OfficeFindState? = null,
    showNotes: Boolean = true,
    edit: OfficeEditState? = null,
) {
    val state = rememberLazyListState()
    // Find: start at the first match on or after the slide in view, and scroll to the match shown.
    val matches = rememberFindMatches(
        find,
        p to showNotes,
        first = { found -> found.indexOfFirst { it.slide >= state.firstVisibleItemIndex } },
        search = { folded -> findInSlides(p, folded, showNotes) },
    )
    val shown = find?.current ?: -1
    // A match in long notes can be below the screen once its slide is at the top: then the notes
    // bring its paragraph into view.
    var reveal by remember { mutableStateOf<Any?>(null) }
    LaunchedEffect(matches, shown) {
        val m = matches.getOrNull(shown) ?: return@LaunchedEffect
        state.animateScrollToItem(m.slide)
        if (m.body === p.slides[m.slide].notes) reveal = Any()
    }
    // Links: a slide link scrolls to that slide, any other address leaves the presentation.
    val openLink = LocalOpenLink.current
    val scope = rememberCoroutineScope()
    val follow: (LinkTarget) -> Unit = { link ->
        when (link) {
            is LinkTarget.Url -> openLink(link.url)
            is LinkTarget.Slide -> if (link.index in p.slides.indices) scope.launch { state.animateScrollToItem(link.index) }
            else -> Unit
        }
    }
    // Selection: a long press selects a word in a text box, handles move its ends, the toolbar copies it.
    val zoom = remember { ZoomState() }
    val zoomed by remember { derivedStateOf { zoom.scale > 1.05f } }
    val places = remember { ItemPlaces() }
    val resolver = LocalFontFamilyResolver.current
    val strings = officeStrings()
    val sharedCharts = remember(resolver, strings) { ChartPainter(TextMeasurer(resolver, Density(U, 1f), LayoutDirection.Ltr, 0), U, strings) }
    val scenes = remember(p, sharedCharts) {
        object : LinkedHashMap<Int, SlideScene>(24, 0.75f, true) {
            override fun removeEldestEntry(eldest: MutableMap.MutableEntry<Int, SlideScene>?) = size > 32
        }
    }
    // Prefetch next 2 SlideScenes & images; collectLatest cancels stale work on fast fling.
    LaunchedEffect(p, resolver) {
        snapshotFlow { state.firstVisibleItemIndex }.distinctUntilChanged().collectLatest { idx ->
            for (k in (idx + 1)..minOf(idx + 2, p.slides.lastIndex)) {
                val existing = synchronized(scenes) { scenes[k] }
                val sc = existing ?: withContext(Dispatchers.Default) {
                    SlideSceneBuilder(TextMeasurer(resolver, Density(U, 1f), LayoutDirection.Ltr, 0)).build(p.slides[k])
                }.also { built -> synchronized(scenes) { scenes[k] = built } }
                if (sc.images.isNotEmpty()) withContext(Dispatchers.IO) { ImageCache.prefetch(sc.images) }
            }
        }
    }
    var selection by remember(p) { mutableStateOf<SlideSelection?>(null) }
    var touching by remember { mutableStateOf(false) }
    val haptic = LocalHapticFeedback.current
    val density = LocalDensity.current
    val handleRadius = with(density) { HANDLE_RADIUS.toPx() }
    val selector = remember(p, density) {
        SlideSelector(
            p.slides,
            p.widthEmu / EMU_PT,
            places,
            scenes,
            get = { selection },
            set = { selection = it },
            onSelected = { haptic.performHapticFeedback(HapticFeedbackType.LongPress) },
            handleRadius = handleRadius,
            slop = with(density) { 12.dp.toPx() },
        )
    }
    val copyText = rememberCopyText()

    // Editing: a double tap on a shape or table cell, or the notes' button, opens the editor panel.
    val editing = edit != null && edit.enabled && edit.slideSession != null
    var editTarget by remember { mutableStateOf<SlideEditTarget?>(null) }
    val editText = rememberTextFieldState()
    var notice by remember { mutableStateOf<String?>(null) }
    // The item (slide, item) chosen with a tap, and the box it is being dragged to.
    var chosen by remember { mutableStateOf<Pair<Int, Int>?>(null) }
    var moving by remember { mutableStateOf<ItemMove?>(null) }
    // The slide being dragged by its grip, and how far (pixels of the list).
    var draggedSlide by remember { mutableStateOf<Int?>(null) }
    var dragY by remember { mutableStateOf(0f) }
    LaunchedEffect(editing) {
        if (editing) {
            notice = "Chạm để chọn hình rồi kéo để di chuyển, kéo chấm tròn để đổi cỡ; chạm đúp để sửa chữ."
        } else {
            editTarget = null
            chosen = null
        }
    }
    val chosenBox = chosen?.let { (si, item) -> edit?.slideItemFrame(si, item)?.let { EditBox.frame(it) } }
    if (chosen != null && chosenBox == null) SideEffect { chosen = null }
    // Read by the drag gesture, which outlives compositions.
    val liveBox by rememberUpdatedState(chosenBox)
    val liveEditing by rememberUpdatedState(editing)
    LaunchedEffect(notice) {
        if (notice != null) {
            delay(3000)
            notice = null
        }
    }
    fun openEditor(target: SlideEditTarget, text: String) {
        selection = null
        editText.setTextAndPlaceCursorAtEnd(text)
        editTarget = target
        scope.launch { state.animateScrollToItem(target.slide) }
    }
    fun commitEditor() {
        val t = editTarget ?: return
        val e = edit ?: return
        val text = editText.text.toString()
        val hit = t.hit
        if (hit == null) e.setSlideNotes(t.slide, text) else e.setSlideText(t.slide, hit.source, hit.row, hit.col, text)
        editTarget = null
    }
    fun chooseAt(i: Int, x: Float, y: Float, slop: Float) {
        val item = p.slides.getOrNull(i)?.let { slideItemAt(it, x, y, slop) }
        chosen = item?.let { i to it }
        if (item == null) {
            val locked = p.slides.getOrNull(i)?.let { slideEditHit(it, synchronized(scenes) { scenes[i] }, x, y) } as? SlideEditHit.Locked
            if (locked != null && locked.origin != com.officeviewer.model.SlideOrigin.SMARTART) notice = lockedMessage(locked.origin)
        }
    }
    fun slideAction(done: Boolean, message: String) {
        if (done) {
            chosen = null
            editTarget = null
            notice = message
        }
    }
    var imageSlide by remember { mutableStateOf(0) }
    val pickImage = rememberImagePicker { image ->
        val item = edit?.insertSlideImage(imageSlide, image)
        if (item == null) {
            notice = "Không chèn được ảnh vào slide này."
        } else {
            editTarget = null
            chosen = imageSlide to item
            notice = "Đã chèn ảnh. Kéo để di chuyển, kéo chấm tròn để đổi cỡ."
        }
    }
    fun dropSlide(from: Int) {
        val info = state.layoutInfo.visibleItemsInfo
        val me = info.firstOrNull { it.index == from }
        val slides = info.filter { it.index < p.slides.size }
        if (me != null && slides.isNotEmpty()) {
            val centre = me.offset + me.size / 2 + dragY
            val to = slides.firstOrNull { centre >= it.offset && centre < it.offset + it.size }?.index
                ?: if (centre < slides.first().offset) slides.first().index else slides.last().index
            if (to != from) slideAction(edit?.moveSlide(from, to) == true, "Đã chuyển slide ${from + 1} tới vị trí ${to + 1}.")
        }
        draggedSlide = null
        dragY = 0f
    }
    fun editAt(i: Int, scene: SlideScene?, x: Float, y: Float) {
        when (val hit = slideEditHit(p.slides.getOrNull(i) ?: return, scene, x, y)) {
            is SlideEditHit.Text -> {
                val text = edit?.slideText(i, hit.source, hit.row, hit.col)
                if (text == null) {
                    notice = lockedMessage(com.officeviewer.model.SlideOrigin.SLIDE)
                } else {
                    val what = if (hit.row >= 0) "Ô bảng (hàng ${hit.row + 1}, cột ${hit.col + 1})" else "Sửa chữ"
                    openEditor(SlideEditTarget(i, hit, "Slide ${i + 1} · $what"), text)
                }
            }
            is SlideEditHit.Locked -> notice = lockedMessage(hit.origin)
            null -> Unit
        }
    }
    fun editNotes(i: Int) {
        val text = edit?.slideNotes(i) ?: return
        openEditor(SlideEditTarget(i, null, "Slide ${i + 1} · Ghi chú thuyết trình"), text)
    }
    DisposableEffect(edit, editing) {
        val hook = { commitEditor() }
        if (edit != null && editing) edit.beforeSaveHook = hook
        onDispose { if (edit?.beforeSaveHook === hook) edit.beforeSaveHook = null }
    }

    SelectionToolbar(
        visible = selection != null && !touching && !state.isScrollInProgress,
        key = selection,
        rect = { selector.toolbarRect() },
        onCopy = {
            selector.text()?.let(copyText)
            selection = null
        },
        onSelectAll = { selector.selectAll() },
    )
    // Notes are selected with their own selection; [notesReset] clears it when the slides are
    // selected or on a tap anywhere.
    var notesReset by remember { mutableStateOf(0) }
    LaunchedEffect(selection != null) { if (selection != null) notesReset++ }
    val bySlide = remember(matches, shown) {
        matches.withIndex().groupBy({ it.value.slide }) { (i, m) -> m.body to Mark(m.para, m.range, i == shown) }
            .mapValues { (_, marks) -> marks.groupBy({ it.first }, { it.second }) }
    }
    Box(
        modifier
            .background(Color(0xFFE3E3E3))
            .onGloballyPositioned { places.box = it }
            .itemDragGestures(
                places = places,
                slideWidthPt = p.widthEmu / EMU_PT,
                chosen = { chosen?.takeIf { liveEditing } },
                box = { liveBox },
                grip = { with(density) { 22.dp.toPx() } / zoom.scale },
                onMove = { moving = it },
                onDrop = { m ->
                    moving = null
                    edit?.setSlideItemFrame(m.slide, m.item, m.to.x * EMU_PT, m.to.y * EMU_PT, m.to.w * EMU_PT, m.to.h * EMU_PT)
                },
            )
            .selectionGestures(selector, onTouch = { touching = it })
            .pointerInput(Unit) {
                // Seen before the list, whose double-tap zoom uses up taps.
                awaitEachGesture {
                    val down = awaitFirstDown(requireUnconsumed = false, pass = PointerEventPass.Initial)
                    val tapped = withTimeoutOrNull(viewConfiguration.longPressTimeoutMillis) {
                        var up = false
                        while (true) {
                            val c = awaitPointerEvent(PointerEventPass.Initial).changes.firstOrNull { it.id == down.id } ?: break
                            if (!c.pressed) {
                                up = true
                                break
                            }
                            if ((c.position - down.position).getDistance() > viewConfiguration.touchSlop) break
                        }
                        up
                    } ?: false
                    if (tapped) notesReset++
                }
            },
    ) {
        ZoomableLazyColumn(
            modifier = Modifier.fillMaxSize(),
            state = state,
            zoom = zoom,
            contentPadding = PaddingValues(12.dp),
            verticalArrangement = Arrangement.spacedBy(12.dp),
        ) {
            items(p.slides.size, key = { it }) { i ->
                DisposableEffect(i) { onDispose { places.remove(i) } }
                val marks = bySlide[i].orEmpty()
                val notes = p.slides[i].notes?.takeIf { showNotes }
                val cached = synchronized(scenes) { scenes[i] }
                val lifted = draggedSlide == i
                Column(
                    Modifier
                        .zIndex(if (lifted) 1f else 0f)
                        .graphicsLayer {
                            if (lifted) {
                                translationY = dragY
                                shadowElevation = 12.dp.toPx()
                            }
                        },
                ) {
                    if (editing) {
                        SlideActionsBar(
                            index = i,
                            count = p.slides.size,
                            grip = Modifier.pointerInput(i, p) {
                                detectDragGestures(
                                    onDragStart = {
                                        chosen = null
                                        draggedSlide = i
                                        dragY = 0f
                                    },
                                    onDrag = { change, amount ->
                                        change.consume()
                                        dragY += amount.y
                                    },
                                    onDragEnd = { dropSlide(i) },
                                    onDragCancel = {
                                        draggedSlide = null
                                        dragY = 0f
                                    },
                                )
                            },
                            dragging = lifted,
                            onUp = { slideAction(edit?.moveSlide(i, i - 1) == true, "Đã chuyển slide ${i + 1} lên.") },
                            onDown = { slideAction(edit?.moveSlide(i, i + 1) == true, "Đã chuyển slide ${i + 1} xuống.") },
                            onDuplicate = {
                                slideAction(edit?.duplicateSlide(i) == true, "Đã nhân bản slide ${i + 1}.")
                            },
                            onDelete = {
                                slideAction(edit?.deleteSlide(i) == true, "Đã xoá slide ${i + 1}. Bấm ↶ để hoàn tác.")
                            },
                            onImage = pickImage?.let { pick ->
                                {
                                    commitEditor()
                                    imageSlide = i
                                    pick()
                                }
                            },
                            modifier = Modifier.padding(bottom = 6.dp),
                        )
                    }
                    SlideCard(
                        p,
                        p.slides[i],
                        cached,
                        sharedCharts,
                        marks,
                        follow,
                        selection = selection?.takeIf { it.slide == i },
                        zoomed = zoomed,
                        handleRadius = { handleRadius / zoom.scale },
                        onScene = { synchronized(scenes) { scenes[i] = it } },
                        modifier = Modifier.onGloballyPositioned { places.set(i, it) },
                        onEditTap = if (editing) { x, y, sc, double, slop ->
                            if (double) editAt(i, sc, x, y) else chooseAt(i, x, y, slop)
                        } else {
                            null
                        },
                        outline = editTarget?.takeIf { it.slide == i }?.hit?.box,
                        chosenBox = (moving?.takeIf { it.slide == i }?.to ?: chosenBox?.takeIf { chosen?.first == i })
                            ?.takeIf { editTarget == null },
                        move = moving?.takeIf { it.slide == i },
                        gripRadius = { with(density) { 6.dp.toPx() } / zoom.scale },
                        showEmpty = editing,
                    )
                    if (notes != null) {
                        SlideNotes(
                            notes,
                            marks[notes].orEmpty(),
                            follow,
                            reveal,
                            notesReset,
                            onTouch = { selection = null },
                            modifier = Modifier.padding(top = 6.dp),
                            onEdit = if (editing) ({ editNotes(i) }) else null,
                        )
                    } else if (editing && showNotes) {
                        AddNotesCard({ editNotes(i) }, Modifier.padding(top = 6.dp))
                    }
                }
            }
        }
        val current by remember(state) { derivedStateOf { state.firstVisibleItemIndex + 1 } }
        val target = editTarget
        if (target != null) {
            CommentEditorPanel(
                title = target.title,
                author = null,
                state = editText,
                accent = EDIT_ACCENT,
                canDelete = false,
                onSave = { commitEditor() },
                onDelete = {},
                onDismiss = { editTarget = null },
                modifier = Modifier
                    .align(Alignment.BottomCenter)
                    .imePadding(),
                placeholder = if (target.hit == null) "Nhập ghi chú thuyết trình…" else "Nhập chữ…",
                maxLines = 8,
            )
        }
        notice?.let { msg ->
            Text(
                text = msg,
                color = Color.White,
                fontSize = 13.sp,
                modifier = Modifier
                    .align(Alignment.TopCenter)
                    .padding(12.dp)
                    .background(Color(0xE0303030), RoundedCornerShape(8.dp))
                    .padding(horizontal = 12.dp, vertical = 8.dp),
            )
        }
        if (p.slides.isNotEmpty() && target == null) {
            Text(
                text = "$current / ${p.slides.size}",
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

/**
 * One slide. [selection] is shown on it; [handleRadius] gives the selection handles' grip radius
 * in pixels of the unzoomed slide. [onScene] hears the laid-out slide once it is ready.
 */
@Composable
private fun SlideCard(
    p: Presentation,
    slide: Slide,
    cachedScene: SlideScene?,
    charts: ChartPainter,
    marks: Map<TextBody, List<Mark>>,
    onLink: (LinkTarget) -> Unit,
    selection: SlideSelection?,
    zoomed: Boolean,
    handleRadius: () -> Float,
    onScene: (SlideScene) -> Unit,
    modifier: Modifier,
    /**
     * In edit mode: hears a tap (double when the flag says so), in slide points, with the laid-out
     * slide and a finger's slop in points.
     */
    onEditTap: ((Float, Float, SlideScene?, Boolean, Float) -> Unit)? = null,
    /** The box being edited, outlined on the slide. */
    outline: EditBox? = null,
    /** The chosen item's box, drawn with its handles. */
    chosenBox: EditBox? = null,
    /** An item being dragged on this slide, drawn where it is going. */
    move: ItemMove? = null,
    /** Radius of the handles of [chosenBox], in pixels of the unzoomed slide. */
    gripRadius: () -> Float = { 0f },
    /** Marks the text boxes with nothing in them, which are otherwise not to be seen. */
    showEmpty: Boolean = false,
) {
    val hints = rememberTextMeasurer()
    val follow by rememberUpdatedState(onLink)
    val editTap by rememberUpdatedState(onEditTap)
    val resolver = LocalFontFamilyResolver.current
    // The slide the scene was laid out for: an edit gives the card a new slide, laid out again.
    val builtFor = remember { arrayOfNulls<Slide>(1) }
    val scene by produceState(cachedScene, slide, resolver) {
        val current = value != null && (builtFor[0] == null || builtFor[0] === slide)
        if (!current) {
            value = withContext(Dispatchers.Default) {
                SlideSceneBuilder(TextMeasurer(resolver, Density(U, 1f), LayoutDirection.Ltr, 0)).build(slide)
            }
        }
        builtFor[0] = slide
    }
    scene?.let { sc -> SideEffect { onScene(sc) } }
    val images = rememberImages(scene?.images ?: emptyList())
    val slideLayer = rememberGraphicsLayer()
    val wPt = p.widthEmu / EMU_PT
    val hPt = p.heightEmu / EMU_PT
    Box(
        modifier
            .fillMaxWidth()
            .aspectRatio(wPt / hPt)
            .shadow(3.dp)
            .background(Color.White)
            .clipToBounds()
            .tapWhere(slide) { pos ->
                // In edit mode a tap chooses an item instead of following a link.
                if (editTap != null) return@tapWhere false
                val s = size.width / wPt
                val sc = scene ?: return@tapWhere false
                val link = slideLinkAt(slide, sc, pos.x / s, pos.y / s, TAP_SLOP_DP * density / s) ?: return@tapWhere false
                follow(link)
                true
            }
            .pointerInput(onEditTap != null) {
                if (editTap == null) return@pointerInput
                // Seen before the list's double tap zoom, which it replaces while editing.
                detectTapGestures(
                    onTap = { pos ->
                        val s = size.width / wPt
                        editTap?.invoke(pos.x / s, pos.y / s, scene, false, TAP_SLOP_DP * density / s)
                    },
                    onDoubleTap = { pos ->
                        val s = size.width / wPt
                        editTap?.invoke(pos.x / s, pos.y / s, scene, true, TAP_SLOP_DP * density / s)
                    },
                )
            }
            .drawWithCache {
                val sc = scene
                val s = size.width / wPt
                val hasOverlay = marks.isNotEmpty() || selection != null || move != null
                if (sc != null && !hasOverlay) {
                    slideLayer.compositingStrategy = if (zoomed) CompositingStrategy.Auto else CompositingStrategy.Offscreen
                    slideLayer.record {
                        scale(s, s, Offset.Zero) {
                            SlidePainter(sc, images, 1f / s, charts).draw(this, slide, wPt, hPt)
                        }
                    }
                }
                onDrawBehind {
                    val cur = scene ?: return@onDrawBehind
                    if (!hasOverlay) {
                        drawLayer(slideLayer)
                    } else {
                        val hr = if (selection != null) handleRadius() / s else 0f
                        scale(s, s, Offset.Zero) {
                            SlidePainter(cur, images, 1f / s, charts, marks, selection, hr, move).draw(this, slide, wPt, hPt)
                        }
                    }
                    if (showEmpty && move == null) {
                        for (box in emptyTextBoxes(slide)) if (box != outline) drawEmptyTextBox(box, s, hints)
                    }
                    outline?.let { drawEditOutline(it, s, EDIT_ACCENT) }
                    chosenBox?.let { drawItemSelection(it, s, gripRadius(), EDIT_ACCENT) }
                }
            },
    )
}

// ---------------------------------------------------------------------- text layout

internal class LaidPara(
    val layout: TextLayoutResult,
    val x: Float,
    val y: Float,
    val visible: Boolean,
    val bullet: TextLayoutResult?,
    val bx: Float,
    val by: Float,
)

internal class LaidText(val paras: List<LaidPara>, val height: Float)

internal class SlideScene(
    val texts: Map<TextBody, LaidText>,
    val rowHeights: Map<TableElement, FloatArray>,
    val images: List<ImageData>,
    val shapes: Map<ShapeElement, ShapePath> = emptyMap(),
    val picClips: Map<PictureElement, Path> = emptyMap(),
)

internal class SlideSceneBuilder(private val measurer: TextMeasurer) {
    fun build(slide: Slide): SlideScene {
        val texts = HashMap<TextBody, LaidText>()
        val rows = HashMap<TableElement, FloatArray>()
        val images = ArrayList<ImageData>()
        val shapes = HashMap<ShapeElement, ShapePath>()
        val picClips = HashMap<PictureElement, Path>()
        (slide.background as? Fill.Picture)?.let { images.add(it.image) }
        for (el in slide.elements) {
            when (el) {
                is ShapeElement -> {
                    (el.fill as? Fill.Picture)?.let { images.add(it.image) }
                    val w = el.xf.w / EMU_PT
                    val h = el.xf.h / EMU_PT
                    shapes[el] = SlideGeometry.build(el.geometry, w, h)
                    el.text?.let { texts[it] = layoutText(it, w) }
                }
                is PictureElement -> {
                    images.add(el.image)
                    if (el.geometry.preset != "rect" || el.geometry.paths.isNotEmpty()) {
                        SlideGeometry.build(el.geometry, el.xf.w / EMU_PT, el.xf.h / EMU_PT).fill?.let { picClips[el] = it }
                    }
                }
                is TableElement -> rows[el] = layoutTable(el, texts)
                is ChartElement -> Unit
            }
        }
        return SlideScene(texts, rows, images.distinct(), shapes, picClips)
    }

    private fun layoutTable(t: TableElement, texts: MutableMap<TextBody, LaidText>): FloatArray {
        val colW = t.columnWidthsEmu.map { it / EMU_PT }
        val heights = FloatArray(t.rows.size) { t.rows[it].heightEmu / EMU_PT }
        t.rows.forEachIndexed { r, row ->
            row.cells.forEachIndexed { c, cell ->
                if (cell.merged) return@forEachIndexed
                val w = (c until min(c + cell.gridSpan, colW.size)).sumOf { colW[it].toDouble() }.toFloat()
                val lt = layoutText(cell.text, w)
                texts[cell.text] = lt
                if (cell.rowSpan <= 1) {
                    heights[r] = max(heights[r], lt.height + (cell.text.insetTop + cell.text.insetBottom) / EMU_PT)
                }
            }
        }
        return heights
    }

    private fun runStyle(r: TextRun, scale: Float): SpanStyle {
        val font = OfficeFonts.resolve(r.font)
        val decorations = listOfNotNull(
            if (r.underline) TextDecoration.Underline else null,
            if (r.strike) TextDecoration.LineThrough else null,
        )
        val scripted = r.baseline != 0f
        return SpanStyle(
            color = Color(r.color),
            fontSize = (r.sizePt * scale * if (scripted) 0.67f else 1f).sp,
            fontWeight = if (r.bold) FontWeight.Bold else FontWeight.Normal,
            fontStyle = if (r.italic) FontStyle.Italic else FontStyle.Normal,
            fontFamily = font.family,
            textDecoration = if (decorations.isEmpty()) null else TextDecoration.combine(decorations),
            background = r.highlight?.let { Color(it) } ?: Color.Unspecified,
            baselineShift = if (scripted) BaselineShift(r.baseline) else null,
            textGeometricTransform = if (font.scaleX != 1f) TextGeometricTransform(scaleX = font.scaleX) else null,
        )
    }

    fun layoutText(body: TextBody, boxW: Float): LaidText {
        val innerW = (boxW - (body.insetLeft + body.insetRight) / EMU_PT).coerceAtLeast(1f)
        val scale = body.fontScale.takeIf { it > 0f } ?: 1f
        val out = ArrayList<LaidPara>()
        var y = 0f
        body.paragraphs.forEachIndexed { i, p ->
            val runs = p.runs.filter { it.text.isNotEmpty() }
            val maxSize = runs.maxOfOrNull { it.sizePt * scale } ?: (p.endSizePt * scale)
            val lineH = p.lineSpacing?.points
                ?: (maxSize * 1.2f * ((p.lineSpacing?.percent ?: 1f) - body.lineSpaceReduction).coerceAtLeast(0.3f))
            fun spacing(sp: Spacing?): Float = sp?.points ?: sp?.percent?.let { it * maxSize * 1.2f } ?: 0f
            // PowerPoint ignores the space before the first paragraph of a text box.
            if (i > 0) y += spacing(p.spaceBefore)

            val text: AnnotatedString = if (runs.isEmpty()) {
                AnnotatedString(" ")
            } else {
                // Same text as paragraphText, which find searches.
                buildAnnotatedString { runs.forEach { r -> withStyle(runStyle(r, scale)) { append(r.text.replace('\t', ' ')) } } }
            }
            val marginLeft = p.marginLeftEmu / EMU_PT
            val indent = p.indentEmu / EMU_PT
            val first = runs.firstOrNull()
            val bullet = p.bullet?.takeIf { runs.isNotEmpty() }?.let { b ->
                measurer.measure(
                    b.text,
                    TextStyle(
                        color = Color(b.color ?: first?.color ?: BLACK),
                        fontSize = ((first?.sizePt ?: p.endSizePt) * scale * b.sizePct).sp,
                        fontFamily = OfficeFonts.resolve(b.font ?: first?.font).family,
                    ),
                )
            }
            val bulletX = marginLeft + indent
            val textLeft: Float
            val textIndent: TextIndent
            if (bullet != null) {
                textLeft = marginLeft
                textIndent = TextIndent(max(0f, bulletX + bullet.size.width / U - marginLeft).sp, 0.sp)
            } else {
                textLeft = marginLeft + min(indent, 0f)
                textIndent = TextIndent(max(indent, 0f).sp, max(-indent, 0f).sp)
            }
            val avail = (innerW - textLeft).coerceAtLeast(1f)
            val style = TextStyle(
                color = Color(first?.color ?: BLACK),
                fontSize = maxSize.sp,
                textAlign = when (p.align) {
                    HAlign.CENTER -> TextAlign.Center
                    HAlign.RIGHT -> TextAlign.Right
                    HAlign.JUSTIFY -> TextAlign.Justify
                    HAlign.LEFT -> TextAlign.Left
                },
                textIndent = textIndent,
                lineHeight = lineH.sp,
                lineHeightStyle = LineHeightStyle(LineHeightStyle.Alignment.Bottom, LineHeightStyle.Trim.None),
            )
            val layout = if (body.wrap) {
                measurer.measure(text, style, constraints = Constraints.fixedWidth((avail * U).roundToInt().coerceAtLeast(1)))
            } else {
                measurer.measure(text, style, softWrap = false)
            }
            val lw = layout.size.width / U
            val x = if (body.wrap) {
                textLeft
            } else {
                textLeft + when (p.align) {
                    HAlign.CENTER -> (avail - lw) / 2
                    HAlign.RIGHT -> avail - lw
                    else -> 0f
                }
            }
            val by = if (bullet != null) y + layout.firstBaseline / U - bullet.firstBaseline / U else 0f
            out.add(LaidPara(layout, x, y, runs.isNotEmpty(), bullet, bulletX, by))
            y += layout.size.height / U + spacing(p.spaceAfter)
        }
        return LaidText(out, y)
    }
}

// ---------------------------------------------------------------------- drawing

/** Draws SmartArt [Diagram]s inside Word pages or Excel sheets using the slide shape painter. */
internal class DiagramPainter(private val measurer: TextMeasurer, private val charts: ChartPainter) {
    private val cache = java.util.WeakHashMap<Diagram, Pair<Slide, SlideScene>>()

    fun draw(
        scope: DrawScope,
        diagram: Diagram,
        x: Float,
        y: Float,
        wPt: Float,
        hPt: Float,
        images: Map<ImageData, ImageBitmap>,
        px: Float,
    ) {
        if (wPt <= 0f || hPt <= 0f || diagram.widthEmu <= 0f || diagram.heightEmu <= 0f) return
        val (slide, scene) = cache.getOrPut(diagram) {
            val s = Slide(null, diagram.elements)
            s to SlideSceneBuilder(measurer).build(s)
        }
        val dw = diagram.widthEmu / EMU_PT
        val dh = diagram.heightEmu / EMU_PT
        val sx = wPt / dw
        val sy = hPt / dh
        with(scope) {
            clipRect(x, y, x + wPt, y + hPt) {
                translate(x, y) {
                    scale(sx, sy, pivot = Offset.Zero) {
                        SlidePainter(scene, images, px / max(sx, sy), charts).draw(this, slide, dw, dh)
                    }
                }
            }
        }
    }
}

private class SlidePainter(
    val scene: SlideScene,
    val images: Map<ImageData, ImageBitmap>,
    /** One device pixel, in points. */
    val px: Float,
    val charts: ChartPainter,
    /** Find matches to highlight, by text body. */
    val marks: Map<TextBody, List<Mark>> = emptyMap(),
    /** Selected text to tint, with handles of radius [handleRadius] points at its ends. */
    val selection: SlideSelection? = null,
    val handleRadius: Float = 0f,
    /** An item being dragged: its elements are drawn in its new box. */
    val move: ItemMove? = null,
) {
    fun draw(scope: DrawScope, slide: Slide, wPt: Float, hPt: Float) {
        slide.background?.let { bg ->
            if (bg is Fill.Solid) scope.drawRect(Color(bg.color), Offset.Zero, androidx.compose.ui.geometry.Size(wPt, hPt))
            else scope.drawFill(bg, rectPath(wPt, hPt), wPt, hPt)
        }
        for (el in slide.elements) {
            val m = move?.takeIf { el.source?.item == it.item }
            if (m != null) scope.withTransform({ applyMove(m) }) { element(this, el) } else element(scope, el)
        }
    }

    private fun element(scope: DrawScope, el: SlideElement) {
        run {
            when (el) {
                is ShapeElement -> drawShape(scope, el)
                is PictureElement -> drawPicture(scope, el)
                is TableElement -> drawTable(scope, el)
                is ChartElement -> with(scope) {
                    inBox(el.xf, mirror = false) { w, h -> charts.draw(this, el.chart, 0f, 0f, w, h, px) }
                }
            }
        }
    }

    private fun rectPath(w: Float, h: Float) = Path().apply {
        moveTo(0f, 0f)
        lineTo(w, 0f)
        lineTo(w, h)
        lineTo(0f, h)
        close()
    }

    private fun DrawScope.drawFill(fill: Fill, path: Path, w: Float, h: Float) {
        when (fill) {
            is Fill.Solid -> drawPath(path, Color(fill.color))
            is Fill.Gradient -> {
                val stops = fill.stops.sortedBy { it.first }.map { it.first.coerceIn(0f, 1f) to Color(it.second) }.toTypedArray()
                when {
                    stops.isEmpty() -> return
                    stops.size == 1 -> drawPath(path, stops[0].second)
                    fill.radial -> drawPath(
                        path,
                        Brush.radialGradient(*stops, center = Offset(w / 2, h / 2), radius = max(hypot(w, h) / 2, 1f)),
                    )
                    else -> {
                        val a = Math.toRadians(fill.angle.toDouble())
                        val dx = cos(a).toFloat()
                        val dy = sin(a).toFloat()
                        val half = (abs(w * dx) + abs(h * dy)) / 2
                        val c = Offset(w / 2, h / 2)
                        val d = Offset(dx * half, dy * half)
                        drawPath(path, Brush.linearGradient(*stops, start = c - d, end = c + d))
                    }
                }
            }
            is Fill.Picture -> {
                val bmp = images[fill.image] ?: return
                clipPath(path) { drawImageRect(bmp, 0f, 0f, w, h) }
            }
        }
    }

    /** Runs [block] in the element's box (points), rotated; [mirror] also applies the flips. */
    private inline fun DrawScope.inBox(xf: Transform, mirror: Boolean, block: DrawScope.(Float, Float) -> Unit) {
        val w = xf.w / EMU_PT
        val h = xf.h / EMU_PT
        val c = Offset(w / 2, h / 2)
        withTransform({
            translate(xf.x / EMU_PT, xf.y / EMU_PT)
            if (xf.rotation != 0f) rotate(xf.rotation, c)
            if (mirror && (xf.flipH || xf.flipV)) scale(if (xf.flipH) -1f else 1f, if (xf.flipV) -1f else 1f, c)
            // Text is never mirrored; a vertical flip turns it upside down.
            if (!mirror && xf.flipV) rotate(180f, c)
        }) { block(w, h) }
    }

    private fun drawShape(scope: DrawScope, el: ShapeElement) = with(scope) {
        inBox(el.xf, mirror = true) { w, h ->
            val sp = scene.shapes[el] ?: SlideGeometry.build(el.geometry, w, h)
            val fill = el.fill
            val fillPath = sp.fill
            if (fill != null && fillPath != null) drawFill(fill, fillPath, w, h)
            el.line?.let { ln ->
                val lw = max(ln.widthEmu / EMU_PT, px)
                val color = Color(ln.color)
                drawPath(
                    sp.stroke, color,
                    style = Stroke(
                        width = lw,
                        cap = StrokeCap.Butt,
                        join = StrokeJoin.Miter,
                        pathEffect = if (ln.dashed) slideDash(lw * 4, lw * 3) else null,
                    ),
                )
                if (ln.headArrow) sp.start?.let { arrow(it.first, it.second, lw, color) }
                if (ln.tailArrow) sp.end?.let { arrow(it.first, it.second, lw, color) }
            }
        }
        val body = el.text ?: return@with
        val laid = scene.texts[body] ?: return@with
        inBox(el.xf, mirror = false) { w, h -> drawTextBody(body, laid, w, h) }
    }

    /** An arrowhead with its tip at [tip], pointing away from [from]. */
    private fun DrawScope.arrow(tip: Offset, from: Offset, lw: Float, color: Color) {
        val d = tip - from
        val len = d.getDistance()
        if (len < 0.001f) return
        val u = Offset(d.x / len, d.y / len)
        val n = Offset(-u.y, u.x)
        val l = max(lw * 3f, 4f)
        val hw = max(lw * 1.75f, 2.5f)
        val base = tip - u * l
        val p = Path().apply {
            moveTo(tip.x, tip.y)
            lineTo(base.x + n.x * hw, base.y + n.y * hw)
            lineTo(base.x - n.x * hw, base.y - n.y * hw)
            close()
        }
        drawPath(p, color)
    }

    private fun DrawScope.drawTextBody(body: TextBody, laid: LaidText, w: Float, h: Float) {
        val dy = textTop(body, laid, h)
        val found = marks[body]
        val sel = selection?.takeIf { it.body === body }
        val selected = sel?.let { slideSelectedRanges(laid, it.start, it.end).toMap() }
        translate(body.insetLeft / EMU_PT, dy) {
            laid.paras.forEachIndexed { i, p ->
                if (!p.visible) return@forEachIndexed
                translate(p.x, p.y) {
                    scale(1f / U, 1f / U, Offset.Zero) {
                        // Highlights go under the text, like a highlighter pen.
                        found?.forEach { m ->
                            val end = (m.range.last + 1).coerceAtMost(p.layout.layoutInput.text.length)
                            if (m.para == i && m.range.first < end) {
                                drawPath(p.layout.getPathForRange(m.range.first, end), if (m.current) CURRENT_MARK else MARK)
                            }
                        }
                        selected?.get(i)?.let { r -> if (!r.isEmpty()) drawPath(p.layout.getPathForRange(r.first, r.last + 1), SELECTION) }
                        drawText(p.layout)
                    }
                }
                p.bullet?.let { b -> translate(p.bx, p.by) { scale(1f / U, 1f / U, Offset.Zero) { drawText(b) } } }
            }
            if (sel != null) {
                for (hd in Handle.entries) {
                    val (x, _, bottom) = slideHandleLine(laid, sel.start, sel.end, hd) ?: continue
                    drawSelectionHandle(hd, x, bottom, handleRadius)
                }
            }
        }
    }

    private fun drawPicture(scope: DrawScope, el: PictureElement) = with(scope) {
        inBox(el.xf, mirror = true) { w, h ->
            val bmp = images[el.image]
            val clip = scene.picClips[el]
            if (bmp != null) {
                val l = el.cropLeft.coerceIn(0f, 0.99f)
                val t = el.cropTop.coerceIn(0f, 0.99f)
                val r = el.cropRight.coerceIn(0f, 0.99f - l)
                val b = el.cropBottom.coerceIn(0f, 0.99f - t)
                val src = IntOffset((bmp.width * l).toInt(), (bmp.height * t).toInt())
                val srcSize = IntSize(
                    (bmp.width * (1 - l - r)).toInt().coerceIn(1, max(1, bmp.width - src.x)),
                    (bmp.height * (1 - t - b)).toInt().coerceIn(1, max(1, bmp.height - src.y)),
                )
                if (clip != null) {
                    clipPath(clip) { drawImageRect(bmp, 0f, 0f, w, h, src, srcSize) }
                } else {
                    drawImageRect(bmp, 0f, 0f, w, h, src, srcSize)
                }
            } else {
                drawMissingImage(0f, 0f, w, h, px)
            }
            el.line?.let { ln -> drawPath(clip ?: rectPath(w, h), Color(ln.color), style = Stroke(max(ln.widthEmu / EMU_PT, px))) }
        }
    }

    private fun drawTable(scope: DrawScope, t: TableElement) = with(scope) {
        val (colX, rowY) = tableGrid(scene, t)
        translate(t.xf.x / EMU_PT, t.xf.y / EMU_PT) {
            val edges = ArrayList<FloatArray>()
            val lines = ArrayList<BorderLine>()
            t.rows.forEachIndexed { r, row ->
                row.cells.forEachIndexed { c, cell ->
                    if (cell.merged || c >= colX.size - 1) return@forEachIndexed
                    val x = colX[c]
                    val y = rowY[r]
                    val w = colX[min(c + cell.gridSpan, colX.size - 1)] - x
                    val h = rowY[min(r + cell.rowSpan, rowY.size - 1)] - y
                    translate(x, y) {
                        cell.fill?.let { f ->
                            if (f is Fill.Solid) drawRect(Color(f.color), Offset.Zero, androidx.compose.ui.geometry.Size(w, h))
                            else drawFill(f, rectPath(w, h), w, h)
                        }
                        scene.texts[cell.text]?.let { drawTextBody(cell.text, it, w, h) }
                    }
                    val bd = cell.borders
                    fun add(b: BorderLine?, x1: Float, y1: Float, x2: Float, y2: Float) {
                        if (b == null) return
                        lines.add(b)
                        edges.add(floatArrayOf(x1, y1, x2, y2))
                    }
                    add(bd.top, x, y, x + w, y)
                    add(bd.bottom, x, y + h, x + w, y + h)
                    add(bd.left, x, y, x, y + h)
                    add(bd.right, x + w, y, x + w, y + h)
                }
            }
            // Borders go on top of every cell's fill.
            lines.forEachIndexed { i, b ->
                val e = edges[i]
                val lw = max(b.widthPt, px)
                drawLine(
                    Color(b.color), Offset(e[0], e[1]), Offset(e[2], e[3]), lw,
                    pathEffect = if (b.dashed) slideDash(lw * 3, lw * 2) else null,
                )
            }
        }
    }
}

private val slideDashCache = HashMap<Int, PathEffect>()

private fun slideDash(on: Float, off: Float): PathEffect {
    val k = ((on * 100f).roundToInt() shl 16) xor (off * 100f).roundToInt()
    return slideDashCache.getOrPut(k) { PathEffect.dashPathEffect(floatArrayOf(on, off)) }
}
