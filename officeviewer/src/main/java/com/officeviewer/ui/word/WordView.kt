package com.officeviewer.ui.word

import androidx.compose.foundation.Canvas
import androidx.compose.foundation.background
import androidx.compose.foundation.layout.Arrangement
import androidx.compose.foundation.layout.Box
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
import androidx.compose.ui.draw.shadow
import androidx.compose.ui.geometry.Offset
import androidx.compose.ui.geometry.Size
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.graphics.ImageBitmap
import androidx.compose.ui.graphics.PathEffect
import androidx.compose.ui.graphics.drawscope.DrawScope
import androidx.compose.ui.graphics.drawscope.clipRect
import androidx.compose.ui.graphics.drawscope.scale
import androidx.compose.ui.graphics.drawscope.translate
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
import androidx.compose.ui.unit.IntSize
import com.officeviewer.internal.TextSearch
import com.officeviewer.model.ImageData
import com.officeviewer.ui.OfficeFindState
import kotlinx.coroutines.delay
import kotlin.math.max
import kotlin.math.min
import kotlin.math.roundToInt
import com.officeviewer.model.WordDocument
import com.officeviewer.ui.ZoomableLazyColumn
import com.officeviewer.ui.chart.ChartPainter
import com.officeviewer.ui.drawImageRect
import com.officeviewer.ui.drawMissingImage
import com.officeviewer.ui.rememberImages
import kotlinx.coroutines.Dispatchers
import kotlinx.coroutines.withContext

/** Shows a Word document as pages, like Word's print layout. */
@Composable
internal fun WordView(doc: WordDocument, modifier: Modifier = Modifier, find: OfficeFindState? = null) {
    val resolver = LocalFontFamilyResolver.current
    val charts = remember(resolver) { ChartPainter(TextMeasurer(resolver, Density(U, 1f), LayoutDirection.Ltr, 0), U) }
    val pages by produceState<List<Page>?>(null, doc, resolver) {
        value = withContext(Dispatchers.Default) {
            WordLayoutEngine(doc, TextMeasurer(resolver, Density(U, 1f), LayoutDirection.Ltr, 0)).layout()
        }
    }
    val state = rememberLazyListState()
    var viewport by remember { mutableStateOf(IntSize.Zero) }
    val padPx = with(LocalDensity.current) { PAGE_GAP.toPx() }

    // Find: count the matches of the query once it stops changing, then show the first one
    // on or after the page in view.
    var matches by remember(doc) { mutableStateOf<List<WordMatch>>(emptyList()) }
    val query = find?.takeIf { it.isOpen }?.query
    LaunchedEffect(pages, query) {
        val list = pages ?: return@LaunchedEffect
        val folded = query?.let { TextSearch.query(it) }
        if (find == null || folded == null) {
            matches = emptyList()
            find?.setResults(null, -1)
            return@LaunchedEffect
        }
        find.setResults(null, -1)
        delay(150)
        val found = withContext(Dispatchers.Default) { findInPages(list, folded) }
        matches = found
        val visible = state.firstVisibleItemIndex
        find.setResults(found.size, found.indexOfFirst { it.page >= visible }.coerceAtLeast(0))
    }
    val current = find?.current ?: -1
    LaunchedEffect(matches, current) {
        val m = matches.getOrNull(current) ?: return@LaunchedEffect
        val page = pages?.getOrNull(m.page) ?: return@LaunchedEffect
        if (viewport.width == 0) return@LaunchedEffect
        // Put the match a quarter of the way down the screen.
        val s = (viewport.width - 2 * padPx) / page.widthPt
        val offset = (m.rects[0].top * s - viewport.height / 4f).roundToInt()
        state.animateScrollToItem(m.page, offset.coerceAtLeast(0))
        if (offset < 0) state.animateScrollBy(offset.toFloat())
    }
    val byPage = remember(matches) { matches.withIndex().groupBy { it.value.page } }

    Box(modifier.background(Color(0xFFE3E3E3)).onSizeChanged { viewport = it }) {
        val list = pages
        if (list == null) {
            CircularProgressIndicator(Modifier.align(Alignment.Center))
        } else {
            ZoomableLazyColumn(
                modifier = Modifier.fillMaxSize(),
                state = state,
                contentPadding = PaddingValues(PAGE_GAP),
                verticalArrangement = Arrangement.spacedBy(PAGE_GAP),
            ) {
                items(list.size) { i ->
                    val onPage = byPage[i].orEmpty()
                    PageView(
                        list[i],
                        charts,
                        marks = onPage.filter { it.index != current }.flatMap { it.value.rects },
                        currentMarks = onPage.firstOrNull { it.index == current }?.value?.rects.orEmpty(),
                    )
                }
            }
            val current by remember(state) { derivedStateOf { state.firstVisibleItemIndex + 1 } }
            Text(
                text = "$current / ${list.size}",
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

private val PAGE_GAP = 12.dp
private val MARK = Color(0x66FFD600)
private val CURRENT_MARK = Color(0x99FF8C00)

/** One match of a find: its page and the boxes to highlight, in points on that page. */
internal class WordMatch(val page: Int, val rects: List<Rect>)

/** Matches of [folded] (see [TextSearch.query]) in the text of [pages], in reading order. */
internal fun findInPages(pages: List<Page>, folded: String): List<WordMatch> {
    val out = ArrayList<WordMatch>()
    pages.forEachIndexed { pi, page ->
        for (op in page.ops) {
            if (op !is TextOp) continue
            val layout = op.layout
            for (range in TextSearch.findAll(layout.layoutInput.text.text, folded)) {
                // One box per line the match covers, only for lines shown on this page.
                val boxes = ArrayList<Rect>()
                var line = -1
                var box: Rect? = null
                for (i in range) {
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
                if (boxes.isEmpty()) continue
                out.add(WordMatch(pi, boxes.map { Rect(op.x + it.left / U, op.y + it.top / U, op.x + it.right / U, op.y + it.bottom / U) }))
            }
        }
    }
    return out
}

@Composable
private fun PageView(page: Page, charts: ChartPainter, marks: List<Rect>, currentMarks: List<Rect>) {
    val images = rememberImages(page.images)
    Canvas(
        Modifier
            .fillMaxWidth()
            .aspectRatio(page.widthPt / page.heightPt)
            .shadow(3.dp)
            .background(Color.White),
    ) {
        val s = size.width / page.widthPt
        scale(s, s, pivot = Offset.Zero) {
            for (op in page.behind) drawOp(op, images, page, s, charts)
            for (op in page.ops) drawOp(op, images, page, s, charts)
            for (r in marks) drawRect(MARK, r.topLeft, r.size)
            for (r in currentMarks) drawRect(CURRENT_MARK, r.topLeft, r.size)
        }
    }
}

private fun DrawScope.drawOp(op: PageOp, images: Map<ImageData, ImageBitmap>, page: Page, scale: Float, charts: ChartPainter) {
    when (op) {
        is RectOp -> drawRect(Color(op.color), Offset(op.x, op.y), Size(op.w, op.h))
        is LineOp -> drawLine(
            color = Color(op.color),
            start = Offset(op.x1, op.y1),
            end = Offset(op.x2, op.y2),
            strokeWidth = op.width,
            pathEffect = if (op.dashed) PathEffect.dashPathEffect(floatArrayOf(op.width * 3, op.width * 2)) else null,
        )
        is ImageOp -> {
            if (op.chart != null) {
                charts.draw(this, op.chart, op.x, op.y, op.w, op.h, 1f / scale)
                return
            }
            val bmp = op.image?.let { images[it] }
            if (bmp != null) drawImageRect(bmp, op.x, op.y, op.w, op.h) else drawMissingImage(op.x, op.y, op.w, op.h, 1f / scale)
        }
        is TextOp -> {
            // Clip only where a paragraph was split across pages, so tall accents are never cut.
            val full = op.layout.size.height / U
            val top = if (op.clipTop > 0.01f) op.y + op.clipTop else -page.heightPt
            val bottom = if (op.clipBottom < full - 0.01f) op.y + op.clipBottom else page.heightPt * 2
            clipRect(-page.widthPt, top, page.widthPt * 2, bottom) {
                translate(op.x, op.y) {
                    scale(1f / U, 1f / U, pivot = Offset.Zero) {
                        drawText(op.layout)
                        for ((r, img) in op.images) {
                            val bmp = images[img]
                            if (bmp != null) drawImageRect(bmp, r.left, r.top, r.width, r.height)
                            else drawMissingImage(r.left, r.top, r.width, r.height, U / scale)
                        }
                        for (l in op.leaders) drawLeader(l)
                    }
                    for ((r, chart) in op.charts) {
                        charts.draw(this, chart, r.left / U, r.top / U, r.width / U, r.height / U, 1f / scale)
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
            pathEffect = PathEffect.dashPathEffect(floatArrayOf(h * 0.3f, h * 0.2f)),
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
