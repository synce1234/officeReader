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
import com.officeviewer.model.ImageData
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
internal fun WordView(doc: WordDocument, modifier: Modifier = Modifier) {
    val resolver = LocalFontFamilyResolver.current
    val charts = remember(resolver) { ChartPainter(TextMeasurer(resolver, Density(U, 1f), LayoutDirection.Ltr, 0), U) }
    val pages by produceState<List<Page>?>(null, doc, resolver) {
        value = withContext(Dispatchers.Default) {
            WordLayoutEngine(doc, TextMeasurer(resolver, Density(U, 1f), LayoutDirection.Ltr, 0)).layout()
        }
    }
    Box(modifier.background(Color(0xFFE3E3E3))) {
        val list = pages
        if (list == null) {
            CircularProgressIndicator(Modifier.align(Alignment.Center))
        } else {
            val state = rememberLazyListState()
            ZoomableLazyColumn(
                modifier = Modifier.fillMaxSize(),
                state = state,
                contentPadding = PaddingValues(12.dp),
                verticalArrangement = Arrangement.spacedBy(12.dp),
            ) {
                items(list.size) { i -> PageView(list[i], charts) }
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

@Composable
private fun PageView(page: Page, charts: ChartPainter) {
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
