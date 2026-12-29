package com.officeviewer.ui

import androidx.compose.foundation.gestures.waitForUpOrCancellation
import android.graphics.BitmapFactory
import android.util.LruCache
import androidx.compose.foundation.gestures.awaitEachGesture
import androidx.compose.foundation.gestures.awaitFirstDown
import androidx.compose.foundation.gestures.calculateCentroid
import androidx.compose.foundation.gestures.calculatePan
import androidx.compose.foundation.gestures.calculateZoom
import androidx.compose.foundation.gestures.detectTapGestures
import androidx.compose.foundation.layout.Arrangement
import androidx.compose.foundation.layout.BoxWithConstraints
import androidx.compose.foundation.layout.PaddingValues
import androidx.compose.foundation.layout.Spacer
import androidx.compose.foundation.layout.fillMaxSize
import androidx.compose.foundation.layout.height
import androidx.compose.foundation.lazy.LazyColumn
import androidx.compose.foundation.lazy.LazyListScope
import androidx.compose.foundation.lazy.LazyListState
import androidx.compose.foundation.lazy.rememberLazyListState
import androidx.compose.runtime.Composable
import androidx.compose.runtime.getValue
import androidx.compose.runtime.mutableFloatStateOf
import androidx.compose.runtime.produceState
import androidx.compose.runtime.remember
import androidx.compose.runtime.setValue
import androidx.compose.ui.Modifier
import androidx.compose.ui.draw.clipToBounds
import androidx.compose.ui.geometry.Offset
import androidx.compose.ui.geometry.Size
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.graphics.FilterQuality
import androidx.compose.ui.graphics.ImageBitmap
import androidx.compose.ui.graphics.TransformOrigin
import androidx.compose.ui.graphics.asImageBitmap
import androidx.compose.ui.graphics.drawscope.DrawScope
import androidx.compose.ui.graphics.drawscope.Stroke
import androidx.compose.ui.graphics.drawscope.withTransform
import androidx.compose.ui.graphics.graphicsLayer
import androidx.compose.ui.input.pointer.PointerEventPass
import androidx.compose.ui.input.pointer.PointerInputScope
import androidx.compose.ui.input.pointer.pointerInput
import androidx.compose.ui.platform.LocalDensity
import androidx.compose.ui.unit.IntOffset
import androidx.compose.ui.unit.IntSize
import com.officeviewer.model.ImageData
import com.officeviewer.model.PictureLook
import kotlinx.coroutines.Dispatchers
import kotlinx.coroutines.withContext
import java.util.Collections
import java.util.WeakHashMap
import kotlin.math.max
import kotlin.math.roundToInt

/** Decodes pictures once and keeps them in a memory-bounded cache. */
internal object ImageCache {
    private val cache = object : LruCache<ImageData, ImageBitmap>(64 * 1024 * 1024) {
        override fun sizeOf(key: ImageData, value: ImageBitmap) = value.width * value.height * 4
    }
    private val failed: MutableSet<ImageData> = Collections.synchronizedSet(Collections.newSetFromMap(WeakHashMap()))

    fun cached(img: ImageData): ImageBitmap? = synchronized(cache) { cache.get(img) }

    fun decode(img: ImageData, maxDim: Int = 2048): ImageBitmap? {
        cached(img)?.let { return it }
        if (!img.isRenderable || img in failed) return null
        val bmp = if (img.format == "emf" || img.format == "wmf") {
            MetafileRenderer.render(img.bytes, img.format, maxDim)
        } else {
            val bounds = BitmapFactory.Options().apply { inJustDecodeBounds = true }
            BitmapFactory.decodeByteArray(img.bytes, 0, img.bytes.size, bounds)
            if (bounds.outWidth > 0 && bounds.outHeight > 0) {
                var sample = 1
                while (max(bounds.outWidth, bounds.outHeight) / sample > maxDim) sample *= 2
                try {
                    BitmapFactory.decodeByteArray(img.bytes, 0, img.bytes.size, BitmapFactory.Options().apply { inSampleSize = sample })
                } catch (e: OutOfMemoryError) {
                    null
                }
            } else {
                null
            }
        }
        if (bmp == null) {
            failed.add(img)
            return null
        }
        val ib = bmp.asImageBitmap()
        synchronized(cache) { cache.put(img, ib) }
        return ib
    }

    /** Decodes any uncached renderable images in [images] ahead of time (call off the main thread). */
    fun prefetch(images: List<ImageData>) {
        for (i in images.indices) {
            val img = images[i]
            if (img.isRenderable && cached(img) == null) decode(img)
        }
    }
}

/** Decodes [images] off the main thread; the map fills in once they are ready. */
@Composable
internal fun rememberImages(images: List<ImageData>): Map<ImageData, ImageBitmap> {
    val state = produceState(
        initialValue = images.mapNotNull { i -> ImageCache.cached(i)?.let { i to it } }.toMap(),
        images,
    ) {
        // It may still hold the pictures of what was shown here before.
        if (images.any { it.isRenderable && it !in value }) {
            value = withContext(Dispatchers.IO) { images.mapNotNull { i -> ImageCache.decode(i)?.let { i to it } }.toMap() }
        }
    }
    return state.value
}

/** Draws [bmp] (or the part of it at [srcOffset], [srcSize]) stretched into x, y, w, h. */
internal fun DrawScope.drawImageRect(
    bmp: ImageBitmap,
    x: Float,
    y: Float,
    w: Float,
    h: Float,
    srcOffset: IntOffset = IntOffset.Zero,
    srcSize: IntSize = IntSize(bmp.width, bmp.height),
) {
    if (w <= 0f || h <= 0f || srcSize.width <= 0 || srcSize.height <= 0) return
    withTransform({
        translate(x, y)
        scale(w / srcSize.width, h / srcSize.height, Offset.Zero)
    }) {
        drawImage(bmp, srcOffset, srcSize, IntOffset.Zero, srcSize, filterQuality = FilterQuality.Medium)
    }
}

/**
 * Draws [bmp] stretched into x, y, w, h without what is cut off its sides, [left] to [bottom] in parts of it. Where less than
 * nothing is cut off, there is room without picture.
 */
internal fun DrawScope.drawCropped(bmp: ImageBitmap, x: Float, y: Float, w: Float, h: Float, left: Float, top: Float, right: Float, bottom: Float) {
    /** Where the picture starts and ends in its box, and in itself, each in parts of the whole. */
    fun along(from: Float, to: Float): FloatArray {
        val a = from.coerceAtMost(0.99f)
        val b = 1f - to.coerceAtMost(0.99f - a)
        val first = a.coerceAtLeast(0f)
        val last = b.coerceAtMost(1f)
        return floatArrayOf((first - a) / (b - a), (last - a) / (b - a), first, last)
    }
    val (x0, x1, fromX, toX) = along(left, right)
    val (y0, y1, fromY, toY) = along(top, bottom)
    val src = IntOffset((bmp.width * fromX).toInt(), (bmp.height * fromY).toInt())
    val size = IntSize(
        (bmp.width * (toX - fromX)).toInt().coerceIn(1, max(1, bmp.width - src.x)),
        (bmp.height * (toY - fromY)).toInt().coerceIn(1, max(1, bmp.height - src.y)),
    )
    drawImageRect(bmp, x + x0 * w, y + y0 * h, (x1 - x0) * w, (y1 - y0) * h, src, size)
}

/** Draws [bmp], or what stands for one that cannot be shown, as [look] says in the room x, y, w, h, with [unit] to a point. */
internal fun DrawScope.drawPicture(bmp: ImageBitmap?, look: PictureLook, x: Float, y: Float, w: Float, h: Float, unit: Float, strokeWidth: Float) {
    val left = x + look.roomLeftPt * unit
    val top = y + look.roomTopPt * unit
    val width = w - (look.roomLeftPt + look.roomRightPt) * unit
    val height = h - (look.roomTopPt + look.roomBottomPt) * unit
    val middle = Offset(left + width / 2, top + height / 2)
    withTransform({
        if (look.rotation != 0f) rotate(look.rotation, middle)
        if (look.flipH || look.flipV) scale(if (look.flipH) -1f else 1f, if (look.flipV) -1f else 1f, middle)
    }) {
        if (bmp != null) drawCropped(bmp, left, top, width, height, look.cropLeft, look.cropTop, look.cropRight, look.cropBottom)
        else drawMissingImage(left, top, width, height, strokeWidth)
    }
}

/** Placeholder for pictures Android cannot decode (TIFF, SVG). */
internal fun DrawScope.drawMissingImage(x: Float, y: Float, w: Float, h: Float, strokeWidth: Float) {
    drawRect(Color(0xFFF2F2F2), Offset(x, y), Size(w, h))
    drawRect(Color(0xFFBDBDBD), Offset(x, y), Size(w, h), style = Stroke(strokeWidth))
    drawLine(Color(0xFFD0D0D0), Offset(x, y), Offset(x + w, y + h), strokeWidth)
    drawLine(Color(0xFFD0D0D0), Offset(x + w, y), Offset(x, y + h), strokeWidth)
}

/** How far a [ZoomableLazyColumn] is zoomed in, and how far its zoomed content is panned. */
internal class ZoomState {
    /** 1 shows the list at its width; up to 5. */
    var scale by mutableFloatStateOf(1f)

    /** Horizontal shift of the zoomed content, in pixels, at most 0. */
    var offsetX by mutableFloatStateOf(0f)
}

/**
 * A vertical list that can be pinch-zoomed (1x to 5x) and panned sideways when zoomed;
 * double tap toggles zoom. Items are laid out at the unzoomed width, so zooming never
 * re-flows the content. Touches that gestures in front have used up are left alone.
 */
@Composable
internal fun ZoomableLazyColumn(
    modifier: Modifier = Modifier,
    state: LazyListState = rememberLazyListState(),
    zoom: ZoomState = remember { ZoomState() },
    contentPadding: PaddingValues = PaddingValues(),
    verticalArrangement: Arrangement.Vertical = Arrangement.Top,
    content: LazyListScope.() -> Unit,
) {
    BoxWithConstraints(modifier.clipToBounds()) {
        val w = constraints.maxWidth
        val h = constraints.maxHeight
        val density = LocalDensity.current
        fun clampX(x: Float, s: Float) = x.coerceIn(w - w * s, 0f)

        // Gesture positions below are in viewport (screen) pixels; the list itself is scaled.
        fun zoomAround(c: Offset, new: Float, panX: Float = 0f, panY: Float = 0f) {
            val old = zoom.scale
            zoom.offsetX = clampX(c.x - (c.x - zoom.offsetX) * (new / old) + panX, new)
            state.dispatchRawDelta(c.y / old - c.y / new - panY / new)
            zoom.scale = new
        }

        LazyColumn(
            state = state,
            contentPadding = contentPadding,
            verticalArrangement = verticalArrangement,
            modifier = Modifier
                .fillMaxSize()
                .pointerInput(w, h) {
                    awaitEachGesture {
                        awaitFirstDown(requireUnconsumed = false, pass = PointerEventPass.Initial)
                        do {
                            val event = awaitPointerEvent(PointerEventPass.Initial)
                            val pressed = event.changes.count { it.pressed }
                            if (event.changes.any { it.isConsumed }) {
                                // Used by a gesture in front, such as dragging a selection handle.
                            } else if (pressed >= 2) {
                                val pan = event.calculatePan()
                                val new = (zoom.scale * event.calculateZoom()).coerceIn(1f, 5f)
                                zoomAround(event.calculateCentroid(useCurrent = true), new, pan.x, pan.y)
                                event.changes.forEach { it.consume() }
                            } else if (pressed == 1 && zoom.scale > 1f) {
                                // Vertical movement scrolls the list; horizontal pans the zoomed page.
                                zoom.offsetX = clampX(zoom.offsetX + event.calculatePan().x, zoom.scale)
                            }
                        } while (event.changes.any { it.pressed })
                    }
                }
                .pointerInput(w, h) {
                    detectTapGestures(onDoubleTap = { p -> zoomAround(p, if (zoom.scale > 1.01f) 1f else 2.5f) })
                }
                .graphicsLayer {
                    scaleX = zoom.scale
                    scaleY = zoom.scale
                    translationX = zoom.offsetX
                    transformOrigin = TransformOrigin(0f, 0f)
                },
        ) {
            content()
            // Extra tail space lets the user scroll all the way to the bottom when zoomed in,
            // without ever changing the LazyColumn viewport height or forcing relayout on zoom.
            item(key = "__zoom_tail__") {
                val tailPx = (h * (1f - 1f / zoom.scale)).coerceAtLeast(0f)
                if (tailPx > 0.5f) Spacer(Modifier.height(with(density) { tailPx.toDp() }))
            }
        }
    }
}

/**
 * Calls [onTap] with the position of a quick tap that does not move, before the gestures of
 * parents see it. The tap is used up, so parents ignore it, only when [onTap] returns true.
 */
internal fun Modifier.tapWhere(key: Any?, onTap: PointerInputScope.(Offset) -> Boolean): Modifier = pointerInput(key) {
    awaitEachGesture {
        val down = awaitFirstDown(requireUnconsumed = false)
        val up = withTimeoutOrNull(viewConfiguration.longPressTimeoutMillis) { waitForUpOrCancellation() }
            ?: return@awaitEachGesture
        if ((up.position - down.position).getDistance() > viewConfiguration.touchSlop) return@awaitEachGesture
        if (this@pointerInput.onTap(up.position)) up.consume()
    }
}

