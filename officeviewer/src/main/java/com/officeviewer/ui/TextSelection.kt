package com.officeviewer.ui

import android.content.ClipData
import android.os.Build
import android.widget.Toast
import androidx.compose.foundation.gestures.awaitEachGesture
import androidx.compose.foundation.gestures.awaitFirstDown
import androidx.compose.runtime.Composable
import androidx.compose.runtime.DisposableEffect
import androidx.compose.runtime.LaunchedEffect
import androidx.compose.runtime.getValue
import androidx.compose.runtime.remember
import androidx.compose.runtime.rememberCoroutineScope
import androidx.compose.runtime.rememberUpdatedState
import androidx.compose.runtime.withFrameNanos
import androidx.compose.ui.Modifier
import androidx.compose.ui.geometry.Offset
import androidx.compose.ui.geometry.Rect
import androidx.compose.ui.geometry.Size
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.graphics.drawscope.DrawScope
import androidx.compose.ui.input.pointer.AwaitPointerEventScope
import androidx.compose.ui.input.pointer.PointerEventPass
import androidx.compose.ui.input.pointer.PointerId
import androidx.compose.ui.input.pointer.pointerInput
import androidx.compose.ui.layout.LayoutCoordinates
import androidx.compose.ui.platform.ClipEntry
import androidx.compose.ui.platform.LocalClipboard
import androidx.compose.ui.platform.LocalContext
import androidx.compose.ui.platform.LocalTextToolbar
import androidx.compose.ui.unit.IntSize
import androidx.compose.ui.unit.dp
import kotlinx.coroutines.Job
import kotlinx.coroutines.coroutineScope
import kotlinx.coroutines.isActive
import kotlinx.coroutines.launch
import kotlin.math.min

/** Which end of a text selection a handle holds. */
internal enum class Handle { START, END }

/** Selected text is tinted like Android's own text selection. */
internal val SELECTION = Color(0x553D86F6)
internal val HANDLE_COLOR = Color(0xFF1A73E8)

/** Radius of a selection handle's round grip, on screen. */
internal val HANDLE_RADIUS = 10.dp

/**
 * What the selection gestures act on. Points are in pixels of the element that has
 * [selectionGestures]; the target maps them to its text.
 */
internal interface SelectionTarget {
    /** Whether something is selected now. */
    val hasSelection: Boolean

    /** The handle whose grip is within [touch] pixels of [p], if any. */
    fun handleAt(p: Offset, touch: Float): Handle?

    /** The point on the text that handle [h] marks: the middle of the line at its end of the selection. */
    fun handlePoint(h: Handle): Offset?

    /** After a long press: selects what is under [p] and returns true, or returns false if nothing is there. */
    fun selectAt(p: Offset): Boolean

    /** Handle [h] is picked up: from now on [dragTo] moves that end, and the other end stays. */
    fun grab(h: Handle)

    /** The finger, still down after [selectAt] or [grab], points at [p]. */
    fun dragTo(p: Offset)

    fun clear()
}

/**
 * Selection gestures, seen before the scrolling and tapping gestures of the content inside:
 * - a long press selects what is under the finger, and moving the finger before lifting it grows the selection;
 * - dragging a handle moves that end of the selection;
 * - a tap anywhere else clears the selection, and does nothing more.
 *
 * [onTouch] hears when fingers go down and all come up, to hide a toolbar meanwhile. When the
 * finger is near the top or bottom edge during a drag, [autoScroll] is called each frame with
 * the pixels to scroll by, so the selection can reach beyond the screen.
 */
internal fun Modifier.selectionGestures(
    target: SelectionTarget,
    onTouch: (down: Boolean) -> Unit,
    autoScroll: (suspend (Float) -> Unit)? = null,
): Modifier = pointerInput(target) {
    val touch = HANDLE_RADIUS.toPx() * 2f
    val edge = 48.dp.toPx()
    val maxSpeed = 24.dp.toPx()
    coroutineScope {
        val scope = this
        awaitEachGesture {
            val down = awaitFirstDown(requireUnconsumed = false, pass = PointerEventPass.Initial)
            onTouch(true)

            /** Follows finger [id] until it lifts, using up its events; [delta] is added to its position. */
            suspend fun AwaitPointerEventScope.drag(id: PointerId, delta: Offset) {
                var finger = down.position
                var scrolling: Job? = null
                while (true) {
                    val ev = awaitPointerEvent(PointerEventPass.Initial)
                    val c = ev.changes.firstOrNull { it.id == id }
                    ev.changes.forEach { it.consume() }
                    if (c == null || !c.pressed) break
                    finger = c.position
                    target.dragTo(finger + delta)
                    if (autoScroll != null && scrolling == null && (finger.y < edge || finger.y > size.height - edge)) {
                        scrolling = scope.launch {
                            while (isActive) {
                                val y = finger.y
                                val speed = when {
                                    y < edge -> -min(1f, (edge - y) / edge) * maxSpeed
                                    y > size.height - edge -> min(1f, (y - size.height + edge) / edge) * maxSpeed
                                    else -> 0f
                                }
                                if (speed != 0f) {
                                    autoScroll(speed)
                                    target.dragTo(finger + delta)
                                }
                                withFrameNanos { }
                            }
                        }
                    }
                }
                scrolling?.cancel()
            }

            val handle = if (target.hasSelection) target.handleAt(down.position, touch) else null
            if (handle != null) {
                down.consume()
                val delta = target.handlePoint(handle)?.let { it - down.position } ?: Offset.Zero
                target.grab(handle)
                drag(down.id, delta)
            } else {
                // Wait for a long press; a tap or a move ends the wait.
                var tapped = false
                var other = false
                val waited = withTimeoutOrNull(viewConfiguration.longPressTimeoutMillis) {
                    while (true) {
                        val ev = awaitPointerEvent(PointerEventPass.Initial)
                        val c = ev.changes.firstOrNull { it.id == down.id }
                        if (c == null || ev.changes.size > 1 || c.isConsumed) {
                            other = true
                            break
                        }
                        if (!c.pressed) {
                            tapped = true
                            if (target.hasSelection) {
                                target.clear()
                                c.consume()
                            }
                            break
                        }
                        if ((c.position - down.position).getDistance() > viewConfiguration.touchSlop) {
                            other = true
                            break
                        }
                    }
                }
                if (waited == null && !tapped && !other && target.selectAt(down.position)) {
                    drag(down.id, Offset.Zero)
                } else if (!tapped) {
                    // Someone else's gesture: wait for all fingers to come up.
                    do {
                        val ev = awaitPointerEvent(PointerEventPass.Initial)
                    } while (ev.changes.any { it.pressed })
                }
            }
            onTouch(false)
        }
    }
}

/** Draws handle [h] whose tip is at ([x], [y]), the bottom of the line at that end; [r] is the grip's radius. */
internal fun DrawScope.drawSelectionHandle(h: Handle, x: Float, y: Float, r: Float) {
    val cx = if (h == Handle.START) x - r else x + r
    drawCircle(HANDLE_COLOR, r, Offset(cx, y + r))
    drawRect(HANDLE_COLOR, Offset(min(x, cx), y), Size(r, r))
}

/** The centre of the grip of handle [h] whose tip is at [tip]. */
internal fun handleGrip(h: Handle, tip: Offset, r: Float) = Offset(if (h == Handle.START) tip.x - r else tip.x + r, tip.y + r)

/**
 * Where the items of a lazy list are on screen, to turn points of the box around the list into
 * points of an item and back, through scrolling and zooming. Items report with [set] and [remove].
 */
internal class ItemPlaces {
    private val items = HashMap<Int, LayoutCoordinates>()

    /** The box the gestures are on. */
    var box: LayoutCoordinates? = null

    fun set(index: Int, c: LayoutCoordinates) {
        items[index] = c
    }

    fun remove(index: Int) {
        items.remove(index)
    }

    private fun item(index: Int) = items[index]?.takeIf { it.isAttached }
    private fun boxOrNull() = box?.takeIf { it.isAttached }

    fun sizeOf(index: Int): IntSize? = item(index)?.size

    /** The items on screen now. */
    fun shown(): List<Int> = items.keys.filter { item(it) != null }.sorted()

    /** Size of the box, in pixels. */
    val boxSize: IntSize get() = boxOrNull()?.size ?: IntSize.Zero

    /** [p], a point of the box, in pixels of item [index]; null when that item is not on screen. */
    fun toItem(index: Int, p: Offset): Offset? {
        val b = boxOrNull() ?: return null
        return item(index)?.localPositionOf(b, p)
    }

    /** [p], a point of item [index], in pixels of the box. */
    fun toBox(index: Int, p: Offset): Offset? {
        val b = boxOrNull() ?: return null
        val c = item(index) ?: return null
        return b.localPositionOf(c, p)
    }

    /** The item on screen at the height of [p], or the nearest one above or below. */
    fun nearest(p: Offset): Int? {
        var best: Int? = null
        var bestDist = Float.MAX_VALUE
        for (i in items.keys) {
            val h = sizeOf(i)?.height ?: continue
            val top = toBox(i, Offset.Zero)?.y ?: continue
            val bottom = toBox(i, Offset(0f, h.toFloat()))?.y ?: continue
            val d = if (p.y < top) top - p.y else if (p.y > bottom) p.y - bottom else 0f
            if (d < bestDist) {
                bestDist = d
                best = i
            }
        }
        return best
    }

    /** [r], in pixels of the box, in pixels of the window's root; null when it is not in the box at all. */
    fun boxToRoot(r: Rect): Rect? = boxOrNull()?.let { visibleInRoot(it, r) }
}

/** [r], in pixels of [c], cut to [c]'s bounds and turned into pixels of the window's root; null when it is outside. */
internal fun visibleInRoot(c: LayoutCoordinates, r: Rect): Rect? {
    val visible = r.intersect(Rect(0f, 0f, c.size.width.toFloat(), c.size.height.toFloat()))
    if (visible.width < 0f || visible.height < 0f) return null
    return Rect(c.localToRoot(visible.topLeft), c.localToRoot(visible.bottomRight))
}

/**
 * Shows Android's floating Copy / Select all toolbar over [rect] (in the window's root) while
 * [visible], again whenever [key] changes, and hides it otherwise. [rect] null hides it too.
 */
@Composable
internal fun SelectionToolbar(visible: Boolean, key: Any?, rect: () -> Rect?, onCopy: () -> Unit, onSelectAll: (() -> Unit)?) {
    val toolbar = LocalTextToolbar.current
    val copy by rememberUpdatedState(onCopy)
    val all by rememberUpdatedState(onSelectAll)
    val canSelectAll = onSelectAll != null
    LaunchedEffect(visible, key, canSelectAll) {
        if (!visible) {
            toolbar.hide()
            return@LaunchedEffect
        }
        // After this frame's layout, so the places of things are current.
        withFrameNanos { }
        val r = rect()
        if (r == null) {
            toolbar.hide()
        } else {
            toolbar.showMenu(r, onCopyRequested = { copy() }, onSelectAllRequested = if (canSelectAll) ({ all?.invoke() }) else null)
        }
    }
    DisposableEffect(toolbar) { onDispose { toolbar.hide() } }
}

/** Puts text on the clipboard. Android 13 and newer confirm it on screen; older ones get a short toast. */
@Composable
internal fun rememberCopyText(): (String) -> Unit {
    val clipboard = LocalClipboard.current
    val context = LocalContext.current
    val scope = rememberCoroutineScope()
    val copied = officeStrings().copied
    return remember(clipboard, context, scope, copied) {
        { text ->
            scope.launch {
                clipboard.setClipEntry(ClipEntry(ClipData.newPlainText("text", text)))
                if (Build.VERSION.SDK_INT < 33) Toast.makeText(context, copied, Toast.LENGTH_SHORT).show()
            }
        }
    }
}
