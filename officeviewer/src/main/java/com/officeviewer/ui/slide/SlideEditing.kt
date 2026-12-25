package com.officeviewer.ui.slide

import androidx.compose.foundation.horizontalScroll
import androidx.compose.foundation.rememberScrollState
import androidx.compose.ui.text.drawText
import androidx.compose.ui.text.TextStyle
import androidx.compose.ui.text.TextMeasurer
import androidx.compose.foundation.background
import androidx.compose.foundation.border
import androidx.compose.foundation.clickable
import androidx.compose.foundation.layout.Arrangement
import androidx.compose.foundation.layout.Row
import androidx.compose.foundation.layout.fillMaxWidth
import androidx.compose.foundation.layout.padding
import androidx.compose.foundation.shape.RoundedCornerShape
import androidx.compose.material3.Text
import androidx.compose.runtime.Composable
import androidx.compose.ui.Alignment
import androidx.compose.ui.Modifier
import androidx.compose.foundation.gestures.awaitEachGesture
import androidx.compose.foundation.gestures.awaitFirstDown
import androidx.compose.ui.input.pointer.PointerEventPass
import androidx.compose.ui.input.pointer.pointerInput
import com.officeviewer.ui.ItemPlaces
import androidx.compose.ui.geometry.Offset
import androidx.compose.ui.geometry.Size
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.graphics.PathEffect
import androidx.compose.ui.graphics.drawscope.DrawScope
import androidx.compose.ui.graphics.drawscope.DrawTransform
import androidx.compose.ui.graphics.drawscope.Stroke
import androidx.compose.ui.graphics.drawscope.rotate
import androidx.compose.ui.text.font.FontWeight
import androidx.compose.ui.unit.dp
import androidx.compose.ui.unit.sp
import com.officeviewer.model.ShapeElement
import com.officeviewer.model.Slide
import com.officeviewer.model.SlideOrigin
import com.officeviewer.model.SlideSource
import com.officeviewer.model.TableElement
import com.officeviewer.model.Transform
import com.officeviewer.model.source
import com.officeviewer.ui.OfficeStrings
import com.officeviewer.ui.officeStrings
import kotlin.math.cos
import kotlin.math.min
import kotlin.math.sin

/** A box on a slide, in points: its top-left corner, size and turn (degrees, clockwise, about its centre). */
internal data class EditBox(val x: Float, val y: Float, val w: Float, val h: Float, val turn: Float = 0f) {
    /** Whether the slide point ([px], [py]) falls in the box. */
    fun contains(px: Float, py: Float): Boolean {
        var dx = px - (x + w / 2)
        var dy = py - (y + h / 2)
        if (turn % 360f != 0f) {
            val a = Math.toRadians(-turn.toDouble())
            val rx = (dx * cos(a) - dy * sin(a)).toFloat()
            val ry = (dx * sin(a) + dy * cos(a)).toFloat()
            dx = rx
            dy = ry
        }
        return dx >= -w / 2 && dx <= w / 2 && dy >= -h / 2 && dy <= h / 2
    }

    /** The centre of the box. */
    val cx: Float get() = x + w / 2
    val cy: Float get() = y + h / 2

    /** The slide point ([px], [py]) in the box's own axes, from its centre. */
    fun local(px: Float, py: Float): Pair<Float, Float> = turned(px - cx, py - cy, -turn)

    /**
     * What a touch at slide point ([px], [py]) grabs, within [r] points: a handle (its side in each
     * axis, -1, 0 or 1), the box itself to move it (0, 0), or nothing.
     */
    fun grab(px: Float, py: Float, r: Float): Pair<Int, Int>? {
        val (lx, ly) = local(px, py)
        var best: Pair<Int, Int>? = null
        var bestD = r * r
        for (hx in -1..1) for (hy in -1..1) {
            if (hx == 0 && hy == 0) continue
            val dx = lx - hx * w / 2
            val dy = ly - hy * h / 2
            val d = dx * dx + dy * dy
            if (d <= bestD) {
                bestD = d
                best = hx to hy
            }
        }
        if (best != null) return best
        val slop = r / 2
        return if (lx >= -w / 2 - slop && lx <= w / 2 + slop && ly >= -h / 2 - slop && ly <= h / 2 + slop) 0 to 0 else null
    }

    /**
     * The box after dragging what [grab] gave by ([dx], [dy]) slide points: moved, or resized from
     * the handle with the opposite side staying put; no side shorter than [min].
     */
    fun dragged(handle: Pair<Int, Int>, dx: Float, dy: Float, min: Float): EditBox {
        val (hx, hy) = handle
        if (hx == 0 && hy == 0) return copy(x = x + dx, y = y + dy)
        val (ldx, ldy) = turned(dx, dy, -turn)
        var left = -w / 2
        var right = w / 2
        var top = -h / 2
        var bottom = h / 2
        when (hx) {
            1 -> right = maxOf(right + ldx, left + min)
            -1 -> left = minOf(left + ldx, right - min)
        }
        when (hy) {
            1 -> bottom = maxOf(bottom + ldy, top + min)
            -1 -> top = minOf(top + ldy, bottom - min)
        }
        val nw = right - left
        val nh = bottom - top
        val (sx, sy) = turned((left + right) / 2, (top + bottom) / 2, turn)
        val ncx = cx + sx
        val ncy = cy + sy
        return EditBox(ncx - nw / 2, ncy - nh / 2, nw, nh, turn)
    }

    companion object {
        /** The box of a frame as it moves: its rotation, without the flips. */
        fun frame(xf: Transform) = EditBox(xf.x / EMU_PT, xf.y / EMU_PT, xf.w / EMU_PT, xf.h / EMU_PT, xf.rotation)

        private fun turned(x: Float, y: Float, degrees: Float): Pair<Float, Float> {
            if (degrees % 360f == 0f) return x to y
            val a = Math.toRadians(degrees.toDouble())
            return (x * cos(a) - y * sin(a)).toFloat() to (x * sin(a) + y * cos(a)).toFloat()
        }

        fun of(xf: Transform) = EditBox(
            xf.x / EMU_PT, xf.y / EMU_PT, xf.w / EMU_PT, xf.h / EMU_PT,
            // As SlidePainter.inBox draws it: a vertical flip turns text upside down.
            xf.rotation + if (xf.flipV) 180f else 0f,
        )
    }
}

/** What a double tap in edit mode found on a slide. */
internal sealed interface SlideEditHit {
    /** Text the user may edit: a shape ([row] < 0) or the cell ([row], [col]) of a table. */
    class Text(val source: SlideSource, val row: Int, val col: Int, val box: EditBox) : SlideEditHit

    /** Text that cannot be edited here, and why. */
    class Locked(val origin: SlideOrigin) : SlideEditHit
}

/** What is being edited: a shape or table cell of [slide] ([hit]), or its notes when [hit] is null. */
internal class SlideEditTarget(val slide: Int, val hit: SlideEditHit.Text?, val title: String)

/**
 * The text under the slide point ([x], [y]) in points, front to back. Shapes and cells of the
 * slide's own shape tree can be edited (shapes with no text too, to add some); text from the
 * layout, the master or a SmartArt is reported as locked. Shapes from those without text are passed through.
 */
internal fun slideEditHit(slide: Slide, scene: SlideScene?, x: Float, y: Float): SlideEditHit? {
    for (el in slide.elements.asReversed()) {
        when (el) {
            is ShapeElement -> {
                val source = el.source ?: continue
                val hasText = el.text?.paragraphs?.any { p -> p.runs.any { it.text.isNotBlank() } } == true
                if (!source.editable && !hasText) continue
                val box = EditBox.of(el.xf)
                if (!box.contains(x, y)) continue
                return if (source.editable) SlideEditHit.Text(source, -1, -1, box) else SlideEditHit.Locked(source.origin)
            }
            is TableElement -> {
                val source = el.source ?: continue
                val frame = EditBox.of(el.xf)
                if (!frame.copy(turn = 0f).contains(x, y)) continue
                if (!source.editable) return SlideEditHit.Locked(source.origin)
                val (colX, rowY) = scene?.let { tableGrid(it, el) } ?: continue
                val lx = x - frame.x
                val ly = y - frame.y
                el.rows.forEachIndexed { r, row ->
                    row.cells.forEachIndexed { c, cell ->
                        if (cell.merged || c >= colX.size - 1) return@forEachIndexed
                        val cx = colX[c]
                        val cy = rowY[r]
                        val cw = colX[min(c + cell.gridSpan, colX.size - 1)] - cx
                        val ch = rowY[min(r + cell.rowSpan, rowY.size - 1)] - cy
                        if (lx >= cx && lx <= cx + cw && ly >= cy && ly <= cy + ch) {
                            return SlideEditHit.Text(source, r, c, EditBox(frame.x + cx, frame.y + cy, cw, ch))
                        }
                    }
                }
            }
            else -> Unit
        }
    }
    return null
}

/**
 * The top-level item (see [SlideSource.item]) under the slide point ([x], [y]) in points, front to
 * back; thin shapes such as lines count within [slop] points.
 */
internal fun slideItemAt(slide: Slide, x: Float, y: Float, slop: Float): Int? {
    for (el in slide.elements.asReversed()) {
        val item = el.source?.item ?: continue
        val b = EditBox.frame(el.xf)
        val (lx, ly) = b.local(x, y)
        if (lx >= -b.w / 2 - slop && lx <= b.w / 2 + slop && ly >= -b.h / 2 - slop && ly <= b.h / 2 + slop) return item
    }
    return null
}

/** No side of an item is made shorter than this many points by dragging a handle. */
private const val MIN_ITEM_PT = 4f

/**
 * Drags the chosen item: a touch on its box moves it, on a handle resizes it. Positions are in
 * the gesture box's pixels ([places] maps them onto slides of [slideWidthPt] points); [grip] is a
 * handle's reach in pixels of the unzoomed slide. The drag starts past the touch slop and is then
 * used up, so the list neither scrolls nor zooms; a tap passes on (to choose or edit). [onMove]
 * hears each new box (null when a drag ends without one), [onDrop] the last.
 */
internal fun Modifier.itemDragGestures(
    places: ItemPlaces,
    slideWidthPt: Float,
    chosen: () -> Pair<Int, Int>?,
    box: () -> EditBox?,
    grip: () -> Float,
    onMove: (ItemMove?) -> Unit,
    onDrop: (ItemMove) -> Unit,
): Modifier = pointerInput(places) {
    awaitEachGesture {
        val down = awaitFirstDown(requireUnconsumed = false, pass = PointerEventPass.Initial)
        val (slide, item) = chosen() ?: return@awaitEachGesture
        val start = box() ?: return@awaitEachGesture
        val width = places.sizeOf(slide)?.width?.takeIf { it > 0 } ?: return@awaitEachGesture
        val s = width / slideWidthPt
        fun toPt(p: Offset): Offset? = places.toItem(slide, p)?.let { Offset(it.x / s, it.y / s) }
        val p0 = toPt(down.position) ?: return@awaitEachGesture
        val handle = start.grab(p0.x, p0.y, grip() / s) ?: return@awaitEachGesture
        var dragging = false
        var last: ItemMove? = null
        while (true) {
            val ev = awaitPointerEvent(PointerEventPass.Initial)
            if (!dragging && ev.changes.count { it.pressed } > 1) return@awaitEachGesture
            val c = ev.changes.firstOrNull { it.id == down.id } ?: break
            if (!dragging) {
                if (!c.pressed || c.isConsumed) return@awaitEachGesture
                if ((c.position - down.position).getDistance() <= viewConfiguration.touchSlop) continue
                dragging = true
            }
            ev.changes.forEach { it.consume() }
            if (!c.pressed) break
            val p = toPt(c.position) ?: continue
            last = ItemMove(slide, item, start, start.dragged(handle, p.x - p0.x, p.y - p0.y, MIN_ITEM_PT)).also(onMove)
        }
        val m = last
        if (m != null) onDrop(m) else onMove(null)
    }
}

/** An item being dragged on slide [slide]: drawn moved from box [from] to box [to] (points). */
internal class ItemMove(val slide: Int, val item: Int, val from: EditBox, val to: EditBox)

/** Maps drawing in [m]'s old box onto its new box, in slide points. */
internal fun DrawTransform.applyMove(m: ItemMove) {
    val sx = if (m.from.w > 0f) m.to.w / m.from.w else 1f
    val sy = if (m.from.h > 0f) m.to.h / m.from.h else 1f
    translate(m.to.cx, m.to.cy)
    if (m.to.turn != 0f) rotate(m.to.turn, Offset.Zero)
    scale(sx, sy, Offset.Zero)
    if (m.to.turn != 0f) rotate(-m.to.turn, Offset.Zero)
    translate(-m.from.cx, -m.from.cy)
}

/** The selected item's box with its eight handles, drawn [s] pixels a slide point; handles of radius [r] pixels. */
internal fun DrawScope.drawItemSelection(box: EditBox, s: Float, r: Float, color: Color) {
    val left = box.x * s
    val top = box.y * s
    val w = box.w * s
    val h = box.h * s
    rotate(box.turn, Offset(left + w / 2, top + h / 2)) {
        drawRect(color, Offset(left, top), Size(w, h), style = Stroke(1.5.dp.toPx()))
        for (hx in -1..1) for (hy in -1..1) {
            if (hx == 0 && hy == 0) continue
            val c = Offset(left + w / 2 + hx * w / 2, top + h / 2 + hy * h / 2)
            drawCircle(Color.White, r, c)
            drawCircle(color, r, c, style = Stroke(1.5.dp.toPx()))
        }
    }
}

/**
 * In edit mode, above each slide: a grip to drag the slide to another place, and buttons to move
 * it up or down, copy it and delete it. [dragging] lifts the bar while its slide is dragged.
 */
@Composable
internal fun SlideActionsBar(
    index: Int,
    count: Int,
    grip: Modifier,
    dragging: Boolean,
    onUp: () -> Unit,
    onDown: () -> Unit,
    onDuplicate: () -> Unit,
    onDelete: () -> Unit,
    onImage: (() -> Unit)?,
    modifier: Modifier = Modifier,
) {
    val strings = officeStrings()
    Row(
        modifier
            .fillMaxWidth()
            .background(if (dragging) Color(0xFFFBE9E4) else Color.White, RoundedCornerShape(6.dp))
            .border(1.dp, if (dragging) EDIT_ACCENT else Color(0xFFD0D0D0), RoundedCornerShape(6.dp))
            .padding(horizontal = 4.dp, vertical = 4.dp),
        verticalAlignment = Alignment.CenterVertically,
        horizontalArrangement = Arrangement.spacedBy(6.dp),
    ) {
        Text(
            "⠿",
            fontSize = 18.sp,
            color = Color(0xFF707070),
            modifier = grip.padding(horizontal = 8.dp, vertical = 2.dp),
        )
        Text(strings.slide(index + 1), fontSize = 12.sp, fontWeight = FontWeight.Medium, color = Color(0xFF505050))
        // At the right end, or scrolled where they do not all fit.
        Row(
            Modifier.weight(1f).horizontalScroll(rememberScrollState()),
            horizontalArrangement = Arrangement.spacedBy(6.dp, Alignment.End),
            verticalAlignment = Alignment.CenterVertically,
        ) {
            EditChip("↑", onUp, enabled = index > 0)
            EditChip("↓", onDown, enabled = index < count - 1)
            onImage?.let { EditChip("+ " + strings.image, it) }
            EditChip(strings.duplicate, onDuplicate)
            EditChip(strings.delete, onDelete, enabled = count > 1)
        }
    }
}

/** Why text found by [slideEditHit] cannot be edited, for the user. */
internal fun lockedMessage(origin: SlideOrigin, strings: OfficeStrings): String = when (origin) {
    SlideOrigin.SMARTART -> strings.slideSmartArtLocked
    SlideOrigin.LAYOUT, SlideOrigin.MASTER -> strings.slideMasterLocked
    SlideOrigin.SLIDE -> strings.slideShapeLocked
}

/** The outline of the box being edited, drawn [s] pixels a slide point. */
internal fun DrawScope.drawEditOutline(box: EditBox, s: Float, color: Color) {
    val stroke = 2.dp.toPx()
    val pad = 2.dp.toPx()
    val left = box.x * s - pad
    val top = box.y * s - pad
    val w = box.w * s + 2 * pad
    val h = box.h * s + 2 * pad
    rotate(box.turn, Offset(left + w / 2, top + h / 2)) {
        drawRect(
            color,
            topLeft = Offset(left, top),
            size = Size(w, h),
            style = Stroke(stroke, pathEffect = PathEffect.dashPathEffect(floatArrayOf(6.dp.toPx(), 4.dp.toPx()))),
        )
    }
}

/** The boxes of text that can be edited but shows nothing: no words, fill or line. */
internal fun emptyTextBoxes(slide: Slide): List<EditBox> = slide.elements.mapNotNull { el ->
    if (el !is ShapeElement || el.source?.editable != true || el.fill != null || el.line != null) return@mapNotNull null
    if (el.text?.paragraphs?.any { p -> p.runs.any { it.text.isNotBlank() } } == true) null else EditBox.of(el.xf)
}

/** A faint dashed frame saying how to write in [box], with the words [hint] if they fit. */
internal fun DrawScope.drawEmptyTextBox(box: EditBox, s: Float, measurer: TextMeasurer, hint: String) {
    val topLeft = Offset(box.x * s, box.y * s)
    val size = Size(box.w * s, box.h * s)
    rotate(box.turn, topLeft + Offset(size.width / 2, size.height / 2)) {
        drawRect(
            EMPTY_BOX,
            topLeft,
            size,
            style = Stroke(1.dp.toPx(), pathEffect = PathEffect.dashPathEffect(floatArrayOf(4.dp.toPx(), 3.dp.toPx()))),
        )
        val words = measurer.measure(hint, TextStyle(color = EMPTY_BOX, fontSize = 12.sp))
        if (words.size.width <= size.width && words.size.height <= size.height) {
            drawText(words, topLeft = topLeft + Offset((size.width - words.size.width) / 2, (size.height - words.size.height) / 2))
        }
    }
}

/** Seen on light and dark slides alike. */
private val EMPTY_BOX = Color(0xFF808080)

/** In edit mode, under a slide with no notes: a tap starts its notes. */
@Composable
internal fun AddNotesCard(onClick: () -> Unit, modifier: Modifier = Modifier) {
    Row(
        modifier
            .fillMaxWidth()
            .background(Color.White)
            .border(1.dp, Color(0xFFD0D0D0))
            .clickable(onClick = onClick)
            .padding(horizontal = 12.dp, vertical = 10.dp),
        verticalAlignment = Alignment.CenterVertically,
    ) {
        Text(officeStrings().notes, fontSize = 12.sp, fontWeight = FontWeight.Medium, color = Color(0xFF707070))
        Text("   ＋ " + officeStrings().speakerNotesAdd, fontSize = 13.sp, color = EDIT_ACCENT)
    }
}

/** A small pill button for edit actions. */
@Composable
internal fun EditChip(label: String, onClick: () -> Unit, modifier: Modifier = Modifier, enabled: Boolean = true) {
    Text(
        label,
        fontSize = 12.sp,
        fontWeight = FontWeight.Medium,
        maxLines = 1,
        color = if (enabled) EDIT_ACCENT else Color(0xFFB0B0B0),
        modifier = modifier
            .background(if (enabled) Color(0xFFFBE9E4) else Color(0xFFF0F0F0), RoundedCornerShape(12.dp))
            .clickable(enabled = enabled, onClick = onClick)
            .padding(horizontal = 10.dp, vertical = 4.dp),
    )
}

/** PowerPoint's orange-red, for edit outlines and controls on slides. */
internal val EDIT_ACCENT = Color(0xFFC43E1C)
