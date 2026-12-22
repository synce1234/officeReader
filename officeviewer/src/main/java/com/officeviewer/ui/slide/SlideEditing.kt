package com.officeviewer.ui.slide

import androidx.compose.foundation.background
import androidx.compose.foundation.border
import androidx.compose.foundation.clickable
import androidx.compose.foundation.layout.Row
import androidx.compose.foundation.layout.fillMaxWidth
import androidx.compose.foundation.layout.padding
import androidx.compose.foundation.shape.RoundedCornerShape
import androidx.compose.material3.Text
import androidx.compose.runtime.Composable
import androidx.compose.ui.Alignment
import androidx.compose.ui.Modifier
import androidx.compose.ui.geometry.Offset
import androidx.compose.ui.geometry.Size
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.graphics.PathEffect
import androidx.compose.ui.graphics.drawscope.DrawScope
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

    companion object {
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

/** Why text found by [slideEditHit] cannot be edited, for the user. */
internal fun lockedMessage(origin: SlideOrigin): String = when (origin) {
    SlideOrigin.SMARTART -> "Chữ trong SmartArt chưa sửa được."
    SlideOrigin.LAYOUT, SlideOrigin.MASTER -> "Hình này thuộc bố cục / slide master nên không sửa được trên slide."
    SlideOrigin.SLIDE -> "Hình này không sửa được."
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
        Text("Ghi chú", fontSize = 12.sp, fontWeight = FontWeight.Medium, color = Color(0xFF707070))
        Text("   ＋ Thêm ghi chú thuyết trình", fontSize = 13.sp, color = EDIT_ACCENT)
    }
}

/** A small pill button for edit actions. */
@Composable
internal fun EditChip(label: String, onClick: () -> Unit, modifier: Modifier = Modifier) {
    Text(
        label,
        fontSize = 12.sp,
        fontWeight = FontWeight.Medium,
        color = EDIT_ACCENT,
        modifier = modifier
            .background(Color(0xFFFBE9E4), RoundedCornerShape(12.dp))
            .clickable(onClick = onClick)
            .padding(horizontal = 10.dp, vertical = 4.dp),
    )
}

/** PowerPoint's orange-red, for edit outlines and controls on slides. */
internal val EDIT_ACCENT = Color(0xFFC43E1C)
