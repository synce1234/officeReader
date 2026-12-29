package com.officeviewer.ui.word

import android.graphics.Paint
import android.graphics.Typeface
import android.text.TextPaint
import androidx.compose.ui.geometry.Rect
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.graphics.Path
import androidx.compose.ui.graphics.PathEffect
import androidx.compose.ui.graphics.PathIterator
import androidx.compose.ui.graphics.PathSegment
import androidx.compose.ui.graphics.asComposePath
import androidx.compose.ui.graphics.drawscope.DrawScope
import androidx.compose.ui.graphics.drawscope.Stroke
import androidx.compose.ui.graphics.drawscope.translate
import androidx.compose.ui.text.SpanStyle
import androidx.compose.ui.text.TextLayoutResult
import androidx.compose.ui.text.font.FontStyle
import androidx.compose.ui.text.font.FontWeight
import com.officeviewer.internal.shape.TextWarp
import com.officeviewer.model.Fill
import com.officeviewer.model.LineStyle
import com.officeviewer.model.TextEffect
import com.officeviewer.model.WordArt
import com.officeviewer.ui.slide.drawFill
import kotlin.math.ceil
import kotlin.math.hypot

/** Words of one look next to each other in a line: their outline, in pixels of the layout. */
private class Letters(val outline: Path, val color: Color, val effect: TextEffect?)

/** The letters of characters [range] of [layout], in lines whose middle is between [top] and [bottom]. */
private fun letters(layout: TextLayoutResult, range: IntRange, top: Float, bottom: Float, effects: List<Pair<IntRange, TextEffect>>): List<Letters> {
    val input = layout.layoutInput
    val text = input.text
    val paint = TextPaint(Paint.ANTI_ALIAS_FLAG)
    val out = ArrayList<Letters>()
    for (l in 0 until layout.lineCount) {
        val middle = (layout.getLineTop(l) + layout.getLineBottom(l)) / 2
        if (middle < top || middle >= bottom) continue
        val from = maxOf(layout.getLineStart(l), range.first)
        val end = minOf(layout.getLineEnd(l, visibleEnd = true), range.last + 1)
        if (from >= end) continue
        // Where the look may change; each word is put where the layout has it, as spaces differ in lines filled to both sides.
        val ends = sortedSetOf(from, end)
        for (s in text.spanStyles) {
            ends.add(s.start)
            ends.add(s.end)
        }
        for ((r, _) in effects) {
            ends.add(r.first)
            ends.add(r.last + 1)
        }
        for (i in from until end) if (text[i].isWhitespace() || text[i] == WordLayoutEngine.OBJ) {
            ends.add(i)
            ends.add(i + 1)
        }
        val parts = ends.filter { it in from..end }
        for ((a, b) in parts.zipWithNext()) {
            if (text[a].isWhitespace() || text[a] == WordLayoutEngine.OBJ) continue
            val style = text.spanStyles.filter { it.start <= a && it.end >= b }.fold(input.style.toSpanStyle()) { s, r -> s.merge(r.item) }
            look(paint, layout, style)
            val path = android.graphics.Path()
            val x = minOf(layout.getBoundingBox(a).left, layout.getBoundingBox(b - 1).left)
            val word = text.substring(a, b)
            paint.getTextPath(word, 0, word.length, x, layout.getLineBaseline(l), path)
            out.add(Letters(path.asComposePath(), style.color, effects.firstOrNull { (r, _) -> a in r }?.second))
        }
    }
    return out
}

private fun look(paint: TextPaint, layout: TextLayoutResult, style: SpanStyle) {
    val input = layout.layoutInput
    val face = input.fontFamilyResolver.resolve(style.fontFamily, style.fontWeight ?: FontWeight.Normal, style.fontStyle ?: FontStyle.Normal).value
    paint.typeface = face as? Typeface ?: Typeface.DEFAULT
    paint.textSize = with(input.density) { style.fontSize.toPx() }
    paint.textScaleX = style.textGeometricTransform?.scaleX ?: 1f
}

/** Draws again, over the text of [op] in the units of its layout, what a plain color of its letters does not show. */
internal fun DrawScope.drawEffects(op: TextOp) {
    for ((range, _) in op.effects) {
        for (l in letters(op.layout, range, op.clipTop * U, op.clipBottom * U, op.effects)) drawLetters(l.outline, null, l.effect, U)
    }
}

/** Draws letters with [outline], filled with [color] unless [effect] says otherwise; [unit] is a point. */
private fun DrawScope.drawLetters(outline: Path, color: Color?, effect: TextEffect?, unit: Float) {
    val fill = effect?.fill
    val b = outline.getBounds()
    if (b.isEmpty) return
    if (fill != null) {
        gradient(outline, fill, b)
    } else if (color != null && effect?.hollow != true) {
        drawPath(outline, color)
    }
    effect?.outline?.let { drawPath(outline, Color(it.color), style = stroke(it, unit)) }
}

private fun DrawScope.gradient(path: Path, fill: Fill.Gradient, b: Rect) {
    val own = Path().apply { addPath(path, -b.topLeft) }
    translate(b.left, b.top) { drawFill(fill, own, b.width, b.height) }
}

private fun stroke(l: LineStyle, unit: Float): Stroke {
    val w = l.widthEmu / EMU_PER_PT * unit
    return Stroke(w, pathEffect = if (l.dashed && w > 0f) PathEffect.dashPathEffect(floatArrayOf(w * 4, w * 3)) else null)
}

private const val EMU_PER_PT = 12700f

/** Draws the text of [op] stretched into its frame and bent as its kind of WordArt is. */
internal fun DrawScope.drawWordArt(op: ArtOp) {
    val all = op.texts.map { t -> t to letters(t.layout, 0 until t.layout.layoutInput.text.length, t.clipTop * U, t.clipBottom * U, t.effects) }
    // All of it together, in points on the page.
    val bounds = all.flatMap { (t, letters) -> letters.map { it.outline.getBounds() }.filterNot { it.isEmpty }.map { r -> Rect(t.x + r.left / U, t.y + r.top / U, t.x + r.right / U, t.y + r.bottom / U) } }
        .reduceOrNull { a, b -> Rect(minOf(a.left, b.left), minOf(a.top, b.top), maxOf(a.right, b.right), maxOf(a.bottom, b.bottom)) } ?: return
    if (bounds.width <= 0f || bounds.height <= 0f || op.w <= 0f || op.h <= 0f) return
    val bend = Bend(op.art, bounds, Rect(op.x, op.y, op.x + op.w, op.y + op.h))
    for ((t, letters) in all) for (l in letters) drawLetters(bend.bent(l.outline, t.x, t.y), l.color, l.effect, 1f)
}

/** Puts text within [from] into the frame [to], as [art] says. */
private class Bend(art: WordArt, private val from: Rect, private val to: Rect) {
    private val warp = TextWarp.of(art, to.width, to.height, from.height / from.width)
    private val at = FloatArray(2)

    /** The outline [p] of a layout at ([x], [y]). Its lines and curves are cut in pieces, each of which stays one curve. */
    fun bent(p: Path, x: Float, y: Float): Path {
        val out = Path().apply { fillType = p.fillType }
        fun moved(px: Float, py: Float) {
            warp.map((x + px / U - from.left) / from.width, (y + py / U - from.top) / from.height, at)
            at[0] = to.left + at[0] * to.width
            at[1] = to.top + at[1] * to.height
        }
        var cx = 0f
        var cy = 0f
        var sx = 0f
        var sy = 0f
        fun cubic(x1: Float, y1: Float, x2: Float, y2: Float, x3: Float, y3: Float, pieces: Int) {
            var ax = cx
            var ay = cy
            var bx = x1
            var by = y1
            var ex = x2
            var ey = y2
            for (i in pieces downTo 1) {
                // The first of the pieces that are left, cut off by halving the way between the points.
                val t = 1f / i
                val abx = ax + (bx - ax) * t
                val aby = ay + (by - ay) * t
                val bex = bx + (ex - bx) * t
                val bey = by + (ey - by) * t
                val efx = ex + (x3 - ex) * t
                val efy = ey + (y3 - ey) * t
                val mx = abx + (bex - abx) * t
                val my = aby + (bey - aby) * t
                val nx = bex + (efx - bex) * t
                val ny = bey + (efy - bey) * t
                val qx = mx + (nx - mx) * t
                val qy = my + (ny - my) * t
                moved(abx, aby)
                val px1 = at[0]
                val py1 = at[1]
                moved(mx, my)
                val px2 = at[0]
                val py2 = at[1]
                moved(qx, qy)
                out.cubicTo(px1, py1, px2, py2, at[0], at[1])
                ax = qx
                ay = qy
                bx = nx
                by = ny
                ex = efx
                ey = efy
            }
            cx = x3
            cy = y3
        }
        fun line(x1: Float, y1: Float) {
            val pieces = ceil(hypot(x1 - cx, y1 - cy) / PIECE).toInt().coerceIn(1, 24)
            cubic(cx + (x1 - cx) / 3, cy + (y1 - cy) / 3, cx + (x1 - cx) * 2 / 3, cy + (y1 - cy) * 2 / 3, x1, y1, pieces)
        }
        for (s in p.iterator(PathIterator.ConicEvaluation.AsQuadratics)) {
            val q = s.points
            when (s.type) {
                PathSegment.Type.Move -> {
                    cx = q[0]
                    cy = q[1]
                    sx = cx
                    sy = cy
                    moved(cx, cy)
                    out.moveTo(at[0], at[1])
                }
                PathSegment.Type.Line -> line(q[2], q[3])
                PathSegment.Type.Quadratic -> cubic(
                    q[0] + (q[2] - q[0]) * 2 / 3, q[1] + (q[3] - q[1]) * 2 / 3, q[4] + (q[2] - q[4]) * 2 / 3, q[5] + (q[3] - q[5]) * 2 / 3, q[4], q[5], 3,
                )
                PathSegment.Type.Cubic -> cubic(q[2], q[3], q[4], q[5], q[6], q[7], 4)
                PathSegment.Type.Close -> {
                    if (cx != sx || cy != sy) line(sx, sy)
                    out.close()
                }
                else -> Unit
            }
        }
        return out
    }

    private companion object {
        /** How long a piece of a line is at most, in pixels of the layout. */
        const val PIECE = 6 * U
    }
}
