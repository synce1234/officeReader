package com.officeviewer.ui.slide

import androidx.compose.ui.geometry.Offset
import androidx.compose.ui.graphics.Path
import androidx.compose.ui.graphics.PathFillType
import com.officeviewer.internal.shape.Arcs
import com.officeviewer.internal.shape.PresetShapes
import com.officeviewer.model.GeomPath
import com.officeviewer.model.Geometry
import com.officeviewer.model.PathCommand

/**
 * Outline of a shape in its own box (0..w, 0..h, points), in [parts] that are drawn one after the other. [start] and [end] hold an end point of a line and the point before it, for arrowheads.
 */
internal class ShapePath(
    val parts: List<Part>,
    val start: Pair<Offset, Offset>? = null,
    val end: Pair<Offset, Offset>? = null,
) {
    /** A part that is [filled], as much lighter or darker than the shape as [shade] says, or whose line is drawn, or both. */
    class Part(val path: Path, val filled: Boolean, val stroked: Boolean, val shade: Float)

    /** All that is filled; null for shapes that are only lines. */
    fun filled(): Path? {
        val fills = parts.filter { it.filled }
        return fills.singleOrNull()?.path ?: if (fills.isEmpty()) null else Path().apply { fills.forEach { addPath(it.path) } }
    }
}

internal object SlideGeometry {
    /** The outline of a shape of [w] by [h]; one that is not known is a rectangle. */
    fun build(g: Geometry, w: Float, h: Float): ShapePath =
        build(g.paths.ifEmpty { preset(g, w, h) }, w, h)

    /** What is only lines goes over the rest. */
    private fun preset(g: Geometry, w: Float, h: Float): List<GeomPath> =
        (PresetShapes.paths(g.preset, g.adjust, w, h) ?: PresetShapes.paths("rect", emptyMap(), w, h).orEmpty()).sortedBy { !it.filled }

    private fun build(paths: List<GeomPath>, w: Float, h: Float): ShapePath {
        val parts = ArrayList<ShapePath.Part>()
        var first: Pair<Offset, Offset>? = null
        var last: Pair<Offset, Offset>? = null
        for (gp in paths) {
            val pen = Pen(if (gp.w > 0f) w / gp.w else 1f, if (gp.h > 0f) h / gp.h else 1f)
            gp.commands.forEach(pen::draw)
            pen.lift()
            parts.add(ShapePath.Part(pen.path, gp.filled, gp.stroked, gp.shade))
            if (gp.stroked) {
                if (first == null) first = pen.first
                last = pen.last ?: last
            }
        }
        return ShapePath(parts, first, last)
    }

    /** Draws commands at the scale [sx] by [sy], and keeps the ends of lines that are not closed. */
    private class Pen(private val sx: Float, private val sy: Float) {
        // Where a path crosses itself there is a hole.
        val path = Path().apply { fillType = PathFillType.EvenOdd }
        var first: Pair<Offset, Offset>? = null
        var last: Pair<Offset, Offset>? = null
        private var x = 0f
        private var y = 0f
        private var from = Offset.Zero
        private var next: Offset? = null
        private var before = Offset.Zero

        private fun at(px: Float, py: Float) = Offset(px * sx, py * sy)

        private fun to(px: Float, py: Float, after: Offset, near: Offset) {
            if (next == null) next = after
            before = near
            x = px
            y = py
        }

        fun lift() {
            next?.let {
                if (first == null) first = from to it
                last = at(x, y) to before
            }
            next = null
        }

        fun draw(c: PathCommand) {
            when (c) {
                is PathCommand.MoveTo -> {
                    lift()
                    x = c.x
                    y = c.y
                    from = at(x, y)
                    path.moveTo(from.x, from.y)
                }
                is PathCommand.LineTo -> at(c.x, c.y).let {
                    path.lineTo(it.x, it.y)
                    to(c.x, c.y, it, at(x, y))
                }
                is PathCommand.CubicTo -> {
                    val a = at(c.x1, c.y1)
                    val b = at(c.x2, c.y2)
                    val e = at(c.x3, c.y3)
                    path.cubicTo(a.x, a.y, b.x, b.y, e.x, e.y)
                    to(c.x3, c.y3, a, b)
                }
                is PathCommand.QuadTo -> {
                    val a = at(c.x1, c.y1)
                    val e = at(c.x2, c.y2)
                    path.quadraticTo(a.x, a.y, e.x, e.y)
                    to(c.x2, c.y2, a, a)
                }
                is PathCommand.ArcTo -> Arcs.curves(c, x, y).forEach(::draw)
                PathCommand.Close -> {
                    path.close()
                    next = null
                    x = from.x / sx
                    y = from.y / sy
                }
            }
        }
    }
}
