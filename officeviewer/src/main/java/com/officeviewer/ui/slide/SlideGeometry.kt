package com.officeviewer.ui.slide

import androidx.compose.ui.geometry.Offset
import androidx.compose.ui.geometry.Rect
import androidx.compose.ui.geometry.RoundRect
import androidx.compose.ui.graphics.Path
import androidx.compose.ui.graphics.PathFillType
import com.officeviewer.model.Geometry
import com.officeviewer.model.PathCommand
import kotlin.math.PI
import kotlin.math.abs
import kotlin.math.cos
import kotlin.math.min
import kotlin.math.sin

/**
 * Outline of a shape in its own box (0..w, 0..h, points). [fill] is null for shapes that are
 * only stroked. [start] and [end] hold an end point and the point before it, for arrowheads.
 */
internal class ShapePath(
    val fill: Path?,
    val stroke: Path,
    val start: Pair<Offset, Offset>? = null,
    val end: Pair<Offset, Offset>? = null,
)

internal object SlideGeometry {
    fun build(g: Geometry, w: Float, h: Float): ShapePath =
        if (g.paths.isNotEmpty()) custom(g, w, h) else preset(g.preset, g.adjust, w, h)

    private fun custom(g: Geometry, w: Float, h: Float): ShapePath {
        val fill = Path()
        val stroke = Path()
        var anyFill = false
        var first: Pair<Offset, Offset>? = null
        var last: Pair<Offset, Offset>? = null
        for (gp in g.paths) {
            val sx = if (gp.w > 0f) w / gp.w else 1f
            val sy = if (gp.h > 0f) h / gp.h else 1f
            val p = Path()
            var cur = Offset.Zero
            var startPt = Offset.Zero
            var prev = Offset.Zero
            for (cmd in gp.commands) {
                when (cmd) {
                    is PathCommand.MoveTo -> {
                        cur = Offset(cmd.x * sx, cmd.y * sy)
                        startPt = cur
                        p.moveTo(cur.x, cur.y)
                    }
                    is PathCommand.LineTo -> {
                        prev = cur
                        cur = Offset(cmd.x * sx, cmd.y * sy)
                        p.lineTo(cur.x, cur.y)
                        if (first == null) first = startPt to cur
                    }
                    is PathCommand.CubicTo -> {
                        val c1 = Offset(cmd.x1 * sx, cmd.y1 * sy)
                        prev = Offset(cmd.x2 * sx, cmd.y2 * sy)
                        cur = Offset(cmd.x3 * sx, cmd.y3 * sy)
                        p.cubicTo(c1.x, c1.y, prev.x, prev.y, cur.x, cur.y)
                        if (first == null) first = startPt to c1
                    }
                    is PathCommand.QuadTo -> {
                        prev = Offset(cmd.x1 * sx, cmd.y1 * sy)
                        cur = Offset(cmd.x2 * sx, cmd.y2 * sy)
                        p.quadraticTo(prev.x, prev.y, cur.x, cur.y)
                        if (first == null) first = startPt to prev
                    }
                    is PathCommand.ArcTo -> {
                        val wr = cmd.wR * sx
                        val hr = cmd.hR * sy
                        val st = Math.toRadians(cmd.startAngle.toDouble())
                        val cx = cur.x - wr * cos(st).toFloat()
                        val cy = cur.y - hr * sin(st).toFloat()
                        p.arcTo(Rect(cx - wr, cy - hr, cx + wr, cy + hr), cmd.startAngle, cmd.sweepAngle, false)
                        val en = Math.toRadians((cmd.startAngle + cmd.sweepAngle).toDouble())
                        prev = cur
                        cur = Offset(cx + wr * cos(en).toFloat(), cy + hr * sin(en).toFloat())
                    }
                    PathCommand.Close -> {
                        p.close()
                        cur = startPt
                    }
                }
            }
            last = cur to prev
            if (gp.filled) {
                fill.addPath(p)
                anyFill = true
            }
            if (gp.stroked) stroke.addPath(p)
        }
        return ShapePath(if (anyFill) fill else null, stroke, first, last)
    }

    private fun poly(vararg pts: Float): Path = Path().apply {
        moveTo(pts[0], pts[1])
        var i = 2
        while (i < pts.size) {
            lineTo(pts[i], pts[i + 1])
            i += 2
        }
        close()
    }

    private fun regular(n: Int, w: Float, h: Float, rotation: Double = -PI / 2): Path {
        val pts = FloatArray(n * 2)
        for (i in 0 until n) {
            val a = rotation + 2 * PI * i / n
            pts[i * 2] = (w / 2 + w / 2 * cos(a)).toFloat()
            pts[i * 2 + 1] = (h / 2 + h / 2 * sin(a)).toFloat()
        }
        return poly(*pts)
    }

    private fun star(points: Int, inner: Float, w: Float, h: Float): Path {
        val pts = FloatArray(points * 4)
        for (i in 0 until points * 2) {
            val a = -PI / 2 + PI * i / points
            val r = if (i % 2 == 0) 1f else inner
            pts[i * 2] = (w / 2 + w / 2 * r * cos(a)).toFloat()
            pts[i * 2 + 1] = (h / 2 + h / 2 * r * sin(a)).toFloat()
        }
        return poly(*pts)
    }

    private fun roundRect(w: Float, h: Float, r: Float): Path {
        val rr = r.coerceIn(0f, min(w, h) / 2)
        return Path().apply { addRoundRect(RoundRect(0f, 0f, w, h, rr, rr)) }
    }

    private fun rect(w: Float, h: Float) = poly(0f, 0f, w, 0f, w, h, 0f, h)

    private fun ellipse(w: Float, h: Float): Path = Path().apply { addOval(Rect(0f, 0f, w, h)) }

    private fun closed(p: Path) = ShapePath(p, p)

    private fun open(p: Path, start: Pair<Offset, Offset>, end: Pair<Offset, Offset>) = ShapePath(null, p, start, end)

    fun preset(name: String, adj: Map<String, Float>, w: Float, h: Float): ShapePath {
        val ss = min(w, h)
        fun a(key: String, def: Float) = (adj[key] ?: def) / 100000f
        return when (name) {
            "line", "straightConnector1" -> open(
                Path().apply { moveTo(0f, 0f); lineTo(w, h) },
                Offset(0f, 0f) to Offset(w, h),
                Offset(w, h) to Offset(0f, 0f),
            )
            "bentConnector2" -> open(
                Path().apply { moveTo(0f, 0f); lineTo(w, 0f); lineTo(w, h) },
                Offset(0f, 0f) to Offset(w, 0f),
                Offset(w, h) to Offset(w, 0f),
            )
            "bentConnector3", "bentConnector4", "bentConnector5" -> {
                val x1 = w * a("adj1", 50000f)
                open(
                    Path().apply { moveTo(0f, 0f); lineTo(x1, 0f); lineTo(x1, h); lineTo(w, h) },
                    Offset(0f, 0f) to Offset(x1, 0f),
                    Offset(w, h) to Offset(x1, h),
                )
            }
            "curvedConnector2", "curvedConnector3", "curvedConnector4", "curvedConnector5" -> open(
                Path().apply { moveTo(0f, 0f); cubicTo(w / 2, 0f, w / 2, h, w, h) },
                Offset(0f, 0f) to Offset(w / 2, 0f),
                Offset(w, h) to Offset(w / 2, h),
            )
            "roundRect", "flowChartAlternateProcess" -> closed(roundRect(w, h, ss * a("adj", 16667f)))
            "round2SameRect", "round1Rect", "round2DiagRect" -> closed(roundRect(w, h, ss * a("adj1", 16667f)))
            "flowChartTerminator" -> closed(roundRect(w, h, ss / 2))
            "ellipse", "flowChartConnector", "cloud", "cloudCallout", "smileyFace", "sun", "moon",
            "flowChartSummingJunction", "flowChartOnlineStorage" -> closed(ellipse(w, h))
            "triangle", "flowChartExtract" -> closed(poly(w * a("adj", 50000f), 0f, w, h, 0f, h))
            "flowChartMerge" -> closed(poly(0f, 0f, w, 0f, w / 2, h))
            "rtTriangle" -> closed(poly(0f, 0f, w, h, 0f, h))
            "diamond", "flowChartDecision" -> closed(poly(w / 2, 0f, w, h / 2, w / 2, h, 0f, h / 2))
            "parallelogram", "flowChartInputOutput" -> {
                val o = if (name == "parallelogram") ss * a("adj", 25000f) else w / 5
                closed(poly(o, 0f, w, 0f, w - o, h, 0f, h))
            }
            "trapezoid", "flowChartManualOperation" -> {
                val o = if (name == "trapezoid") ss * a("adj", 25000f) else w / 5
                closed(poly(o, 0f, w - o, 0f, w, h, 0f, h))
            }
            "pentagon" -> closed(regular(5, w, h))
            "hexagon", "flowChartPreparation" -> {
                val o = if (name == "hexagon") ss * a("adj", 25000f) else w / 5
                closed(poly(o, 0f, w - o, 0f, w, h / 2, w - o, h, o, h, 0f, h / 2))
            }
            "heptagon" -> closed(regular(7, w, h))
            "octagon" -> {
                val o = ss * a("adj", 29289f)
                closed(poly(o, 0f, w - o, 0f, w, o, w, h - o, w - o, h, o, h, 0f, h - o, 0f, o))
            }
            "decagon" -> closed(regular(10, w, h, 0.0))
            "dodecagon" -> closed(regular(12, w, h, 0.0))
            "homePlate", "flowChartOffpageConnector" -> {
                val d = ss * a("adj", 50000f)
                closed(poly(0f, 0f, w - d, 0f, w, h / 2, w - d, h, 0f, h))
            }
            "chevron" -> {
                val d = ss * a("adj", 50000f)
                closed(poly(0f, 0f, w - d, 0f, w, h / 2, w - d, h, 0f, h, d, h / 2))
            }
            "plus", "flowChartOr" -> {
                val d = ss * a("adj", 25000f)
                closed(poly(d, 0f, w - d, 0f, w - d, d, w, d, w, h - d, w - d, h - d, w - d, h, d, h, d, h - d, 0f, h - d, 0f, d, d, d))
            }
            "star4" -> closed(star(4, 0.38f, w, h))
            "star5" -> closed(star(5, 0.382f, w, h))
            "star6" -> closed(star(6, 0.5f, w, h))
            "star7" -> closed(star(7, 0.5f, w, h))
            "star8" -> closed(star(8, 0.62f, w, h))
            "star10" -> closed(star(10, 0.62f, w, h))
            "star12" -> closed(star(12, 0.75f, w, h))
            "star16", "star24", "star32", "irregularSeal1", "irregularSeal2" -> closed(star(16, 0.8f, w, h))
            "rightArrow", "notchedRightArrow", "stripedRightArrow" -> {
                val t = h * a("adj1", 50000f)
                val head = ss * a("adj2", 50000f)
                val y1 = (h - t) / 2
                closed(poly(0f, y1, w - head, y1, w - head, 0f, w, h / 2, w - head, h, w - head, y1 + t, 0f, y1 + t))
            }
            "leftArrow" -> {
                val t = h * a("adj1", 50000f)
                val head = ss * a("adj2", 50000f)
                val y1 = (h - t) / 2
                closed(poly(w, y1, head, y1, head, 0f, 0f, h / 2, head, h, head, y1 + t, w, y1 + t))
            }
            "upArrow" -> {
                val t = w * a("adj1", 50000f)
                val head = ss * a("adj2", 50000f)
                val x1 = (w - t) / 2
                closed(poly(x1, h, x1, head, 0f, head, w / 2, 0f, w, head, x1 + t, head, x1 + t, h))
            }
            "downArrow" -> {
                val t = w * a("adj1", 50000f)
                val head = ss * a("adj2", 50000f)
                val x1 = (w - t) / 2
                closed(poly(x1, 0f, x1 + t, 0f, x1 + t, h - head, w, h - head, w / 2, h, 0f, h - head, x1, h - head))
            }
            "leftRightArrow" -> {
                val t = h * a("adj1", 50000f)
                val head = ss * a("adj2", 50000f)
                val y1 = (h - t) / 2
                closed(poly(0f, h / 2, head, 0f, head, y1, w - head, y1, w - head, 0f, w, h / 2, w - head, h, w - head, y1 + t, head, y1 + t, head, h))
            }
            "upDownArrow" -> {
                val t = w * a("adj1", 50000f)
                val head = ss * a("adj2", 50000f)
                val x1 = (w - t) / 2
                closed(poly(w / 2, 0f, w, head, x1 + t, head, x1 + t, h - head, w, h - head, w / 2, h, 0f, h - head, x1, h - head, x1, head, 0f, head))
            }
            "donut" -> {
                val d = ss * a("adj", 25000f)
                closed(
                    ellipse(w, h).apply {
                        addOval(Rect(d, d, w - d, h - d))
                        fillType = PathFillType.EvenOdd
                    },
                )
            }
            "frame" -> {
                val d = ss * a("adj1", 12500f)
                closed(
                    rect(w, h).apply {
                        addPath(poly(d, d, w - d, d, w - d, h - d, d, h - d))
                        fillType = PathFillType.EvenOdd
                    },
                )
            }
            "snip1Rect" -> {
                val d = ss * a("adj", 16667f)
                closed(poly(0f, 0f, w - d, 0f, w, d, w, h, 0f, h))
            }
            "snip2SameRect" -> {
                val d = ss * a("adj1", 16667f)
                closed(poly(d, 0f, w - d, 0f, w, d, w, h, 0f, h, 0f, d))
            }
            "snip2DiagRect" -> {
                val d = ss * a("adj2", 16667f)
                closed(poly(0f, 0f, w - d, 0f, w, d, w, h, d, h, 0f, h - d))
            }
            "can", "flowChartMagneticDisk" -> {
                val e = ss * a("adj", 25000f) / 2
                val body = Path().apply {
                    moveTo(0f, e)
                    arcTo(Rect(0f, 0f, w, 2 * e), 180f, 180f, false)
                    lineTo(w, h - e)
                    arcTo(Rect(0f, h - 2 * e, w, h), 0f, 180f, false)
                    close()
                }
                ShapePath(body, Path().apply { addPath(body); addOval(Rect(0f, 0f, w, 2 * e)) })
            }
            "cube" -> {
                val d = ss * a("adj", 25000f)
                val body = poly(0f, d, d, 0f, w, 0f, w, h - d, w - d, h, 0f, h)
                val edges = Path().apply {
                    addPath(body)
                    moveTo(0f, d); lineTo(w - d, d); lineTo(w, 0f)
                    moveTo(w - d, d); lineTo(w - d, h)
                }
                ShapePath(body, edges)
            }
            "flowChartDocument" -> closed(
                Path().apply {
                    moveTo(0f, 0f); lineTo(w, 0f); lineTo(w, h * 0.83f)
                    cubicTo(w * 0.75f, h * 0.7f, w * 0.5f, h * 1.05f, 0f, h * 0.9f)
                    close()
                },
            )
            "flowChartPredefinedProcess" -> {
                val body = rect(w, h)
                ShapePath(
                    body,
                    Path().apply {
                        addPath(body)
                        moveTo(w / 8, 0f); lineTo(w / 8, h)
                        moveTo(w * 7 / 8, 0f); lineTo(w * 7 / 8, h)
                    },
                )
            }
            "flowChartManualInput" -> closed(poly(0f, h / 5, w, 0f, w, h, 0f, h))
            "flowChartPunchedCard" -> closed(poly(w / 5, 0f, w, 0f, w, h, 0f, h, 0f, h / 5))
            "wedgeRectCallout", "wedgeRoundRectCallout", "wedgeEllipseCallout" -> {
                val body = when (name) {
                    "wedgeRoundRectCallout" -> roundRect(w, h, ss / 6)
                    "wedgeEllipseCallout" -> ellipse(w, h)
                    else -> rect(w, h)
                }
                val tipX = w / 2 + w * a("adj1", -20833f)
                val tipY = h / 2 + h * a("adj2", 62500f)
                val cx = w / 2
                val cy = h / 2
                val bw = ss / 8
                val tail = if (abs(tipX - cx) / w > abs(tipY - cy) / h) {
                    val ex = if (tipX > cx) w * 0.9f else w * 0.1f
                    poly(ex, cy - bw, tipX, tipY, ex, cy + bw)
                } else {
                    val ey = if (tipY > cy) h * 0.9f else h * 0.1f
                    poly(cx - bw, ey, tipX, tipY, cx + bw, ey)
                }
                val p = Path().apply {
                    addPath(body)
                    addPath(tail)
                    fillType = PathFillType.NonZero
                }
                ShapePath(p, p)
            }
            "heart" -> closed(
                Path().apply {
                    moveTo(w / 2, h / 4)
                    cubicTo(w / 2, -h * 0.1f, -w * 0.25f, h * 0.15f, w / 2, h)
                    cubicTo(w * 1.25f, h * 0.15f, w / 2, -h * 0.1f, w / 2, h / 4)
                    close()
                },
            )
            "pie", "chord", "arc", "blockArc" -> {
                val st = (adj["adj1"] ?: if (name == "arc") 16200000f else 0f) / 60000f
                val en = (adj["adj2"] ?: if (name == "arc") 0f else 16200000f) / 60000f
                var sweep = en - st
                if (sweep <= 0f) sweep += 360f
                val r = Rect(0f, 0f, w, h)
                when (name) {
                    "arc" -> ShapePath(null, Path().apply { arcTo(r, st, sweep, true) })
                    "pie" -> closed(Path().apply { moveTo(w / 2, h / 2); arcTo(r, st, sweep, false); close() })
                    else -> closed(Path().apply { arcTo(r, st, sweep, true); close() })
                }
            }
            "leftBracket", "rightBracket", "leftBrace", "rightBrace", "bracketPair", "bracePair" -> {
                val d = ss / 6
                val p = Path()
                if (name.startsWith("left") || name.endsWith("Pair")) {
                    val x1 = w.coerceAtMost(d * 3)
                    p.moveTo(x1, 0f); p.quadraticTo(0f, 0f, 0f, d); p.lineTo(0f, h - d); p.quadraticTo(0f, h, x1, h)
                }
                if (name.startsWith("right") || name.endsWith("Pair")) {
                    val x0 = (w - d * 3).coerceAtLeast(0f)
                    p.moveTo(x0, 0f); p.quadraticTo(w, 0f, w, d); p.lineTo(w, h - d); p.quadraticTo(w, h, x0, h)
                }
                ShapePath(null, p)
            }
            else -> closed(rect(w, h))
        }
    }
}
