package com.officeviewer.internal.shape

import com.officeviewer.model.PathCommand
import kotlin.math.PI
import kotlin.math.abs
import kotlin.math.atan2
import kotlin.math.ceil
import kotlin.math.cos
import kotlin.math.floor
import kotlin.math.max
import kotlin.math.sin
import kotlin.math.tan

/** Parts of ellipses as curves. */
internal object Arcs {
    /**
     * The part of the ellipse around ([cx], [cy]) that starts [from] degrees on and is [sweep] degrees long, clockwise, both on the circle
     * the ellipse is a stretched form of. Each curve has its two control points and its end.
     */
    @Suppress("LongParameterList")
    fun curves(cx: Double, cy: Double, rx: Double, ry: Double, from: Double, sweep: Double): List<DoubleArray> {
        // In quarters at most, which curves come close enough to; no more than twice around.
        val n = max(1, ceil(abs(sweep) / 90 - 1e-6).toInt()).coerceAtMost(8)
        val step = Math.toRadians(sweep.coerceIn(-720.0, 720.0) / n)
        val k = 4.0 / 3 * tan(step / 4)
        return List(n) { i ->
            val a = Math.toRadians(from) + step * i
            val b = a + step
            doubleArrayOf(
                cx + rx * (cos(a) - k * sin(a)), cy + ry * (sin(a) + k * cos(a)),
                cx + rx * (cos(b) + k * sin(b)), cy + ry * (sin(b) - k * cos(b)),
                cx + rx * cos(b), cy + ry * sin(b),
            )
        }
    }

    /** What [arc] draws from ([x], [y]) on. */
    fun curves(arc: PathCommand.ArcTo, x: Float, y: Float): List<PathCommand.CubicTo> {
        val rx = abs(arc.wR.toDouble())
        val ry = abs(arc.hR.toDouble())
        // Its angles are those of lines from the middle of the ellipse, not those on the circle.
        fun onCircle(degrees: Double): Double {
            if (rx == 0.0 || ry == 0.0) return degrees
            val a = degrees * PI / 180
            val turns = floor(degrees / 360)
            val v = Math.toDegrees(atan2(rx * sin(a), ry * cos(a)))
            return turns * 360 + if (v < -1e-9) v + 360 else max(v, 0.0)
        }
        val from = onCircle(arc.startAngle.toDouble())
        val sweep = if (abs(arc.sweepAngle) % 360 == 0f) arc.sweepAngle.toDouble() else onCircle(arc.startAngle.toDouble() + arc.sweepAngle) - from
        val a = Math.toRadians(from)
        return curves(x - rx * cos(a), y - ry * sin(a), rx, ry, from, sweep).map { c ->
            PathCommand.CubicTo(c[0].toFloat(), c[1].toFloat(), c[2].toFloat(), c[3].toFloat(), c[4].toFloat(), c[5].toFloat())
        }
    }
}
