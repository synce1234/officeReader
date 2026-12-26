package com.officeviewer.internal.chart

import com.officeviewer.model.ChartView3D
import kotlin.math.abs
import kotlin.math.cos
import kotlin.math.max
import kotlin.math.min
import kotlin.math.sin
import kotlin.math.sqrt

/** The value ranges a surface chart is colored by: one between each two gridlines of its value axis. */
internal class SurfaceBands(scale: AxisScale) {
    /** Limits of the bands, ascending; there is one more than there are bands. */
    val limits: DoubleArray = scale.ticks.toMutableList().apply {
        // A maximum the file fixes may lie between two gridlines.
        if (size < 2 || scale.max - last() > scale.unit * 1e-6) add(scale.max)
    }.toDoubleArray()

    val count: Int get() = limits.size - 1

    /** The band [v] is in. A limit belongs to the band above it, the last one to the last band. */
    fun of(v: Double): Int {
        var i = 0
        while (i < count - 1 && v >= limits[i + 1]) i++
        return i
    }

    /** Bands a shape with values from [lo] to [hi] shows in. */
    fun between(lo: Double, hi: Double): IntRange {
        val first = of(lo)
        var last = of(hi)
        if (last > first && hi <= limits[last]) last--
        return first..last
    }
}

/**
 * Places points of the chart's box on the screen. The box is 1 wide, [height] high and [depth]
 * deep; points are given as parts of its sides, z going from the front to the back. Screen
 * coordinates have their origin at the middle of the box, y pointing down.
 */
internal class SurfaceProjection(view: ChartView3D, val height: Double, val depth: Double) {
    private val sinY = sin(Math.toRadians(view.rotY.toDouble()))
    private val cosY = cos(Math.toRadians(view.rotY.toDouble()))
    private val sinX = sin(Math.toRadians(view.rotX.toDouble()))
    private val cosX = cos(Math.toRadians(view.rotX.toDouble()))

    /** From the eye to the middle of the box; null without perspective. */
    private val distance: Double? = view.fieldOfView.takeIf { it >= 0.5f }?.let {
        sqrt(1 + height * height + depth * depth) / 2 / sin(Math.toRadians(min(it, 100f) / 2.0))
    }

    /** Where the eye is, as parts of the box's width and depth. */
    val eyeX: Double
    val eyeZ: Double

    init {
        val d = distance ?: 1e4
        eyeX = d * cosX * sinY + 0.5
        eyeZ = -d * cosX * cosY / depth + 0.5
    }

    /** Sides of the box nearest to the eye: 0 or 1. */
    val nearX: Double = if (sinY >= -1e-9) 1.0 else 0.0
    val nearZ: Double = if (cosY >= -1e-9) 0.0 else 1.0

    fun project(x: Double, y: Double, z: Double, out: DoubleArray) {
        val cx = x - 0.5
        val cy = (y - 0.5) * height
        val cz = (z - 0.5) * depth
        val x1 = cx * cosY + cz * sinY
        val z1 = cz * cosY - cx * sinY
        val y2 = cy * cosX + z1 * sinX
        val z2 = z1 * cosX - cy * sinX
        val s = if (distance == null) 1.0 else distance / (distance + z2)
        out[0] = x1 * s
        out[1] = -y2 * s
    }

    companion object {
        /** Height that makes the box, seen by [view], as wide and high as a [width] by [height] area. */
        fun heightFor(view: ChartView3D, depth: Double, width: Float, height: Float): Double {
            val ry = Math.toRadians(view.rotY.toDouble())
            val rx = Math.toRadians(view.rotX.toDouble())
            val c = abs(cos(rx))
            if (c < 0.01) return 1.0
            val across = abs(cos(ry)) + depth * abs(sin(ry))
            val base = (abs(sin(ry)) + depth * abs(cos(ry))) * abs(sin(rx))
            return ((across * height / width - base) / c).coerceIn(0.3, 1.0)
        }
    }
}

/** The values of a surface: [columns] categories by [rows] series, thinned out when there are very many. */
internal class SurfaceGrid(source: List<List<Double?>>, categories: Int, limit: Int) {
    private val colAt = pick(categories, limit)
    private val rowAt = pick(source.size, limit)
    val columns: Int get() = colAt.size
    val rows: Int get() = rowAt.size

    // Office draws empty cells of a surface as zero.
    private val values = Array(rows) { r -> DoubleArray(columns) { c -> source.getOrNull(rowAt[r])?.getOrNull(colAt[c]) ?: 0.0 } }

    fun value(row: Int, column: Int): Double = values[row][column]

    /** Where a column or row lies along its side, from 0 to 1. */
    fun columnPart(c: Int): Double = part(colAt, c)
    fun rowPart(r: Int): Double = part(rowAt, r)

    // Thinned out ones are not quite evenly spaced.
    private fun part(at: IntArray, i: Int) = if (at.last() == 0) i.toDouble() else at[i].toDouble() / at.last()

    private companion object {
        /** Up to [limit] indices of [n], evenly spread, with both ends; a single one is repeated. */
        fun pick(n: Int, limit: Int): IntArray = when {
            n <= 1 -> intArrayOf(0, 0)
            n <= limit -> IntArray(n) { it }
            else -> IntArray(limit) { (it.toLong() * (n - 1) / (limit - 1)).toInt() }
        }
    }
}

internal object SurfaceGeometry {
    /**
     * Order to draw [n] cells in along one side, so that none covers one in front of it. The eye
     * is at [eye], as a part of the side; [reversed] sides run from 1 to 0.
     */
    fun backToFront(n: Int, eye: Double, reversed: Boolean): List<Int> {
        val at = if (reversed) 1 - eye else eye
        return (0 until n).sortedByDescending { abs((it + 0.5) / n - at) }
    }

    /**
     * Cuts the convex shape of [n] points (x, y, value triples in [p]) down to values from [lo]
     * to [hi], into [out]; returns the number of points left. [tmp] and [out] hold n + 2 points.
     */
    fun clip(p: DoubleArray, n: Int, lo: Double, hi: Double, tmp: DoubleArray, out: DoubleArray): Int {
        val k = half(p, n, lo, 1, tmp)
        return half(tmp, k, hi, -1, out)
    }

    private fun half(p: DoubleArray, n: Int, limit: Double, sign: Int, out: DoubleArray): Int {
        var k = 0
        for (i in 0 until n) {
            val a = i * 3
            val b = (i + 1) % n * 3
            val da = (p[a + 2] - limit) * sign
            val db = (p[b + 2] - limit) * sign
            if (da >= 0) {
                out[k * 3] = p[a]
                out[k * 3 + 1] = p[a + 1]
                out[k * 3 + 2] = p[a + 2]
                k++
            }
            if (da > 0 && db < 0 || da < 0 && db > 0) {
                val t = da / (da - db)
                out[k * 3] = p[a] + (p[b] - p[a]) * t
                out[k * 3 + 1] = p[a + 1] + (p[b + 1] - p[a + 1]) * t
                out[k * 3 + 2] = limit
                k++
            }
        }
        return k
    }

    /** How brightly a facet is lit that rises by [dx] and [dz] per width of the box: about 1 when level. */
    fun light(dx: Double, dz: Double): Double {
        val len = sqrt(dx * dx + 1 + dz * dz)
        // From above, a little to the left and the front.
        val dot = (0.4 * dx + 0.8 + 0.45 * dz) / len
        return 0.7 + 0.35 * max(0.0, dot)
    }
}
