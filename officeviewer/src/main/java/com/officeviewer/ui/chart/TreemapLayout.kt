package com.officeviewer.ui.chart

import androidx.compose.ui.geometry.Rect
import kotlin.math.max
import kotlin.math.min

/** Divides a rectangle into parts by size, each as close to a square as it gets ("squarified" treemap). */
internal object TreemapLayout {

    /** The part of [area] for each of [sizes], which are positive and go from the largest down. */
    fun split(sizes: List<Double>, area: Rect): List<Rect> {
        val out = ArrayList<Rect>(sizes.size)
        var rest = area
        var left = sizes.sum()
        var from = 0
        while (from < sizes.size) {
            if (rest.width <= 0f || rest.height <= 0f || left <= 0.0) {
                while (out.size < sizes.size) out.add(Rect(rest.left, rest.top, rest.left, rest.top))
                break
            }
            val short = min(rest.width, rest.height).toDouble()
            val scale = rest.width.toDouble() * rest.height / left
            // A row along the shorter side takes more parts as long as that makes the worst one squarer.
            var to = from + 1
            var sum = sizes[from] * scale
            var worst = ratio(sizes[from] * scale, sizes[from] * scale, sum, short)
            while (to < sizes.size) {
                val s = sum + sizes[to] * scale
                val r = ratio(sizes[from] * scale, sizes[to] * scale, s, short)
                if (r > worst) break
                worst = r
                sum = s
                to++
            }
            val thick = if (to == sizes.size) max(rest.width, rest.height) else (sum / short).toFloat()
            val column = rest.width >= rest.height
            var along = if (column) rest.top else rest.left
            for (i in from until to) {
                val length = (sizes[i] * scale / sum * short).toFloat()
                out.add(
                    if (column) Rect(rest.left, along, rest.left + thick, along + length)
                    else Rect(along, rest.top, along + length, rest.top + thick),
                )
                along += length
            }
            rest = if (column) Rect(rest.left + thick, rest.top, rest.right, rest.bottom)
            else Rect(rest.left, rest.top + thick, rest.right, rest.bottom)
            for (i in from until to) left -= sizes[i]
            from = to
        }
        return out
    }

    /** How far from square the parts of a row are at most, given its largest and smallest part. */
    private fun ratio(largest: Double, smallest: Double, sum: Double, short: Double): Double =
        max(short * short * largest / (sum * sum), sum * sum / (short * short * smallest))
}
