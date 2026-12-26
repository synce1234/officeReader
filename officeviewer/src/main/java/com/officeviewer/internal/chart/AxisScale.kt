package com.officeviewer.internal.chart

import kotlin.math.abs
import kotlin.math.ceil
import kotlin.math.floor
import kotlin.math.log10
import kotlin.math.max
import kotlin.math.pow
import kotlin.math.roundToLong

/** A value axis range with evenly spaced gridlines, chosen the way Excel picks "Auto" bounds. */
internal class AxisScale(val min: Double, val max: Double, val unit: Double) {

    /** Values of the major gridlines, from [min] to [max]. */
    val ticks: List<Double> by lazy {
        val n = ((max - min) / unit + 1e-9).toLong().coerceIn(0, 1000)
        (0..n).map { clean(min + it * unit) }
    }

    /** 0 at [min], 1 at [max]. */
    fun fraction(v: Double): Double = if (max == min) 0.0 else (v - min) / (max - min)

    private fun clean(v: Double): Double {
        val r = (v / unit).roundToLong() * unit
        return if (abs(r) < unit * 1e-9) 0.0 else r
    }

    companion object {
        /**
         * Picks bounds and a major unit for data between [dataMin] and [dataMax]. Bounds and unit the
         * file fixes win. [maxTicks] is how many gridlines fit in the space available. Only flat charts
         * leave [headroom] past the data.
         */
        fun compute(
            dataMin: Double,
            dataMax: Double,
            fixedMin: Double? = null,
            fixedMax: Double? = null,
            fixedUnit: Double? = null,
            maxTicks: Int = 10,
            headroom: Boolean = true,
        ): AxisScale {
            var lo = if (dataMin.isFinite()) dataMin else 0.0
            var hi = if (dataMax.isFinite()) dataMax else 1.0
            if (lo > hi) lo = hi.also { hi = lo }
            // Excel starts at zero unless all values are close together, away from zero.
            if (lo >= 0 && (hi == 0.0 || lo <= hi * 5 / 6)) lo = 0.0
            if (hi <= 0 && (lo == 0.0 || hi >= lo * 5 / 6)) hi = 0.0
            fixedMin?.let { lo = it }
            fixedMax?.let { hi = it }
            if (hi <= lo) hi = lo + if (lo == 0.0) 1.0 else abs(lo)

            val range = hi - lo
            val unit = fixedUnit?.takeIf { it > 0 && range / it <= 1000 }
                ?: niceUnit(range / maxTicks.coerceIn(2, 10))
            val room = if (headroom) range * 0.05 else 0.0
            // Headroom: 5% of the range past the data, then out to the next gridline.
            val min = fixedMin ?: if (lo == 0.0) 0.0 else floor((lo - (if (lo < 0) room else 0.0)) / unit) * unit
            var mx = fixedMax ?: if (hi == 0.0) 0.0 else ceil((hi + (if (hi > 0) room else 0.0)) / unit - 1e-9) * unit
            if (mx <= min) mx = min + unit
            return AxisScale(min, mx, unit)
        }

        /** The smallest of 1, 2, 5 times a power of ten that is at least [raw]. */
        fun niceUnit(raw: Double): Double {
            if (raw <= 0 || !raw.isFinite()) return 1.0
            val mag = 10.0.pow(floor(log10(raw)))
            val f = raw / mag
            val nice = when {
                f <= 1.0 + 1e-9 -> 1.0
                f <= 2.0 + 1e-9 -> 2.0
                f <= 5.0 + 1e-9 -> 5.0
                else -> 10.0
            }
            return max(nice * mag, Double.MIN_VALUE)
        }
    }
}
