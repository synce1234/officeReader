package com.officeviewer.internal.chart

import kotlin.math.cbrt
import kotlin.math.ceil
import kotlin.math.floor
import kotlin.math.log10
import kotlin.math.pow
import kotlin.math.sqrt

/** The ranges of values a histogram counts, and how many values are in each. */
internal class HistogramBins private constructor(val labels: List<String>, val counts: List<Int>) {

    /**
     * How a file asks for the ranges. [width] or [count] is set, or neither to choose the width the way Excel
     * does. [count] includes the bins below [underflow] and above [overflow].
     */
    class Rule(
        val width: Double? = null,
        val count: Int? = null,
        val underflow: Limit? = null,
        val overflow: Limit? = null,
        /** A value on the border of two ranges counts for the upper one. */
        val closedLeft: Boolean = false,
    )

    /** Where an end bin starts; a null [value] is chosen from the data. */
    class Limit(val value: Double?)

    companion object {
        private const val MAX_BINS = 1000

        fun of(values: List<Double>, rule: Rule, format: (Double) -> String): HistogramBins {
            if (values.isEmpty()) return HistogramBins(emptyList(), emptyList())
            val mean = values.average()
            val deviation = if (values.size < 2) 0.0 else sqrt(values.sumOf { (it - mean) * (it - mean) } / (values.size - 1))
            // Excel's own limits are three standard deviations away from the mean.
            val under = rule.underflow?.let { it.value ?: (mean - 3 * deviation) }
            val over = rule.overflow?.let { it.value ?: (mean + 3 * deviation) }
            val lo = under ?: over?.let { minOf(it, values.min()) } ?: values.min()
            val hi = over ?: maxOf(lo, values.max())

            val ends = (if (under != null) 1 else 0) + (if (over != null) 1 else 0)
            var width = when {
                rule.width != null && rule.width > 0 -> rule.width
                rule.count != null -> (hi - lo) / (rule.count - ends).coerceIn(1, MAX_BINS)
                else -> twoDigits(3.5 * deviation / cbrt(values.size.toDouble()))
            }
            if (!(width > 0) || !width.isFinite()) width = 1.0
            if ((hi - lo) / width > MAX_BINS) width = (hi - lo) / MAX_BINS
            fun isBelow(v: Double) = under != null && (if (rule.closedLeft) v < under else v <= under)
            fun isAbove(v: Double) = over != null && (if (rule.closedLeft) v >= over else v > over)
            // Without any room between the end bins, a range is only needed for a value on the border.
            val n = if (hi > lo) ceil((hi - lo) / width - 1e-9).toInt().coerceAtLeast(1) else if (values.all { isBelow(it) || isAbove(it) }) 0 else 1
            val counts = IntArray(n)
            var below = 0
            var above = 0
            for (v in values) {
                when {
                    isBelow(v) -> below++
                    isAbove(v) -> above++
                    else -> {
                        val at = (v - lo) / width
                        val i = if (rule.closedLeft) floor(at + 1e-9).toInt() else ceil(at - 1e-9).toInt() - 1
                        counts[i.coerceIn(0, n - 1)]++
                    }
                }
            }

            // Splitting into a number of ranges gives endless fractions, of which the first digits are enough.
            val step = if (rule.width == null && rule.count != null) 10.0.pow(floor(log10(width)) - 2) else 0.0
            fun edge(i: Int): String {
                val v = if (over != null && i == n) over else lo + i * width
                return format(clean(if (step > 0) Math.rint(v / step) * step else v))
            }
            val labels = ArrayList<String>()
            under?.let { labels.add((if (rule.closedLeft) "< " else "≤ ") + format(clean(it))) }
            for (i in 0 until n) {
                // The outermost border belongs to the only range next to it.
                val open = if (rule.closedLeft || i == 0 && under == null) "[" else "("
                val close = if (!rule.closedLeft || i == n - 1 && over == null) "]" else ")"
                labels.add("$open${edge(i)}, ${edge(i + 1)}$close")
            }
            over?.let { labels.add((if (rule.closedLeft) "≥ " else "> ") + format(clean(it))) }
            return HistogramBins(
                labels,
                listOfNotNull(below.takeIf { under != null }) + counts.toList() + listOfNotNull(above.takeIf { over != null }),
            )
        }

        private fun twoDigits(v: Double): Double = round(v, 2)

        /** [v] without the noise that adding up widths leaves in its last digits. */
        private fun clean(v: Double): Double = round(v, 12)

        private fun round(v: Double, digits: Int): Double {
            if (v == 0.0 || !v.isFinite()) return v
            val places = digits - 1 - floor(log10(kotlin.math.abs(v))).toInt()
            // Dividing by a power of ten is exact where multiplying by a fraction is not.
            return if (places >= 0) Math.rint(v * 10.0.pow(places)) / 10.0.pow(places) else Math.rint(v / 10.0.pow(-places)) * 10.0.pow(-places)
        }
    }
}
