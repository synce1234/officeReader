package com.officeviewer.internal.chart

import com.officeviewer.model.ChartBox
import kotlin.math.floor

/** Works out the boxes of a box-and-whisker chart. */
internal object BoxStatistics {

    /**
     * With [inclusive], quartiles are those of Excel's QUARTILE.INC, else of QUARTILE.EXC. Values more than
     * one and a half times the height of the box away from it are outliers, which the whiskers leave out.
     */
    fun of(values: List<Double>, inclusive: Boolean): ChartBox? {
        if (values.isEmpty()) return null
        val v = values.sorted()
        val q1 = quantile(v, 0.25, inclusive)
        val q3 = quantile(v, 0.75, inclusive)
        val reach = (q3 - q1) * 1.5
        val (inner, outliers) = v.partition { it >= q1 - reach && it <= q3 + reach }
        return ChartBox(
            low = minOf(inner.firstOrNull() ?: q1, q1),
            q1 = q1,
            median = quantile(v, 0.5, inclusive),
            q3 = q3,
            high = maxOf(inner.lastOrNull() ?: q3, q3),
            mean = v.average(),
            outliers = outliers,
            inner = inner,
        )
    }

    private fun quantile(sorted: List<Double>, p: Double, inclusive: Boolean): Double {
        val n = sorted.size
        val at = (if (inclusive) (n - 1) * p else (n + 1) * p - 1).coerceIn(0.0, n - 1.0)
        val i = floor(at).toInt()
        val next = sorted[minOf(i + 1, n - 1)]
        return sorted[i] + (next - sorted[i]) * (at - i)
    }
}
