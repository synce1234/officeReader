package com.officeviewer.internal.formula

import com.officeviewer.internal.formula.FormulaError.DIV0
import com.officeviewer.internal.formula.FormulaError.NA
import com.officeviewer.internal.formula.FormulaError.NUM
import com.officeviewer.internal.formula.FormulaError.REF
import com.officeviewer.internal.formula.FormulaError.VALUE
import java.math.BigDecimal
import java.math.MathContext
import java.math.RoundingMode
import kotlin.math.abs
import kotlin.math.exp
import kotlin.math.floor
import kotlin.math.ln
import kotlin.math.pow
import kotlin.math.sqrt
import kotlin.math.truncate

/** Statistics of a list of numbers, of pairs of numbers, and lines fitted to them. */
internal object FormulaStats {
    // ------------------------------------------------------------------ one list

    /** The value below which the part [k] of [x] lies; [inclusive] as PERCENTILE.INC has it, or as PERCENTILE.EXC. */
    fun percentile(x: List<Double>, k: Double, inclusive: Boolean): Double {
        if (x.isEmpty() || (if (inclusive) k < 0 || k > 1 else k <= 0 || k >= 1)) throw Fail(NUM)
        val list = x.sorted()
        // Counted from 0, and whole when it is so but for rounding.
        val at = (if (inclusive) k * (list.size - 1) else k * (list.size + 1) - 1).let { a -> Math.rint(a).let { if (abs(a - it) < 1e-9) it else a } }
        if (at < 0 || at > list.size - 1) throw Fail(NUM)
        val i = floor(at).toInt()
        return if (i == list.size - 1) list[i] else list[i] + (at - i) * (list[i + 1] - list[i])
    }

    fun quartile(x: List<Double>, quarter: Double, inclusive: Boolean): Double {
        val q = truncate(quarter)
        if (q < 0 || q > 4) throw Fail(NUM)
        return percentile(x, q / 4, inclusive)
    }

    fun percentRank(x: List<Double>, value: Double, digits: Double, inclusive: Boolean): Double {
        if (x.isEmpty() || digits < 1) throw Fail(NUM)
        val list = x.sorted()
        if (value < list.first() || value > list.last()) throw Fail(NA)
        val below = list.count { it < value }
        val rank = if (list[below] == value) below.toDouble() else below - 1 + (value - list[below - 1]) / (list[below] - list[below - 1])
        val part = if (!inclusive) (rank + 1) / (list.size + 1) else if (list.size == 1) 1.0 else rank / (list.size - 1)
        return BigDecimal(part).round(MathContext(15)).setScale(minOf(truncate(digits), 15.0).toInt(), RoundingMode.DOWN).toDouble()
    }

    /** The values there are most of, in the order they come in. */
    fun modes(x: List<Double>): List<Double> {
        val counts = LinkedHashMap<Double, Int>()
        for (v in x) counts[v + 0.0] = (counts[v + 0.0] ?: 0) + 1
        val most = counts.values.maxOrNull() ?: 0
        if (most < 2) throw Fail(NA)
        return counts.filterValues { it == most }.keys.toList()
    }

    /** How many of [x] are up to each of [bins] but above the one before, and how many above them all. */
    fun frequency(x: List<Double>, bins: List<Double>): Grid {
        val order = bins.indices.sortedBy { bins[it] }
        val counts = DoubleArray(bins.size + 1)
        val sorted = order.map { bins[it] }
        for (v in x) {
            // Of equal bins the first has them all.
            val k = sorted.binarySearch(v).let { if (it < 0) -it - 1 else it }
            counts[if (k == sorted.size) k else order[sorted.indexOf(sorted[k])]]++
        }
        return FormulaArrays.build(counts.size, 1) { r, _ -> counts[r] }
    }

    fun trimMean(x: List<Double>, part: Double): Double {
        if (part < 0 || part >= 1) throw Fail(NUM)
        filled(x)
        val cut = floor(x.size * part / 2).toInt()
        return x.sorted().subList(cut, x.size - cut).average()
    }

    /** What these make of no numbers at all is not documented. */
    private fun filled(x: List<Double>) = if (x.isEmpty()) throw NoValue() else x

    fun averageDeviation(x: List<Double>): Double = filled(x).average().let { mean -> x.sumOf { abs(it - mean) } / x.size }

    fun squares(x: List<Double>): Double = filled(x).average().let { mean -> x.sumOf { (it - mean) * (it - mean) } }

    fun geometricMean(x: List<Double>): Double = if (filled(x).any { it <= 0 }) throw Fail(NUM) else exp(x.sumOf { ln(it) } / x.size)

    fun harmonicMean(x: List<Double>): Double = if (filled(x).any { it <= 0 }) throw Fail(NUM) else x.size / x.sumOf { 1 / it }

    /** The sum of the [power]th powers of how far the values are from their mean, in units of their deviation. */
    private fun moment(x: List<Double>, power: Int, least: Int, whole: Boolean): Double {
        if (x.size < least) throw Fail(DIV0)
        val s = sqrt(squares(x) / (if (whole) x.size else x.size - 1))
        if (s == 0.0) throw Fail(DIV0)
        val mean = x.average()
        return x.sumOf { ((it - mean) / s).pow(power) }
    }

    fun skew(x: List<Double>, whole: Boolean): Double {
        val n = x.size.toDouble()
        return moment(x, 3, 3, whole) * if (whole) 1 / n else n / ((n - 1) * (n - 2))
    }

    fun kurtosis(x: List<Double>): Double {
        val n = x.size.toDouble()
        return moment(x, 4, 4, false) * n * (n + 1) / ((n - 1) * (n - 2) * (n - 3)) - 3 * (n - 1) * (n - 1) / ((n - 2) * (n - 3))
    }

    // ------------------------------------------------------------------ pairs

    /** The sums of squares and products of pairs of numbers about their means. */
    class Pairs(val x: List<Double>, val y: List<Double>) {
        val differences = x.indices.map { x[it] - y[it] }
        private val n = x.size
        private val meanX = if (n == 0) 0.0 else x.average()
        private val meanY = if (n == 0) 0.0 else y.average()
        private val xx = x.sumOf { (it - meanX) * (it - meanX) }
        private val yy = y.sumOf { (it - meanY) * (it - meanY) }
        private val xy = x.indices.sumOf { (x[it] - meanX) * (y[it] - meanY) }

        fun correlation(): Double = if (xx == 0.0 || yy == 0.0) throw Fail(DIV0) else xy / (sqrt(xx) * sqrt(yy))

        fun covariance(whole: Boolean): Double = (if (whole) n else n - 1).let { if (it < 1) throw Fail(DIV0) else xy / it }

        fun slope(): Double = if (xx == 0.0) throw Fail(DIV0) else xy / xx

        /** The value at [at] of the line through the pairs. */
        fun line(at: Double): Double = meanY + slope() * (at - meanX)
    }

    // ------------------------------------------------------------------ lines through many points

    private fun values(g: Grid): DoubleArray {
        if (g.rows.toLong() * g.cols > FormulaArrays.MAX_CELLS) throw NoValue()
        return DoubleArray(g.rows * g.cols) {
            when (val v = g.get(it / g.cols, it % g.cols)) {
                is Double -> v
                // What Excel makes of a blank cell among them is not documented.
                null -> throw NoValue()
                else -> throw Fail(v as? FormulaError ?: VALUE)
            }
        }
    }

    /**
     * The straight line, or plane, nearest to the points of [ys] and [xs]; a curve of powers if [curved].
     * It goes through 0 (or 1) unless [free].
     */
    class Fit(private val ys: Grid, private val xs: Grid?, private val free: Boolean, private val curved: Boolean) {
        private val n = ys.rows * ys.cols

        /** Whether each variable has a column of [xs]; otherwise it is a row, or [xs] is all of one variable. */
        private val byColumn = xs != null && ys.cols == 1 && xs.rows == ys.rows
        private val byRow = xs != null && !byColumn && ys.rows == 1 && xs.cols == ys.cols
        private val columns: List<DoubleArray>
        private val y: DoubleArray

        /** The factor of each variable, and what is added to them. */
        private val factors: DoubleArray
        private val base: Double

        /** The inverse of what the variables were divided by to stand at right angles; it tells how sure each factor is. */
        private val inverse: Array<DoubleArray>
        private val means: DoubleArray

        init {
            if (xs != null && !byColumn && !byRow && (xs.rows != ys.rows || xs.cols != ys.cols)) throw Fail(REF)
            y = values(ys)
            if (curved) for (i in y.indices) y[i] = if (y[i] <= 0) throw Fail(NUM) else ln(y[i])
            columns = if (xs == null) listOf(DoubleArray(n) { it + 1.0 }) else variables(xs)
            val k = columns.size
            if (k > 64) throw NoValue()
            means = DoubleArray(k) { if (free) columns[it].average() else 0.0 }
            val meanY = if (free) y.average() else 0.0
            val q = Array(k) { c -> DoubleArray(n) { columns[c][it] - means[c] } }
            val r = Array(k) { DoubleArray(k) }
            for (c in 0 until k) {
                val length = sqrt(q[c].sumOf { it * it })
                repeat(2) {
                    for (b in 0 until c) {
                        val part = (0 until n).sumOf { q[b][it] * q[c][it] }
                        r[b][c] += part
                        for (i in 0 until n) q[c][i] -= part * q[b][i]
                    }
                }
                r[c][c] = sqrt(q[c].sumOf { it * it })
                // One that the others make up has no factor of its own; which of them Excel leaves out is not documented.
                if (r[c][c] <= length * 1e-9) throw NoValue()
                for (i in 0 until n) q[c][i] /= r[c][c]
            }
            inverse = Array(k) { DoubleArray(k) }
            for (c in 0 until k) for (b in c downTo 0) {
                inverse[b][c] = ((if (b == c) 1.0 else 0.0) - (b + 1..c).sumOf { r[b][it] * inverse[it][c] }) / r[b][b]
            }
            val along = DoubleArray(k) { c -> (0 until n).sumOf { q[c][it] * (y[it] - meanY) } }
            factors = DoubleArray(k) { b -> (b until k).sumOf { inverse[b][it] * along[it] } }
            base = if (free) meanY - factors.indices.sumOf { factors[it] * means[it] } else 0.0
        }

        private fun variables(g: Grid): List<DoubleArray> {
            val all = values(g)
            return when {
                byColumn -> List(g.cols) { c -> DoubleArray(g.rows) { all[it * g.cols + c] } }
                byRow -> List(g.rows) { r -> DoubleArray(g.cols) { all[r * g.cols + it] } }
                else -> listOf(all)
            }
        }

        private fun shown(v: Double) = if (curved) exp(v) else v

        /** What the line has at [at], or at the points it was made from. */
        fun along(at: Grid?): Grid {
            val g = at ?: xs ?: return FormulaArrays.build(ys.rows, ys.cols) { r, c -> shown(base + factors[0] * (r * ys.cols + c + 1)) }
            if (columns.size == 1) {
                val all = values(g)
                return FormulaArrays.build(g.rows, g.cols) { r, c -> shown(base + factors[0] * all[r * g.cols + c]) }
            }
            if ((if (byColumn) g.cols else g.rows) != columns.size) throw Fail(REF)
            val points = variables(g)
            val values = DoubleArray(points[0].size) { i -> shown(base + factors.indices.sumOf { factors[it] * points[it][i] }) }
            return if (byColumn) FormulaArrays.build(values.size, 1) { r, _ -> values[r] } else FormulaArrays.build(1, values.size) { _, c -> values[c] }
        }

        /** The factors, last first, and the base, as LINEST and LOGEST give them; with how good they are below if [more]. */
        fun table(more: Boolean): Grid {
            val k = factors.size
            val first = List(k + 1) { shown(if (it == k) base else factors[k - 1 - it]) }
            if (!more) return FormulaArrays.build(1, k + 1) { _, c -> first[c] }
            val left = n - k - if (free) 1 else 0
            val rest = (0 until n).sumOf { i -> (y[i] - base - factors.indices.sumOf { factors[it] * columns[it][i] }).let { it * it } }
            val meanY = if (free) y.average() else 0.0
            val total = y.sumOf { (it - meanY) * (it - meanY) }
            // Excel's figures for points that are all on the line are not documented.
            if (left <= 0 || rest <= total * 1e-20) throw NoValue()
            val s = sqrt(rest / left)
            val errors = List(k) { b -> s * sqrt((b until k).sumOf { inverse[b][it] * inverse[b][it] }) }
            val baseError = if (!free) NA else s * sqrt(1.0 / n + (0 until k).sumOf { c -> (0..c).sumOf { inverse[it][c] * means[it] }.let { it * it } })
            val below = listOf(
                errors.reversed() + baseError,
                listOf(1 - rest / total, s),
                listOf((total - rest) / k / (rest / left), left.toDouble()),
                listOf(total - rest, rest),
            )
            return FormulaArrays.build(5, k + 1) { r, c -> if (r == 0) first[c] else below[r - 1].getOrElse(c) { NA } }
        }
    }
}
