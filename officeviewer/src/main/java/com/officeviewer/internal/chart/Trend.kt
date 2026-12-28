package com.officeviewer.internal.chart

import com.officeviewer.model.TrendlineType
import java.math.BigDecimal
import java.math.MathContext
import java.math.RoundingMode
import kotlin.math.abs
import kotlin.math.exp
import kotlin.math.floor
import kotlin.math.ln
import kotlin.math.log10
import kotlin.math.max
import kotlin.math.pow

/**
 * The curve of a trendline by least squares. [coefficients]: of the powers of x from 0 on for lines and polynomials,
 * c and b of c·e^(bx) and of c·x^b, b and a of b + a·ln(x).
 */
internal class Trend private constructor(val type: TrendlineType, val coefficients: List<Double>, val rSquared: Double?, private val curve: (Double) -> Double) {

    fun valueAt(x: Double): Double = curve(x)

    /** The curve as Excel writes it. [format] is for its numbers. */
    fun equation(format: (Double) -> String = ::number): String {
        val sb = StringBuilder("y = ")
        fun factor(c: Double) = format(c).let { if (it == "1") "" else if (it == "-1") "-" else it }
        fun plus(c: Double) = format(abs(c)).let { if (it == "0") "" else if (c < 0) " - $it" else " + $it" }
        when (type) {
            TrendlineType.EXPONENTIAL -> sb.append("${factor(coefficients[0])}e^(${factor(coefficients[1])}x)")
            TrendlineType.POWER -> sb.append("${factor(coefficients[0])}x^${format(coefficients[1])}")
            TrendlineType.LOGARITHMIC -> sb.append("${factor(coefficients[1])}ln(x)${plus(coefficients[0])}")
            else -> {
                var first = true
                for (k in coefficients.indices.reversed()) {
                    val c = coefficients[k]
                    val x = if (k == 0) "" else if (k == 1) "x" else "x${POWERS[k]}"
                    val size = format(abs(c))
                    if (size == "0") continue
                    val term = if (size == "1" && k > 0) x else size + x
                    sb.append(if (first) (if (c < 0) "-" else "") else if (c < 0) " - " else " + ").append(term)
                    first = false
                }
                if (first) sb.append("0")
            }
        }
        return sb.toString()
    }

    companion object {
        private const val POWERS = "⁰¹²³⁴⁵⁶"
        const val MAX_ORDER = 6

        /** Five digits, at most four after the point, as Excel shows the numbers of equations. */
        fun number(v: Double): String {
            if (v == 0.0 || !v.isFinite()) return "0"
            val size = floor(log10(abs(v))).toInt()
            if (size < -4 || size >= 15) {
                val d = BigDecimal(v).round(MathContext(if (size < 0) 1 else 5))
                val digits = d.unscaledValue().toString().trimEnd('0').ifEmpty { "0" }
                val sign = if (digits.startsWith("-")) "-" else ""
                val plain = digits.removePrefix("-")
                val e = floor(log10(abs(d.toDouble())) + 1e-9).toInt()
                return sign + plain.take(1) + (if (plain.length > 1) "." + plain.drop(1) else "") + "E" + (if (e < 0) "-" else "+") + abs(e).toString().padStart(2, '0')
            }
            val s = BigDecimal(v).setScale((4 - max(size, 0)).coerceIn(0, 4), RoundingMode.HALF_UP).stripTrailingZeros()
            return if (s.signum() == 0) "0" else s.toPlainString()
        }

        /** Null when there is no such curve through [points], pairs of x and y: too few, or some that it cannot have. */
        fun fit(type: TrendlineType, points: List<Pair<Double, Double>>, order: Int = 2, intercept: Double? = null): Trend? {
            if (points.any { !it.first.isFinite() || !it.second.isFinite() }) return null
            val logX = type == TrendlineType.LOGARITHMIC || type == TrendlineType.POWER
            val logY = type == TrendlineType.EXPONENTIAL || type == TrendlineType.POWER
            if (logX && points.any { it.first <= 0 } || logY && points.any { it.second <= 0 }) return null
            val xs = DoubleArray(points.size) { i -> points[i].first.let { if (logX) ln(it) else it } }
            val ys = DoubleArray(points.size) { i -> points[i].second.let { if (logY) ln(it) else it } }
            // Excel fixes where the curve starts for these only.
            val start = when (type) {
                TrendlineType.LINEAR, TrendlineType.POLYNOMIAL -> intercept
                TrendlineType.EXPONENTIAL -> intercept?.let { if (it > 0) ln(it) else return null }
                else -> null
            }
            val p = polynomial(xs, ys, if (type == TrendlineType.POLYNOMIAL) order.coerceIn(2, MAX_ORDER) else 1, start) ?: return null
            val r2 = rSquared(xs, ys, start, p.second)
            val (c, value) = p
            return when (type) {
                TrendlineType.EXPONENTIAL -> Trend(type, listOf(exp(c[0]), c[1]), r2) { exp(value(it)) }
                TrendlineType.POWER -> Trend(type, listOf(exp(c[0]), c[1]), r2) { exp(value(ln(it))) }
                TrendlineType.LOGARITHMIC -> Trend(type, c, r2) { value(ln(it)) }
                else -> Trend(type, c, r2, value)
            }
        }

        private fun rSquared(xs: DoubleArray, ys: DoubleArray, start: Double?, value: (Double) -> Double): Double? {
            val error = xs.indices.sumOf { (ys[it] - value(xs[it])).pow(2) }
            if (start != null) {
                val explained = xs.sumOf { (value(it) - start).pow(2) }
                return if (explained + error > 0) explained / (explained + error) else null
            }
            val mean = ys.average()
            val total = ys.sumOf { (it - mean).pow(2) }
            return if (total > 0) (1 - error / total).coerceAtLeast(0.0) else null
        }

        /** Coefficients of the polynomial of [order] through the points, and the polynomial; [start] is its value at 0 when that is given. */
        private fun polynomial(xs: DoubleArray, ys: DoubleArray, order: Int, start: Double?): Pair<List<Double>, (Double) -> Double>? {
            val first = if (start == null) 0 else 1
            if (xs.distinct().size < order + 1 - first || xs.isEmpty()) return null
            // Worked out on numbers from -1 to 1, or powers of large ones would leave nothing of the small ones.
            val center = if (start == null) (xs.min() + xs.max()) / 2 else 0.0
            val scale = xs.maxOf { abs(it - center) }.takeIf { it > 0 } ?: return null
            val n = order + 1 - first
            val m = Array(n) { DoubleArray(n + 1) }
            for (i in xs.indices) {
                val t = (xs[i] - center) / scale
                val y = ys[i] - (start ?: 0.0)
                for (r in 0 until n) {
                    for (k in 0 until n) m[r][k] += t.pow(r + k + 2 * first)
                    m[r][n] += y * t.pow(r + first)
                }
            }
            val solved = solve(m) ?: return null
            val c = DoubleArray(order + 1) { if (it < first) start!! else solved[it - first] }
            val value = { x: Double -> val t = (x - center) / scale; c.foldRight(0.0) { a, sum -> sum * t + a } }
            // The same in powers of x: ((x - center) / scale)^k written out.
            val out = DoubleArray(order + 1)
            for (k in 0..order) {
                var choose = 1.0
                for (j in 0..k) {
                    out[k - j] += c[k] * choose * (-center).pow(j) / scale.pow(k)
                    choose = choose * (k - j) / (j + 1)
                }
            }
            // What is left of numbers that cancel out is nothing.
            val far = xs.maxOf { abs(it) }
            val high = ys.maxOf { abs(it) }
            return out.mapIndexed { k, v -> if (k >= first && abs(v) * far.pow(k) < high * 1e-13) 0.0 else v } to value
        }

        /** Solves the equations in the rows of [m], whose last column is what each comes to. */
        private fun solve(m: Array<DoubleArray>): DoubleArray? {
            val n = m.size
            for (c in 0 until n) {
                val pivot = (c until n).maxBy { abs(m[it][c]) }
                if (abs(m[pivot][c]) < 1e-12) return null
                m[c] = m[pivot].also { m[pivot] = m[c] }
                for (r in 0 until n) if (r != c) {
                    val f = m[r][c] / m[c][c]
                    for (k in c..n) m[r][k] -= f * m[c][k]
                }
            }
            return DoubleArray(n) { m[it][n] / m[it][it] }
        }
    }
}
