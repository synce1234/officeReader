package com.officeviewer.internal.formula

import com.officeviewer.internal.formula.FormulaError.DIV0
import com.officeviewer.internal.formula.FormulaError.NA
import com.officeviewer.internal.formula.FormulaError.NUM
import kotlin.math.abs
import kotlin.math.exp
import kotlin.math.floor
import kotlin.math.ln
import kotlin.math.ln1p
import kotlin.math.min
import kotlin.math.pow
import kotlin.math.sqrt

/** Distributions of chances, and the functions they are made of. */
internal object FormulaChances {
    /** Steps after which a series is given up. */
    private const val STEPS = 20_000
    private const val TINY = 1e-300
    private const val EPS = 1e-16
    private val HALF_LN_2PI = 0.5 * ln(2 * Math.PI)

    // ------------------------------------------------------------------ the gamma function

    /** Lanczos' numbers for g = 607/128. */
    private val LANCZOS = doubleArrayOf(
        0.99999999999999709182, 57.156235665862923517, -59.597960355475491248, 14.136097974741747174, -0.49191381609762019978,
        .33994649984811888699e-4, .46523628927048575665e-4, -.98374475304879564677e-4, .15808870322491248884e-3, -.21026444172410488319e-3,
        .21743961811521264320e-3, -.16431810653676389022e-3, .84418223983852743293e-4, -.26190838401581408670e-4, .36899182659531624704e-5,
    )

    /** The logarithm of the gamma function of [x], above 0. */
    fun lnGamma(x: Double): Double {
        // Near 1 and 2 it is close to 0, and has to be so exactly there.
        if (x == 1.0 || x == 2.0) return 0.0
        if (x > 1e6) return (x - 0.5) * ln(x) - x + HALF_LN_2PI + 1 / (12 * x)
        val t = x + 607.0 / 128 + 0.5
        var sum = LANCZOS[0]
        for (i in 1 until LANCZOS.size) sum += LANCZOS[i] / (x + i)
        return (x + 0.5) * ln(t) - t + ln(2.5066282746310005 * sum / x)
    }

    fun gamma(x: Double): Double {
        if (x == floor(x)) {
            if (x <= 0 || x > 171) throw Fail(NUM)
            return (2 until x.toInt()).fold(1.0) { a, b -> a * b }
        }
        val y = if (x < 0.5) Math.PI / (Math.sin(Math.PI * x) * gamma(1 - x)) else exp(lnGamma(x))
        return if (y.isInfinite() || y.isNaN()) throw Fail(NUM) else y
    }

    /** How far Stirling's formula for the logarithm of the factorial of [n] is off. */
    private fun stirling(n: Double): Double {
        if (n <= 15) return lnGamma(n + 1) - (n + 0.5) * ln(n) + n - HALF_LN_2PI
        val s = n * n
        return (1.0 / 12 - (1.0 / 360 - (1.0 / 1260 - (1.0 / 1680 - 1.0 / 1188 / s) / s) / s) / s) / n
    }

    /** x ln(x / m) + m - x, exact also where [x] and [m] are close. */
    private fun apart(x: Double, m: Double): Double {
        if (abs(x - m) < 0.1 * (x + m)) {
            val v = (x - m) / (x + m)
            var sum = (x - m) * v
            var term = 2 * x * v
            for (j in 1..1000) {
                term *= v * v
                val next = sum + term / (2 * j + 1)
                if (next == sum) break
                sum = next
            }
            return sum
        }
        return x * ln(x / m) + m - x
    }

    /** m^x e^-m / x!, for any [x] from 0 on. */
    fun poisson(x: Double, m: Double): Double = when {
        m == 0.0 -> if (x == 0.0) 1.0 else 0.0
        x == 0.0 -> exp(-m)
        x < 1e-5 * min(m, 1.0) || m < TINY -> exp(-m + x * ln(m) - lnGamma(x + 1))
        else -> exp(-stirling(x) - apart(x, m)) / sqrt(2 * Math.PI * x)
    }

    /** The chance of [x] out of [n], for a chance [p] of each and [q] against it; [x] and [n] need not be whole. */
    fun binomial(x: Double, n: Double, p: Double, q: Double): Double {
        if (p == 0.0) return if (x == 0.0) 1.0 else 0.0
        if (q == 0.0) return if (x == n) 1.0 else 0.0
        if (x == 0.0) return exp(if (p < 0.1) n * ln1p(-p) else n * ln(q))
        if (x == n) return exp(if (q < 0.1) n * ln1p(-q) else n * ln(p))
        val c = stirling(n) - stirling(x) - stirling(n - x) - apart(x, n * p) - apart(n - x, n * q)
        return exp(c) * sqrt(n / (2 * Math.PI * x * (n - x)))
    }

    // ------------------------------------------------------------------ parts of the gamma and beta functions

    /** The part of the gamma function of [a] up to [x], or [above] it. */
    fun gammaPart(a: Double, x: Double, above: Boolean): Double {
        if (x <= 0) return if (above) 1.0 else 0.0
        if (x.isInfinite()) return if (above) 0.0 else 1.0
        val front = poisson(a, x)
        if (x < a + 1) {
            var term = 1.0
            var sum = 1.0
            var n = 0
            while (term > sum * EPS) {
                if (++n > STEPS) throw NoValue()
                term *= x / (a + n)
                sum += term
            }
            return (front * sum).let { if (above) 1 - it else it }
        }
        var b = x + 1 - a
        var c = 1 / TINY
        var d = 1 / b
        var h = d
        var i = 1
        while (true) {
            if (i > STEPS) throw NoValue()
            val k = -i * (i - a)
            b += 2
            d = 1 / (k * d + b).let { if (abs(it) < TINY) TINY else it }
            c = (b + k / c).let { if (abs(it) < TINY) TINY else it }
            h *= d * c
            if (abs(d * c - 1) < EPS * 4) break
            i++
        }
        return (front * a * h).let { if (above) it else 1 - it }
    }

    /** The part of the beta function of [a] and [b] up to [x], where [y] is 1 - [x]. */
    fun betaPart(a: Double, b: Double, x: Double, y: Double): Double {
        if (x <= 0) return 0.0
        if (y <= 0) return 1.0
        if (x > (a + 1) / (a + b + 2)) return 1 - betaFraction(b, a, y, x)
        return betaFraction(a, b, x, y)
    }

    private fun betaFraction(a: Double, b: Double, x: Double, y: Double): Double {
        fun bounded(v: Double) = if (abs(v) < TINY) TINY else v
        var c = 1.0
        var d = 1 / bounded(1 - (a + b) * x / (a + 1))
        var h = d
        var m = 1
        while (true) {
            if (m > STEPS) throw NoValue()
            val even = m * (b - m) * x / ((a + 2 * m - 1) * (a + 2 * m))
            d = 1 / bounded(1 + even * d)
            c = bounded(1 + even / c)
            h *= d * c
            val odd = -(a + m) * (a + b + m) * x / ((a + 2 * m) * (a + 2 * m + 1))
            d = 1 / bounded(1 + odd * d)
            c = bounded(1 + odd / c)
            h *= d * c
            if (abs(d * c - 1) < EPS * 4) break
            m++
        }
        // x^a y^b / (a B(a, b)), by way of the chance of a out of a + b
        return binomial(a, a + b, x, y) * b / (a + b) * h
    }

    // ------------------------------------------------------------------ distributions; [above] is for the chance of more than x

    fun errorFunction(x: Double, above: Boolean): Double =
        if (x >= 0) gammaPart(0.5, x * x, above) else gammaPart(0.5, x * x, false).let { if (above) 1 + it else -it }

    fun normal(z: Double, above: Boolean): Double =
        if ((z >= 0) == above) gammaPart(0.5, z * z / 2, true) / 2 else 0.5 + gammaPart(0.5, z * z / 2, false) / 2

    fun normalDensity(z: Double) = exp(-z * z / 2) / sqrt(2 * Math.PI)

    fun chi(x: Double, df: Double, above: Boolean) = gammaPart(df / 2, x / 2, above)

    fun chiDensity(x: Double, df: Double): Double = when {
        x > 0 -> df / 2 / x * poisson(df / 2, x / 2)
        df > 2 -> 0.0
        df == 2.0 -> 0.5
        else -> throw NoValue()
    }

    fun student(t: Double, df: Double, above: Boolean): Double {
        val whole = df + t * t
        val short = betaPart(df / 2, 0.5, df / whole, t * t / whole) / 2
        return if ((t >= 0) == above) short else 0.5 + betaPart(0.5, df / 2, t * t / whole, df / whole) / 2
    }

    fun studentDensity(t: Double, df: Double): Double {
        val u = -stirling(df / 2) - apart(df / 2, (df + 1) / 2) + stirling((df + 1) / 2)
        return exp(u - (df + 1) / 2 * ln1p(t * t / df)) / sqrt(2 * Math.PI)
    }

    fun fisher(x: Double, a: Double, b: Double, above: Boolean): Double {
        val whole = a * x + b
        return if (above) betaPart(b / 2, a / 2, b / whole, a * x / whole) else betaPart(a / 2, b / 2, a * x / whole, b / whole)
    }

    fun fisherDensity(x: Double, a: Double, b: Double): Double = when {
        x > 0 -> {
            val whole = a * x + b
            a / (a + b) * b / 2 / x * binomial(a / 2, (a + b) / 2, a * x / whole, b / whole)
        }
        a > 2 -> 0.0
        a == 2.0 -> 1.0
        else -> throw NoValue()
    }

    /** The chance of up to [k] out of [n]. */
    fun binomialUpTo(k: Double, n: Double, p: Double): Double = if (k >= n) 1.0 else betaPart(n - k, k + 1, 1 - p, p)

    fun poissonUpTo(k: Double, m: Double): Double = gammaPart(k + 1, m, above = true)

    // ------------------------------------------------------------------ and back

    /** Where above 0 a [chance], which grows if [rising] and otherwise falls, is [p]. */
    private fun where(p: Double, rising: Boolean, chance: (Double) -> Double): Double {
        fun past(c: Double) = if (rising) c >= p else c <= p
        var low = 0.0
        var high = 1.0
        while (!past(chance(high))) {
            low = high
            high *= 4
            if (high.isInfinite()) throw Fail(NUM)
        }
        while (low == 0.0) {
            val x = high / 16
            if (x < TINY) return 0.0
            if (past(chance(x))) high = x else low = x
        }
        repeat(100) {
            val x = low + (high - low) / 2
            if (x == low || x == high) return high
            if (past(chance(x))) high = x else low = x
        }
        return high
    }

    /** Where a [chance] of more than something above 0, or of no more than it, is [p]; it looks at the smaller of both. */
    private fun quantile(p: Double, above: Boolean, chance: (Double, Boolean) -> Double): Double {
        if (p == (if (above) 1.0 else 0.0)) return 0.0
        if (p <= 0 || p >= 1) throw Fail(NUM)
        val other = p > 0.5
        val side = above != other
        return where(if (other) 1 - p else p, !side) { chance(it, side) }
    }

    fun normalInverse(p: Double): Double {
        if (p <= 0 || p >= 1) throw Fail(NUM)
        return bothSides(p, { gammaPart(0.5, it * it / 2, false) }) { normal(it, true) }
    }

    /** Where the chance of less is [p]. */
    fun studentInverse(p: Double, df: Double): Double {
        if (p <= 0 || p >= 1) throw Fail(NUM)
        return bothSides(p, { t -> (df + t * t).let { betaPart(0.5, df / 2, t * t / it, df / it) } }) { student(it, df, true) }
    }

    /** Where the chance of less is [p] when both sides of 0 are alike; near it by the chance of being [within], else by that of more. */
    private fun bothSides(p: Double, within: (Double) -> Double, more: (Double) -> Double): Double {
        val apart = abs(p - 0.5)
        if (apart == 0.0) return 0.0
        val x = if (apart < 0.25) where(2 * apart, true, within) else where(min(p, 1 - p), false, more)
        return if (p < 0.5) -x else x
    }

    fun chiInverse(p: Double, df: Double, above: Boolean) = quantile(p, above) { x, side -> chi(x, df, side) }

    fun fisherInverse(p: Double, a: Double, b: Double, above: Boolean) = quantile(p, above) { x, side -> fisher(x, a, b, side) }

    /** The least number of [n] for which the chance of up to it is not below [chance]. */
    fun binomialInverse(n: Double, p: Double, chance: Double): Double {
        var low = -1.0
        var high = n
        while (high - low > 1) {
            val k = floor((low + high) / 2)
            // Rounding is not to make a chance that is met miss.
            if (binomialUpTo(k, n, p) >= chance * (1 - 1e-14)) high = k else low = k
        }
        return high
    }

    // ------------------------------------------------------------------ tests

    private fun variance(x: List<Double>): Double = if (x.size < 2) throw Fail(DIV0) else FormulaStats.squares(x) / (x.size - 1)

    /** The chance that the mean of [x] is above what it is if that of all is [mean]. */
    fun zTest(x: List<Double>, mean: Double, deviation: Double?): Double {
        if (x.isEmpty()) throw Fail(NA)
        if (deviation != null && deviation <= 0) throw NoValue()
        val s = deviation ?: sqrt(variance(x))
        if (s == 0.0) throw Fail(DIV0)
        return normal((x.average() - mean) / (s / sqrt(x.size.toDouble())), true)
    }

    /** Whether two means are the same; [type] is 2 for equal deviations and 3 for others. */
    fun tTest(x: List<Double>, y: List<Double>, tails: Double, type: Double): Double {
        val a = variance(x)
        val b = variance(y)
        val n = x.size.toDouble()
        val m = y.size.toDouble()
        val apart = abs(x.average() - y.average())
        if (a == 0.0 && b == 0.0) throw Fail(DIV0)
        if (type == 2.0) return tails * student(apart / sqrt(((n - 1) * a + (m - 1) * b) / (n + m - 2) * (1 / n + 1 / m)), n + m - 2, true)
        val s = a / n + b / m
        return tails * student(apart / sqrt(s), s * s / ((a / n).pow(2) / (n - 1) + (b / m).pow(2) / (m - 1)), true)
    }

    fun pairedTest(differences: List<Double>, tails: Double): Double {
        val v = variance(differences)
        if (v == 0.0) throw Fail(DIV0)
        val n = differences.size.toDouble()
        return tails * student(abs(differences.average()) / sqrt(v / n), n - 1, true)
    }

    fun fTest(x: List<Double>, y: List<Double>): Double {
        val a = variance(x)
        val b = variance(y)
        if (a == 0.0 || b == 0.0) throw Fail(DIV0)
        return 2 * min(fisher(a / b, x.size - 1.0, y.size - 1.0, true), fisher(a / b, x.size - 1.0, y.size - 1.0, false))
    }

    /** Whether what was found is by chance what was expected, in a table of [rows] and [cols]. */
    fun chiTest(found: List<Double>, expected: List<Double>, rows: Int, cols: Int): Double {
        val df = if (rows == 1) cols - 1.0 else if (cols == 1) rows - 1.0 else (rows - 1.0) * (cols - 1)
        if (df == 0.0) throw Fail(NA)
        if (expected.any { it == 0.0 }) throw Fail(DIV0)
        if (expected.any { it < 0 }) throw NoValue()
        return chi(found.indices.sumOf { (found[it] - expected[it]).let { d -> d * d } / expected[it] }, df, true)
    }
}
