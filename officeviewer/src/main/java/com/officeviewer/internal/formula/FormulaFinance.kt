package com.officeviewer.internal.formula

import com.officeviewer.internal.formula.FormulaError.DIV0
import com.officeviewer.internal.formula.FormulaError.NUM
import java.math.BigDecimal
import java.math.RoundingMode
import kotlin.math.abs
import kotlin.math.expm1
import kotlin.math.floor
import kotlin.math.ln
import kotlin.math.ln1p
import kotlin.math.max
import kotlin.math.pow

/** Excel's functions of money. What is paid out is below zero, and what is received above. */
internal object FormulaFinance {

    /** What one unit paid in each of [periods] comes to by the end; [early] when paid as each begins. */
    private fun annuity(rate: Double, periods: Double, early: Boolean): Double {
        val each = if (rate == 0.0) periods else if (rate > -1) expm1(periods * ln1p(rate)) / rate else ((1 + rate).pow(periods) - 1) / rate
        return if (early) each * (1 + rate) else each
    }

    fun pmt(rate: Double, periods: Double, pv: Double, fv: Double, early: Boolean): Double {
        val each = annuity(rate, periods, early)
        return if (each == 0.0) throw Fail(NUM) else -(pv * (1 + rate).pow(periods) + fv) / each
    }

    fun pv(rate: Double, periods: Double, pmt: Double, fv: Double, early: Boolean) =
        -(fv + pmt * annuity(rate, periods, early)) / (1 + rate).pow(periods)

    fun fv(rate: Double, periods: Double, pmt: Double, pv: Double, early: Boolean) =
        -(pv * (1 + rate).pow(periods) + pmt * annuity(rate, periods, early))

    fun nper(rate: Double, pmt: Double, pv: Double, fv: Double, early: Boolean): Double {
        if (rate == 0.0) return if (pmt == 0.0) throw Fail(NUM) else -(pv + fv) / pmt
        if (rate <= -1) throw Fail(NUM)
        val paid = if (early) pmt * (1 + rate) else pmt
        val growth = (paid - fv * rate) / (paid + pv * rate)
        return if (growth > 0 && growth < Double.POSITIVE_INFINITY) ln(growth) / ln1p(rate) else throw Fail(NUM)
    }

    fun rate(periods: Double, pmt: Double, pv: Double, fv: Double, early: Boolean, guess: Double): Double {
        if (periods <= 0) throw Fail(NUM)
        return solve(guess) { r -> pv(r, periods, pmt, fv, early) - pv }
    }

    /** The interest in the payment of [period], from 1 on. */
    fun ipmt(rate: Double, period: Double, periods: Double, pv: Double, fv: Double, early: Boolean): Double {
        if (period < 1 || period >= periods + 1) throw Fail(NUM)
        if (early && period == 1.0) return 0.0
        val owed = fv(rate, period - 1, pmt(rate, periods, pv, fv, early), pv, early)
        return owed * rate / (if (early) 1 + rate else 1.0)
    }

    fun ppmt(rate: Double, period: Double, periods: Double, pv: Double, fv: Double, early: Boolean) =
        pmt(rate, periods, pv, fv, early) - ipmt(rate, period, periods, pv, fv, early)

    /** The interest, or else the principal, paid from period [first] to [last]. */
    fun cumulative(rate: Double, periods: Double, pv: Double, first: Double, last: Double, type: Double, interest: Boolean): Double {
        if (rate <= 0 || periods <= 0 || pv <= 0 || first < 1 || last < first || last > periods || (type != 0.0 && type != 1.0)) throw Fail(NUM)
        if (last - first > 100_000) throw NoValue()
        var sum = 0.0
        for (k in first.toInt()..last.toInt()) sum += ipmt(rate, k.toDouble(), periods, pv, 0.0, type == 1.0)
        return if (interest) sum else pmt(rate, periods, pv, 0.0, type == 1.0) * (last - first + 1) - sum
    }

    /** Value now of [flows] at the end of each period. */
    fun npv(rate: Double, flows: List<Double>): Double {
        if (rate == -1.0) throw Fail(DIV0)
        var sum = 0.0
        for (i in flows.indices) sum += flows[i] / (1 + rate).pow(i + 1)
        return sum
    }

    fun irr(flows: List<Double>, guess: Double): Double {
        if (flows.none { it > 0 } || flows.none { it < 0 }) throw Fail(NUM)
        // The first flow is now.
        return solve(guess) { r -> flows.foldRight(0.0) { x, later -> later / (1 + r) + x } }
    }

    fun mirr(flows: List<Double>, finance: Double, reinvest: Double): Double {
        if (flows.none { it > 0 } || flows.none { it < 0 }) throw Fail(DIV0)
        val spent = npv(finance, flows.map { it.coerceAtMost(0.0) }) * (1 + finance)
        val earned = npv(reinvest, flows.map { it.coerceAtLeast(0.0) }) * (1 + reinvest).pow(flows.size)
        return (-earned / spent).pow(1.0 / (flows.size - 1)) - 1
    }

    /** Value on the first of [dates] of [flows], each on its own date. */
    fun xnpv(rate: Double, flows: List<Double>, dates: List<Double>): Double {
        checkDates(flows, dates)
        // Which of the two Excel does with a rate of zero is not documented.
        if (rate == 0.0) throw NoValue()
        if (rate < 0) throw Fail(NUM)
        return dated(rate, flows, dates)
    }

    fun xirr(flows: List<Double>, dates: List<Double>, guess: Double): Double {
        checkDates(flows, dates)
        if (flows.none { it > 0 } || flows.none { it < 0 }) throw Fail(NUM)
        // Excel then gives a number that is no rate at all.
        if (flows[0] == 0.0) throw NoValue()
        return solve(guess) { r -> dated(r, flows, dates) }
    }

    private fun checkDates(flows: List<Double>, dates: List<Double>) {
        if (flows.isEmpty() || flows.size != dates.size || dates.any { it < 0 || it < dates[0] }) throw Fail(NUM)
    }

    private fun dated(rate: Double, flows: List<Double>, dates: List<Double>): Double {
        var sum = 0.0
        for (i in flows.indices) sum += flows[i] / (1 + rate).pow((dates[i] - dates[0]) / 365)
        return sum
    }

    fun syd(cost: Double, salvage: Double, life: Double, period: Double): Double {
        if (salvage < 0 || life <= 0 || period < 1 || period > life) throw Fail(NUM)
        return (cost - salvage) * (life - period + 1) * 2 / (life * (life + 1))
    }

    /** Fixed declining balance; the first year has [months] months. */
    fun db(cost: Double, salvage: Double, life: Double, period: Double, months: Double): Double {
        if (cost < 0 || salvage < 0 || life <= 0 || period < 1 || months < 1 || months > 12) throw Fail(NUM)
        if (period > (if (months < 12) life + 1 else life)) throw Fail(NUM)
        if (cost == 0.0) return 0.0
        if (salvage > cost || period > 100_000) throw NoValue()
        val rate = BigDecimal(1 - (salvage / cost).pow(1 / life)).setScale(3, RoundingMode.HALF_UP).toDouble()
        val first = cost * rate * months / 12
        if (period < 2) return first
        val left = (cost - first) * (1 - rate).pow(floor(period) - 2)
        return left * rate * (if (period > life) (12 - months) / 12 else 1.0)
    }

    /** Declining balance, [factor] times as fast as in a straight line. */
    fun ddb(cost: Double, salvage: Double, life: Double, period: Double, factor: Double): Double {
        if (cost < 0 || salvage < 0 || life <= 0 || period <= 0 || period > life || factor <= 0) throw Fail(NUM)
        val keep = max(0.0, 1 - factor / life)
        val before = if (period <= 1) cost else cost * keep.pow(period - 1)
        return max(0.0, before - max(before * keep, salvage))
    }

    /** Declining balance from [start] to [end], going over to a straight line once that is faster, unless [keepOn]. */
    fun vdb(cost: Double, salvage: Double, life: Double, start: Double, end: Double, factor: Double, keepOn: Boolean): Double {
        if (cost < 0 || salvage < 0 || life <= 0 || start < 0 || end < start || end > life || factor <= 0) throw Fail(NUM)
        // Programs differ on what comes before a start within a period.
        if (salvage > cost || start != floor(start) || end > 100_000) throw NoValue()
        var left = cost
        var straight: Double? = null
        var sum = 0.0
        var period = 0.0
        while (period < end) {
            val declining = max(0.0, minOf(left * factor / life, left - salvage))
            if (straight == null && !keepOn) straight = ((left - salvage) / (life - period)).takeIf { it > declining }
            val taken = straight ?: declining
            if (period >= start) sum += taken * minOf(1.0, end - period)
            left -= taken
            period++
        }
        return sum
    }

    /** ACCRINT: the interest that a bond bought between payments has run up since its [issue]. */
    fun accrued(dates: FormulaDates, issue: Double, first: Double, settlement: Double, rate: Double, par: Double, times: Double, basis: Double, fromIssue: Boolean): Double {
        if (rate <= 0 || par <= 0 || issue >= settlement || times !in setOf(1.0, 2.0, 4.0) || basis !in setOf(0.0, 1.0, 2.0, 3.0, 4.0)) throw Fail(NUM)
        val months = 12 / times
        // How Excel counts on from the first payment, or over several periods without the issue, is not documented.
        if (settlement > first || !fromIssue && dates.monthsBefore(first, months) > issue) throw NoValue()
        var periods = 0.0
        var n = 0
        do {
            val end = dates.monthsBefore(first, n * months)
            val start = dates.monthsBefore(first, ++n * months)
            if (start < settlement) {
                val whole = when (basis) {
                    1.0 -> end - start
                    3.0 -> 365 / times
                    else -> 360 / times
                }
                periods += if (issue <= start && end <= settlement) 1.0 else dates.days(maxOf(start, issue), minOf(end, settlement), basis) / whole
            }
        } while (start > issue)
        return par * rate / times * periods
    }

    /**
     * A bond with [times] payments a year of [rate] on 100, seen from the day [settlement]; [basis] is how days count.
     * What is owed at the end is not part of it.
     */
    class Bond(dates: FormulaDates, settlement: Double, maturity: Double, rate: Double, private val times: Double, basis: Double) {
        private val coupon = 100 * rate / times

        /** How many payments are left. */
        private val left: Int

        /** The days of the period between payments that it is in, and how many of them are over and to go. */
        private val whole: Double
        private val gone: Double
        private val toGo: Double

        init {
            if (settlement >= maturity || rate < 0 || times !in setOf(1.0, 2.0, 4.0) || basis !in setOf(0.0, 1.0, 2.0, 3.0, 4.0)) throw Fail(NUM)
            val months = 12 / times
            // Payments go back from the last one; the next is [n] payments before the end.
            var n = 1
            while (dates.monthsBefore(maturity, n * months) > settlement) n++
            val before = dates.monthsBefore(maturity, n * months)
            val next = dates.monthsBefore(maturity, (n - 1) * months)
            left = n
            whole = when (basis) {
                1.0 -> next - before
                3.0 -> 365 / times
                else -> 360 / times
            }
            gone = dates.days(before, settlement, basis)
            toGo = if (basis == 0.0 || basis == 4.0) whole - gone else next - settlement
        }

        private val accrued = coupon * gone / whole

        /** What to pay for it, for a yield of [yld]. */
        fun price(yld: Double, redemption: Double): Double {
            if (yld < 0 || redemption <= 0) throw Fail(NUM)
            return priceFor(yld / times, redemption)
        }

        private fun priceFor(growth: Double, redemption: Double): Double {
            if (left == 1) return (redemption + coupon) / (1 + toGo / whole * growth) - accrued
            val coupons = (0 until left).sumOf { coupon / (1 + growth).pow(it + toGo / whole) }
            return redemption / (1 + growth).pow(left - 1 + toGo / whole) + coupons - accrued
        }

        /** The yield for which [price] is what to pay. */
        fun yieldFor(price: Double, redemption: Double): Double {
            if (price <= 0 || redemption <= 0) throw Fail(NUM)
            // By months of 30 days there may be no day left before the end; what Excel makes of that is not known.
            if (left == 1 && toGo <= 0) throw NoValue()
            if (left == 1) return ((redemption + coupon) / (price + accrued) - 1) * whole / toGo * times
            return solve(coupon / 100) { growth -> priceFor(growth, redemption) - price } * times
        }

        /** In how many years its payments come on average, each counted by its value now (Macaulay). */
        fun duration(yld: Double): Double {
            if (yld < 0) throw Fail(NUM)
            var value = 0.0
            var weighted = 0.0
            for (k in 0 until left) {
                val time = k + toGo / whole
                val now = (if (k == left - 1) coupon + 100 else coupon) / (1 + yld / times).pow(time)
                value += now
                weighted += now * time
            }
            return weighted / value / times
        }

        fun modifiedDuration(yld: Double) = duration(yld) / (1 + yld / times)
    }

    /** The discount rate of what costs [price] and brings [redemption]. */
    fun disc(dates: FormulaDates, settlement: Double, maturity: Double, price: Double, redemption: Double, basis: Double): Double {
        if (price <= 0 || redemption <= 0 || settlement >= maturity) throw Fail(NUM)
        return (1 - price / redemption) / dates.years(settlement, maturity, basis)
    }

    /** The days that a Treasury bill, of a year at most, still runs. */
    private fun billDays(dates: FormulaDates, settlement: Double, maturity: Double): Double {
        if (settlement > maturity || maturity > dates.monthsAfter(settlement, 12.0)) throw Fail(NUM)
        return maturity - settlement
    }

    fun billPrice(dates: FormulaDates, settlement: Double, maturity: Double, discount: Double): Double {
        val days = billDays(dates, settlement, maturity)
        if (discount <= 0) throw Fail(NUM)
        return 100 * (1 - discount * days / 360)
    }

    fun billYield(dates: FormulaDates, settlement: Double, maturity: Double, price: Double): Double {
        val days = billDays(dates, settlement, maturity)
        if (price <= 0 || days == 0.0) throw Fail(NUM)
        return (100 - price) / price * 360 / days
    }

    fun effect(rate: Double, times: Double): Double = if (rate <= 0 || times < 1) throw Fail(NUM) else (1 + rate / times).pow(times) - 1

    fun nominal(rate: Double, times: Double): Double = if (rate <= 0 || times < 1) throw Fail(NUM) else ((1 + rate).pow(1 / times) - 1) * times

    /** The rate above -1 at which [f] is zero, by Newton's method from [guess]; #NUM! when that leads nowhere. */
    private inline fun solve(guess: Double, f: (Double) -> Double): Double {
        if (guess <= -1) throw Fail(NUM)
        var r = guess
        repeat(200) {
            val h = 1e-6 * minOf(1.0, 1 + r)
            val y = f(r)
            val step = y / ((f(r + h) - f(r - h)) / (2 * h))
            if (y == 0.0 || abs(step) < 1e-13 * (1 + abs(r))) return if (abs(r) < 1e-12) 0.0 else r
            if (step.isNaN() || step.isInfinite()) throw Fail(NUM)
            // Half the way to -1, if the step is to go beyond.
            r = if (r - step > -1) r - step else (r - 1) / 2
            if (r > 1e10) throw Fail(NUM)
        }
        // Rounding may keep it from settling altogether; Excel is content with less.
        val h = 1e-6 * minOf(1.0, 1 + r)
        return if (abs(f(r) / ((f(r + h) - f(r - h)) / (2 * h))) < 1e-9) r else throw Fail(NUM)
    }
}
