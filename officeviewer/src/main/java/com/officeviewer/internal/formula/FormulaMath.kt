package com.officeviewer.internal.formula

import com.officeviewer.internal.formula.FormulaError.NUM
import com.officeviewer.internal.formula.FormulaError.VALUE
import java.math.BigDecimal
import java.math.BigInteger
import kotlin.math.abs
import kotlin.math.min
import kotlin.math.pow
import kotlin.math.truncate

/** Counting, numerals, numbers of other bases, bits and matrices, for functions such as COMBIN, ROMAN, HEX2DEC and MMULT. */
internal object FormulaMath {
    /** Whole numbers from here on are not told apart. */
    private const val EXACT = 9007199254740992.0
    private const val BITS = 281474976710655.0

    // ------------------------------------------------------------------ counting

    /** In how many ways [k] of [n] things can be chosen. */
    fun combinations(n: Double, k: Double): Double {
        if (k < 0 || n < k) throw Fail(NUM)
        val most = min(k, n - k)
        val all = BigDecimal(n).toBigInteger()
        var out = BigInteger.ONE
        var i = 1L
        while (i <= most) {
            out = out * (all - BigInteger.valueOf(i - 1)) / BigInteger.valueOf(i)
            // It only grows from here on.
            if (out.bitLength() > 1024) throw Fail(NUM)
            i++
        }
        return out.toDouble()
    }

    /** The same when their order matters. */
    fun permutations(n: Double, k: Double): Double {
        if (n < 0 || k < 0 || n < k) throw Fail(NUM)
        // Microsoft says that there are none of no things, which mathematics does not.
        if (n == 0.0) throw NoValue()
        var out = 1.0
        var i = 0.0
        while (i < k) {
            out *= n - i
            if (out.isInfinite()) throw Fail(NUM)
            i++
        }
        return out
    }

    fun multinomial(x: List<Double>): Double {
        if (x.any { it < 0 }) throw Fail(NUM)
        var sum = 0.0
        return x.fold(1.0) { out, n ->
            sum += n
            out * combinations(sum, n)
        }
    }

    fun divisor(x: List<Double>): Double = counted(x).fold(0.0, ::divisor)

    private fun divisor(a: Double, b: Double): Double {
        var p = a
        var q = b
        while (q != 0.0) p = q.also { q = p % q }
        return p
    }

    fun multiple(x: List<Double>): Double {
        if (0.0 in counted(x)) return 0.0
        return x.fold(1.0) { a, b -> (a / divisor(a, b) * b).also { if (it >= EXACT) throw Fail(NUM) } }
    }

    private fun counted(x: List<Double>) = x.also { all -> if (all.any { it < 0 || it >= EXACT }) throw Fail(NUM) }

    // ------------------------------------------------------------------ numerals

    private const val ROMAN = "MDCLXVI"
    private val WORTH = intArrayOf(1000, 500, 100, 50, 10, 5, 1)

    /** [n] as a Roman numeral. In a higher [form] smaller signs may stand before greater ones: 499 is CDXCIX, and ID in form 4. */
    fun roman(n: Int, form: Int): String {
        if (n !in 0..3999 || form !in 0..4) throw Fail(VALUE)
        var left = n
        return buildString {
            for (i in 0..6 step 2) {
                val digit = left / WORTH[i]
                if (digit % 5 == 4) {
                    val after = if (digit == 4) i - 1 else i - 2
                    var before = i
                    while (before < i + form && before < 6 && WORTH[after] - WORTH[before + 1] <= left) before++
                    append(ROMAN[before]).append(ROMAN[after])
                    left += WORTH[before] - WORTH[after]
                } else {
                    if (digit > 4) append(ROMAN[i - 1])
                    repeat(digit % 5) { append(ROMAN[i]) }
                    left %= WORTH[i]
                }
            }
        }
    }

    /** The numerals below 1000 in all forms, and what they stand for. */
    private val NUMERALS by lazy { HashMap<String, Int>().apply { for (form in 0..4) for (n in 0..999) put(roman(n, form), n) } }

    /** The number that a Roman numeral of any form stands for. */
    fun arabic(text: String): Double {
        val t = text.trim(' ').uppercase()
        val numeral = t.removePrefix("-")
        if ((numeral.isEmpty() && t.isNotEmpty()) || numeral.length > 255 || numeral.any { it !in ROMAN }) throw Fail(VALUE)
        val rest = numeral.trimStart('M')
        // Of others, such as IIX, Excel takes some, and which is not documented.
        val n = (numeral.length - rest.length) * 1000.0 + (NUMERALS[rest] ?: throw NoValue())
        return if (t.startsWith('-')) -n else n
    }

    // ------------------------------------------------------------------ other bases

    fun toBase(n: Double, base: Double, length: Double): String {
        if (n < 0 || n >= EXACT || base < 2 || base > 36 || length < 0 || length > 255) throw Fail(NUM)
        return n.toLong().toString(base.toInt()).uppercase().padStart(length.toInt(), '0')
    }

    fun fromBase(text: String, base: Double): Double {
        if (base < 2 || base > 36) throw Fail(NUM)
        // What Excel makes of these is not documented.
        if (text.isEmpty() || text.length > 255 || ' ' in text) throw NoValue()
        return text.fold(0.0) { n, c -> n * base + digit(c, base.toInt()) }
    }

    private fun digit(c: Char, base: Int): Int = (if (c.code < 128) Character.digit(c, base) else -1).also { if (it < 0) throw Fail(NUM) }

    /** The bases of BIN2DEC and the like, by how their names begin and end. Their numbers have up to 10 digits, of [bits] bits in all. */
    private enum class Base(val radix: Int, val bits: Int) { BIN(2, 10), OCT(8, 30), HEX(16, 40) }

    /** Works out [name], such as HEX2BIN. Negative numbers are written as their two's complement. */
    fun convertBase(name: String, x: Any?, places: Double?): Any {
        if (x is Boolean) throw Fail(VALUE)
        val from = Base.entries.firstOrNull { name.startsWith(it.name) }
        val to = Base.entries.firstOrNull { name.endsWith(it.name) }
        val n = if (from == null) truncate(Values.number(x)) else {
            val text = if (x == null) "0" else Values.text(x)
            if (text.isEmpty()) throw NoValue()
            if (text.length > 10) throw Fail(NUM)
            val digits = text.fold(0L) { n, c -> n * from.radix + digit(c, from.radix) }
            (if (digits shr (from.bits - 1) == 0L) digits else digits - (1L shl from.bits)).toDouble()
        }
        if (to == null) return n
        val half = 1L shl (to.bits - 1)
        if (n < -half || n >= half) throw Fail(NUM)
        val length = places?.let { truncate(it) }
        val possible = length == null || (length >= 1 && length <= 10)
        // A negative number has 10 digits whatever is asked for, if that is possible at all; otherwise Microsoft does not say.
        if (n < 0) return if (possible) (n.toLong() + 2 * half).toString(to.radix).uppercase() else throw NoValue()
        val text = n.toLong().toString(to.radix).uppercase()
        if (length == null) return text
        if (!possible || text.length > length) throw Fail(NUM)
        return text.padStart(length.toInt(), '0')
    }

    // ------------------------------------------------------------------ bits

    fun bits(name: String, a: Double, b: Double): Double {
        val shifts = name.endsWith("SHIFT")
        if (a !in 0.0..BITS || a != truncate(a) || b != truncate(b)) throw Fail(NUM)
        if (if (shifts) abs(b) > 53 else b !in 0.0..BITS) throw Fail(NUM)
        val x = a.toLong()
        return when (name) {
            "BITAND" -> (x and b.toLong()).toDouble()
            "BITOR" -> (x or b.toLong()).toDouble()
            "BITXOR" -> (x xor b.toLong()).toDouble()
            else -> {
                val left = if (name == "BITLSHIFT") b.toInt() else -b.toInt()
                if (left <= 0) (x shr -left).toDouble()
                // Whether what is too large for the other functions of bits is an error is not documented.
                else (a * 2.0.pow(left)).also { if (it > BITS) throw NoValue() }
            }
        }
    }

    // ------------------------------------------------------------------ matrices

    private const val MOST_ROWS = 200

    /** The numbers of [g] row by row; blank cells and texts are none. */
    fun matrix(g: Grid): Array<DoubleArray> {
        if (g.usedRows < g.rows || g.usedCols < g.cols) throw Fail(VALUE)
        if (g.rows.toLong() * g.cols > FormulaArrays.MAX_CELLS) throw NoValue()
        return Array(g.rows) { r -> DoubleArray(g.cols) { c -> g.get(r, c).let { it as? Double ?: throw Fail(it as? FormulaError ?: VALUE) } } }
    }

    fun grid(m: Array<DoubleArray>): Grid = FormulaArrays.build(m.size, m[0].size) { r, c -> m[r][c] }

    fun product(a: Array<DoubleArray>, b: Array<DoubleArray>): Array<DoubleArray> {
        if (a[0].size != b.size) throw Fail(VALUE)
        if (a.size.toLong() * b.size * b[0].size > 20_000_000) throw NoValue()
        return Array(a.size) { r -> DoubleArray(b[0].size) { c -> b.indices.sumOf { a[r][it] * b[it][c] } } }
    }

    /**
     * Makes all below the diagonal of [m] zero, doing the same to the rows of [beside]; gives the determinant,
     * which is 0 when that cannot be done.
     */
    private fun eliminate(m: Array<DoubleArray>, beside: Array<DoubleArray>?): Double {
        val size = m.size
        if (m.any { it.size != size }) throw Fail(VALUE)
        if (size > MOST_ROWS) throw NoValue()
        val greatest = m.maxOf { row -> row.maxOf { abs(it) } }
        var determinant = 1.0
        for (k in 0 until size) {
            val pivot = (k until size).maxByOrNull { abs(m[it][k]) }!!
            if (m[pivot][k] == 0.0) return 0.0
            // It is zero but for rounding, and what Excel makes of that depends on how it got there.
            if (abs(m[pivot][k]) < greatest * 1e-14) throw NoValue()
            if (pivot != k) {
                m[k] = m[pivot].also { m[pivot] = m[k] }
                if (beside != null) beside[k] = beside[pivot].also { beside[pivot] = beside[k] }
                determinant = -determinant
            }
            determinant *= m[k][k]
            for (r in k + 1 until size) {
                val times = m[r][k] / m[k][k]
                if (times == 0.0) continue
                for (c in k until size) m[r][c] -= times * m[k][c]
                if (beside != null) for (c in 0 until size) beside[r][c] -= times * beside[k][c]
            }
        }
        return determinant
    }

    fun determinant(m: Array<DoubleArray>): Double = eliminate(m, null)

    fun inverse(m: Array<DoubleArray>): Array<DoubleArray> {
        val out = unit(m.size)
        if (eliminate(m, out) == 0.0) throw Fail(NUM)
        for (k in m.indices.reversed()) for (c in m.indices) {
            var x = out[k][c]
            for (i in k + 1 until m.size) x -= m[k][i] * out[i][c]
            out[k][c] = x / m[k][k]
        }
        return out
    }

    fun unit(size: Int): Array<DoubleArray> = Array(size) { r -> DoubleArray(size) { c -> if (r == c) 1.0 else 0.0 } }
}
