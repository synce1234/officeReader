package com.officeviewer.internal

import kotlin.math.abs
import kotlin.math.floor
import kotlin.math.pow

/**
 * A small Excel formula evaluator for conditional formatting: numbers, text, TRUE/FALSE, references
 * to cells of the same sheet, operators and a handful of common functions. A formula using anything
 * else (another sheet, a defined name, an unknown function) fails to [parse], and its rule is skipped.
 *
 * Values are Double, String, Boolean, null for a blank cell, or [CfError].
 */
internal class CfFormula private constructor(private val root: Node) {

    /** Where a formula is evaluated: relative references move by [rowShift] rows and [colShift] columns. */
    class Context(
        val rowShift: Int,
        val colShift: Int,
        val row: Int,
        val col: Int,
        val today: Double,
        val value: (Int, Int) -> Any?,
    )

    /** The formula's value at [ctx]; a reference to more than one cell is an error. */
    fun eval(ctx: Context): Any? = scalar(root.eval(ctx))

    /** Whether the formula is a constant, so its value is the same in every cell. */
    val constant: Boolean get() = !root.usesCells

    class Unsupported(msg: String) : Exception(msg)

    object CfError {
        override fun toString() = "#VALUE!"
    }

    private class Area(val r0: Int, val c0: Int, val r1: Int, val c1: Int)

    private abstract class Node {
        abstract fun eval(ctx: Context): Any?
        open val usesCells: Boolean get() = false
    }

    private class Lit(val v: Any?) : Node() {
        override fun eval(ctx: Context) = v
    }

    private class Ref(val row: Int, val col: Int, val rowAbs: Boolean, val colAbs: Boolean) : Node() {
        fun at(ctx: Context): Pair<Int, Int> =
            (if (rowAbs) row else row + ctx.rowShift) to (if (colAbs) col else col + ctx.colShift)

        override fun eval(ctx: Context): Any? {
            val (r, c) = at(ctx)
            if (r < 0 || c < 0) return CfError
            return ctx.value(r, c)
        }

        override val usesCells get() = true
    }

    private class Range(val a: Ref, val b: Ref) : Node() {
        override fun eval(ctx: Context): Any {
            val (r0, c0) = a.at(ctx)
            val (r1, c1) = b.at(ctx)
            if (minOf(r0, r1) < 0 || minOf(c0, c1) < 0) return CfError
            return Area(minOf(r0, r1), minOf(c0, c1), maxOf(r0, r1), maxOf(c0, c1))
        }

        override val usesCells get() = true
    }

    private class Unary(val op: Char, val x: Node) : Node() {
        override fun eval(ctx: Context): Any {
            val v = num(scalar(x.eval(ctx))) ?: return CfError
            return when (op) {
                '-' -> -v
                '%' -> v / 100
                else -> v
            }
        }

        override val usesCells get() = x.usesCells
    }

    private class Binary(val op: String, val a: Node, val b: Node) : Node() {
        override fun eval(ctx: Context): Any {
            val x = scalar(a.eval(ctx))
            val y = scalar(b.eval(ctx))
            if (x === CfError) return x
            if (y === CfError) return y
            when (op) {
                "&" -> return str(x) + str(y)
                "=", "<>", "<", ">", "<=", ">=" -> {
                    val c = compare(x, y)
                    return when (op) {
                        "=" -> c == 0
                        "<>" -> c != 0
                        "<" -> c < 0
                        ">" -> c > 0
                        "<=" -> c <= 0
                        else -> c >= 0
                    }
                }
            }
            val p = num(x) ?: return CfError
            val q = num(y) ?: return CfError
            return when (op) {
                "+" -> p + q
                "-" -> p - q
                "*" -> p * q
                "/" -> if (q == 0.0) CfError else p / q
                else -> p.pow(q).takeIf { !it.isNaN() } ?: CfError
            }
        }

        override val usesCells get() = a.usesCells || b.usesCells
    }

    private class Call(val name: String, val args: List<Node>) : Node() {
        override fun eval(ctx: Context): Any? = call(name, args, ctx)
        override val usesCells get() = name in CELL_FUNCTIONS || args.any { it.usesCells }
    }

    companion object {
        /** Functions whose value depends on the cell, not only on their arguments. */
        private val CELL_FUNCTIONS = setOf("ROW", "COLUMN", "TODAY")

        /** The functions understood, each with its fewest arguments. */
        private val FUNCTIONS = mapOf(
            "AND" to 1, "OR" to 1, "NOT" to 1, "IF" to 2, "MOD" to 2, "ROW" to 0, "COLUMN" to 0,
            "ISBLANK" to 1, "ISNUMBER" to 1, "ISTEXT" to 1, "ISERROR" to 1, "ISEVEN" to 1, "ISODD" to 1,
            "LEN" to 1, "TRIM" to 1, "LOWER" to 1, "UPPER" to 1, "LEFT" to 1, "RIGHT" to 1, "ABS" to 1,
            "ROUND" to 1, "INT" to 1, "SUM" to 1, "AVERAGE" to 1, "MIN" to 1, "MAX" to 1, "COUNT" to 1,
            "COUNTA" to 1, "COUNTBLANK" to 1, "COUNTIF" to 2, "SEARCH" to 2, "FIND" to 2, "TODAY" to 0,
            "WEEKDAY" to 1, "EXACT" to 2, "TRUE" to 0, "FALSE" to 0,
        )

        /** Parses [formula] (with or without a leading '='); throws [Unsupported] for what it cannot evaluate. */
        fun parse(formula: String): CfFormula {
            val p = Parser(formula.trim().removePrefix("="))
            val n = p.comparison()
            if (!p.done()) throw Unsupported("unexpected '${p.rest()}'")
            return CfFormula(n)
        }

        private fun scalar(v: Any?): Any? = if (v is Area) CfError else v

        fun num(v: Any?): Double? = when (v) {
            null -> 0.0
            is Double -> v
            is Boolean -> if (v) 1.0 else 0.0
            is String -> v.trim().toDoubleOrNull()
            else -> null
        }

        fun str(v: Any?): String = when (v) {
            null -> ""
            is Boolean -> if (v) "TRUE" else "FALSE"
            is Double -> if (v == floor(v) && abs(v) < 1e15) v.toLong().toString() else v.toString()
            else -> v.toString()
        }

        /** True for TRUE and non-zero numbers; text and errors are false. */
        fun truthy(v: Any?): Boolean = when (v) {
            is Boolean -> v
            is Double -> v != 0.0
            else -> false
        }

        /**
         * Excel's ordering: numbers before text before TRUE/FALSE, text without case. A blank
         * compares as 0 with a number, "" with text and FALSE with a logical value.
         */
        fun compare(x: Any?, y: Any?): Int {
            val a = x ?: when (y) {
                is String -> ""
                is Boolean -> false
                else -> 0.0
            }
            val b = y ?: when (a) {
                is String -> ""
                is Boolean -> false
                else -> 0.0
            }
            fun rank(v: Any?) = when (v) {
                is Double -> 0
                is String -> 1
                else -> 2
            }
            val ra = rank(a)
            val rb = rank(b)
            if (ra != rb) return ra.compareTo(rb)
            return when (a) {
                is Double -> a.compareTo(b as Double)
                is String -> a.lowercase().compareTo((b as String).lowercase())
                else -> (a as Boolean).compareTo(b as Boolean)
            }
        }

        private fun values(args: List<Node>, ctx: Context, each: (Any?) -> Unit) {
            for (a in args) {
                when (val v = a.eval(ctx)) {
                    is Area -> for (r in v.r0..v.r1) for (c in v.c0..v.c1) each(ctx.value(r, c))
                    else -> each(v)
                }
            }
        }

        private fun numbers(args: List<Node>, ctx: Context): List<Double>? {
            val out = ArrayList<Double>()
            var bad = false
            for (a in args) {
                when (val v = a.eval(ctx)) {
                    // In a range only numbers count; given directly, other values are converted.
                    is Area -> for (r in v.r0..v.r1) for (c in v.c0..v.c1) {
                        when (val x = ctx.value(r, c)) {
                            is Double -> out.add(x)
                            CfError -> bad = true
                        }
                    }
                    else -> num(v)?.let { out.add(it) } ?: run { bad = true }
                }
            }
            return if (bad) null else out
        }

        /** COUNTIF's test of [v] against [criteria]: a value, or text such as ">5", "<>x" or "a*". */
        private fun matches(v: Any?, criteria: Any?): Boolean {
            val c = criteria ?: return v == null
            if (c !is String) return v != null && v !is String && compare(v, c) == 0
            val op = listOf("<=", ">=", "<>", "<", ">", "=").firstOrNull { c.startsWith(it) }
            val rest = if (op == null) c else c.substring(op.length)
            val target: Any = rest.toDoubleOrNull() ?: rest
            if (op == null && target is String) {
                if (v !is String) return false
                val re = target.lowercase().map { ch ->
                    when (ch) {
                        '*' -> ".*"
                        '?' -> "."
                        else -> Regex.escape(ch.toString())
                    }
                }.joinToString("")
                return Regex(re).matches(v.lowercase())
            }
            if (v == null && op != "<>") return false
            if (target is Double && v !is Double) return op == "<>"
            if (target is String && v !is String) return op == "<>"
            val cmp = compare(v, target)
            return when (op ?: "=") {
                "=" -> cmp == 0
                "<>" -> cmp != 0
                "<" -> cmp < 0
                ">" -> cmp > 0
                "<=" -> cmp <= 0
                else -> cmp >= 0
            }
        }

        private fun call(name: String, args: List<Node>, ctx: Context): Any? {
            fun arg(i: Int): Any? = scalar(args[i].eval(ctx))
            fun n(i: Int): Double? = num(arg(i))
            fun s(i: Int): String = str(arg(i))
            return when (name) {
                "TRUE" -> true
                "FALSE" -> false
                "AND", "OR" -> {
                    var any = false
                    var all = true
                    var bad = false
                    values(args, ctx) { v ->
                        when (v) {
                            CfError -> bad = true
                            null, is String -> Unit
                            else -> truthy(v).let { any = any || it; all = all && it }
                        }
                    }
                    if (bad) CfError else if (name == "AND") all else any
                }
                "NOT" -> when (val v = arg(0)) {
                    CfError -> v
                    else -> !truthy(v)
                }
                "IF" -> {
                    val c = arg(0)
                    when {
                        c === CfError -> c
                        truthy(c) -> arg(1)
                        args.size > 2 -> arg(2)
                        else -> false
                    }
                }
                "MOD" -> {
                    val a = n(0) ?: return CfError
                    val b = n(1) ?: return CfError
                    if (b == 0.0) CfError else a - b * floor(a / b)
                }
                "ROW" -> if (args.isEmpty()) ctx.row + 1.0 else (args[0] as? Ref)?.at(ctx)?.first?.plus(1.0) ?: CfError
                "COLUMN" -> if (args.isEmpty()) ctx.col + 1.0 else (args[0] as? Ref)?.at(ctx)?.second?.plus(1.0) ?: CfError
                "ISBLANK" -> arg(0) == null
                "ISNUMBER" -> arg(0) is Double
                "ISTEXT" -> arg(0) is String
                "ISERROR" -> arg(0) === CfError
                "ISEVEN", "ISODD" -> {
                    val v = n(0) ?: return CfError
                    val even = floor(abs(v)).toLong() % 2 == 0L
                    if (name == "ISEVEN") even else !even
                }
                "LEN" -> s(0).length.toDouble()
                "TRIM" -> s(0).trim().replace(Regex(" +"), " ")
                "LOWER" -> s(0).lowercase()
                "UPPER" -> s(0).uppercase()
                "LEFT", "RIGHT" -> {
                    val t = s(0)
                    val k = (if (args.size > 1) n(1) ?: return CfError else 1.0).toInt().coerceIn(0, t.length)
                    if (name == "LEFT") t.take(k) else t.takeLast(k)
                }
                "ABS" -> n(0)?.let { abs(it) } ?: CfError
                "INT" -> n(0)?.let { floor(it) } ?: CfError
                "ROUND" -> {
                    val v = n(0) ?: return CfError
                    val d = (if (args.size > 1) n(1) ?: return CfError else 0.0).toInt()
                    val f = 10.0.pow(d)
                    Math.round(abs(v) * f) / f * (if (v < 0) -1 else 1)
                }
                "SUM" -> numbers(args, ctx)?.sum() ?: CfError
                "AVERAGE" -> numbers(args, ctx)?.takeIf { it.isNotEmpty() }?.average() ?: CfError
                "MIN" -> numbers(args, ctx)?.let { it.minOrNull() ?: 0.0 } ?: CfError
                "MAX" -> numbers(args, ctx)?.let { it.maxOrNull() ?: 0.0 } ?: CfError
                "COUNT", "COUNTA", "COUNTBLANK" -> {
                    var k = 0
                    values(args, ctx) { v ->
                        val counts = when (name) {
                            "COUNT" -> v is Double
                            "COUNTA" -> v != null
                            else -> v == null || v == ""
                        }
                        if (counts) k++
                    }
                    k.toDouble()
                }
                "COUNTIF" -> {
                    val area = args[0].eval(ctx) as? Area ?: return CfError
                    val crit = arg(1)
                    var k = 0
                    for (r in area.r0..area.r1) for (c in area.c0..area.c1) if (matches(ctx.value(r, c), crit)) k++
                    k.toDouble()
                }
                "SEARCH", "FIND" -> {
                    val find = s(0)
                    val within = s(1)
                    val from = (if (args.size > 2) n(2) ?: return CfError else 1.0).toInt() - 1
                    if (from < 0 || from > within.length) return CfError
                    val i = within.indexOf(find, from, ignoreCase = name == "SEARCH")
                    if (i < 0) CfError else i + 1.0
                }
                "EXACT" -> s(0) == s(1)
                "TODAY" -> ctx.today
                "WEEKDAY" -> {
                    // Serial 1 (1900-01-01) was a Sunday: type 1 counts Sunday as 1, type 2 Monday as 1.
                    val v = n(0) ?: return CfError
                    val type = if (args.size > 1) n(1)?.toInt() ?: return CfError else 1
                    val d = ((floor(v).toLong() - 1) % 7 + 7) % 7 // 0 = Sunday
                    when (type) {
                        1 -> d + 1.0
                        2 -> (d + 6) % 7 + 1.0
                        3 -> (d + 6) % 7 + 0.0
                        else -> CfError
                    }
                }
                else -> CfError
            }
        }
    }

    /** Recursive descent over Excel's operator precedence. */
    private class Parser(val s: String) {
        var i = 0

        fun done(): Boolean {
            space()
            return i >= s.length
        }

        fun rest() = s.substring(i)

        private fun space() {
            while (i < s.length && s[i].isWhitespace()) i++
        }

        private fun eat(t: String): Boolean {
            space()
            if (s.startsWith(t, i)) {
                i += t.length
                return true
            }
            return false
        }

        fun comparison(): Node {
            var n = concat()
            while (true) {
                val op = listOf("<>", "<=", ">=", "=", "<", ">").firstOrNull { eat(it) } ?: return n
                n = Binary(op, n, concat())
            }
        }

        private fun concat(): Node {
            var n = additive()
            while (eat("&")) n = Binary("&", n, additive())
            return n
        }

        private fun additive(): Node {
            var n = term()
            while (true) {
                n = when {
                    eat("+") -> Binary("+", n, term())
                    eat("-") -> Binary("-", n, term())
                    else -> return n
                }
            }
        }

        private fun term(): Node {
            var n = power()
            while (true) {
                n = when {
                    eat("*") -> Binary("*", n, power())
                    eat("/") -> Binary("/", n, power())
                    else -> return n
                }
            }
        }

        private fun power(): Node {
            var n = unary()
            while (eat("^")) n = Binary("^", n, unary())
            return n
        }

        private fun unary(): Node = when {
            eat("-") -> Unary('-', unary())
            eat("+") -> unary()
            else -> percent()
        }

        private fun percent(): Node {
            var n = primary()
            while (eat("%")) n = Unary('%', n)
            return n
        }

        private fun primary(): Node {
            space()
            if (i >= s.length) throw Unsupported("formula ends early")
            val ch = s[i]
            when {
                eat("(") -> {
                    val n = comparison()
                    if (!eat(")")) throw Unsupported("missing )")
                    return n
                }
                ch == '"' -> {
                    val sb = StringBuilder()
                    i++
                    while (true) {
                        if (i >= s.length) throw Unsupported("open string")
                        if (s[i] == '"') {
                            if (i + 1 < s.length && s[i + 1] == '"') {
                                sb.append('"')
                                i += 2
                                continue
                            }
                            i++
                            break
                        }
                        sb.append(s[i++])
                    }
                    return Lit(sb.toString())
                }
                ch == '#' -> {
                    val m = ERROR.matchAt(s, i) ?: throw Unsupported("bad error")
                    i = m.range.last + 1
                    return Lit(CfError)
                }
                ch.isDigit() || ch == '.' -> {
                    val m = NUMBER.matchAt(s, i) ?: throw Unsupported("bad number")
                    i = m.range.last + 1
                    return Lit(m.value.toDouble())
                }
                else -> {
                    val m = WORD.matchAt(s, i) ?: throw Unsupported("unexpected '$ch'")
                    val word = m.value
                    i = m.range.last + 1
                    if (i < s.length && s[i] == '!') throw Unsupported("other sheet")
                    space()
                    if (i < s.length && s[i] == '(') {
                        i++
                        val name = word.uppercase().removePrefix("_XLFN.")
                        val fewest = FUNCTIONS[name] ?: throw Unsupported(name)
                        val args = ArrayList<Node>()
                        if (!eat(")")) {
                            do args.add(comparison()) while (eat(","))
                            if (!eat(")")) throw Unsupported("missing )")
                        }
                        if (args.size < fewest) throw Unsupported("$name needs $fewest arguments")
                        return Call(name, args)
                    }
                    when (word.uppercase()) {
                        "TRUE" -> return Lit(true)
                        "FALSE" -> return Lit(false)
                    }
                    val ref = ref(word) ?: throw Unsupported("name $word")
                    if (eat(":")) {
                        space()
                        val m2 = WORD.matchAt(s, i) ?: throw Unsupported("bad range")
                        i = m2.range.last + 1
                        return Range(ref, ref(m2.value) ?: throw Unsupported("bad range"))
                    }
                    return ref
                }
            }
        }

        private fun ref(word: String): Ref? {
            val m = REF.matchEntire(word.uppercase()) ?: return null
            var col = 0
            for (c in m.groupValues[2]) col = col * 26 + (c - 'A' + 1)
            val row = m.groupValues[4].toInt()
            if (col > SheetBuilder.MAX_COLS || row < 1 || row > SheetBuilder.MAX_ROWS) return null
            return Ref(row - 1, col - 1, rowAbs = m.groupValues[3] == "$", colAbs = m.groupValues[1] == "$")
        }

        companion object {
            val NUMBER = Regex("""\d*\.?\d+(?:[eE][+-]?\d+)?""")
            val WORD = Regex("""[A-Za-z_$][A-Za-z0-9_.$]*""")
            val REF = Regex("""(\$?)([A-Z]{1,3})(\$?)(\d+)""")
            val ERROR = Regex("""#[A-Z0-9/]+[!?]|#N/A""", RegexOption.IGNORE_CASE)
        }
    }
}
