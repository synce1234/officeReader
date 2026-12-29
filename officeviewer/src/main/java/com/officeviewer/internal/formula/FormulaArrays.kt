package com.officeviewer.internal.formula

import com.officeviewer.internal.SheetBuilder
import com.officeviewer.internal.formula.FormulaError.CALC
import com.officeviewer.internal.formula.FormulaError.NA
import com.officeviewer.internal.formula.FormulaError.VALUE
import java.text.Collator
import kotlin.math.max
import kotlin.math.min
import kotlin.math.truncate
import kotlin.random.Random

/** The functions whose value is an array, such as FILTER, SORT and SEQUENCE, and those that call a LAMBDA for each value of one. */
internal object FormulaArrays {
    /** More values than this are not worked out. */
    const val MAX_CELLS = 200_000

    /** Formulas with one of these take whole ranges wherever they are. */
    val NAMES = setOf("FILTER", "SORT", "SORTBY", "UNIQUE", "SEQUENCE", "RANDARRAY", "TRANSPOSE", "MAP", "SCAN", "BYROW", "BYCOL", "MAKEARRAY", "REDUCE", "TEXTSPLIT",
        "MODE.MULT", "FREQUENCY", "TREND", "GROWTH", "LINEST", "LOGEST", "MMULT", "MINVERSE", "MUNIT") + FormulaShapes.ARGUMENTS.keys

    inline fun build(rows: Int, cols: Int, usedRows: Int = rows, usedCols: Int = cols, value: (Int, Int) -> Any?): Grid {
        if (usedRows.toLong() * usedCols > MAX_CELLS) throw NoValue()
        val data = arrayOfNulls<Any?>(usedRows * usedCols)
        for (r in 0 until usedRows) for (c in 0 until usedCols) data[r * usedCols + c] = value(r, c)
        return ArrayGrid(rows, cols, usedRows, usedCols, data)
    }

    fun transpose(g: Grid): Grid = build(g.cols, g.rows, g.usedCols, g.usedRows) { r, c -> g.get(c, r) }

    /** The rows or columns of [g] for which [include] is true; null when there are none. */
    fun filter(g: Grid, include: Grid): Grid? {
        val down = include.cols == 1 && include.rows == g.rows
        if (!down && !(include.rows == 1 && include.cols == g.cols)) throw Fail(VALUE)
        val hits = (0 until if (down) include.usedRows else include.usedCols).filter { i -> Values.truth(if (down) include.get(i, 0) else include.get(0, i)) }
        if (hits.isEmpty()) return null
        return if (down) build(hits.size, g.cols, usedCols = g.usedCols) { r, c -> g.get(hits[r], c) } else build(g.rows, hits.size, usedRows = g.usedRows) { r, c -> g.get(r, hits[c]) }
    }

    /** Sorts the rows of [g] by the values that [keys] give for each, in turn; each comes with whether it goes down. */
    private fun sortRows(g: Grid, used: Int, keys: List<Pair<(Int) -> Any?, Boolean>>): Grid {
        val collator = Collator.getInstance().apply { strength = Collator.SECONDARY }
        fun rank(v: Any) = when (v) {
            is Double -> 0
            is String -> 1
            is Boolean -> 2
            else -> 3
        }
        fun compare(x: Any?, y: Any?, down: Boolean): Int {
            // Blank cells come last either way.
            if (x == null || y == null) return (if (x == null) 1 else 0) - (if (y == null) 1 else 0)
            val k = when {
                rank(x) != rank(y) -> rank(x).compareTo(rank(y))
                x is String -> collator.compare(x, y as String)
                x is FormulaError -> 0
                else -> Values.compare(x, y)
            }
            return if (down) -k else k
        }
        val values = keys.map { (key, _) -> Array(used) { key(it) } }
        val order = (0 until used).sortedWith { a, b ->
            keys.indices.firstNotNullOfOrNull { i -> compare(values[i][a], values[i][b], keys[i].second).takeIf { it != 0 } } ?: 0
        }
        return build(g.rows, g.cols, used, g.usedCols) { r, c -> g.get(order[r], c) }
    }

    private fun down(order: Any?): Boolean = when (truncate(Values.number(order))) {
        1.0 -> false
        -1.0 -> true
        else -> throw Fail(VALUE)
    }

    fun sort(g: Grid, index: Grid?, order: Grid?, byCol: Boolean): Grid {
        if (byCol) return transpose(sort(transpose(g), index, order, false))
        fun list(x: Grid?) = if (x == null) listOf(1.0) else List(x.rows * x.cols) { x.get(it / x.cols, it % x.cols) }
        val columns = list(index).map { v -> truncate(Values.number(v)).toInt().also { if (it !in 1..g.cols) throw Fail(VALUE) } - 1 }
        val orders = list(order).map { down(it) }
        if (orders.size != 1 && orders.size != columns.size) throw Fail(VALUE)
        return sortRows(g, g.usedRows, columns.mapIndexed { i, c -> Pair({ r: Int -> g.get(r, c) }, orders[if (orders.size == 1) 0 else i]) })
    }

    fun sortBy(g: Grid, by: List<Pair<Grid, Any?>>): Grid {
        if (by.all { (k, _) -> k.rows == 1 && k.cols == g.cols } && !by.all { (k, _) -> k.cols == 1 && k.rows == g.rows }) {
            return transpose(sortBy(transpose(g), by.map { (k, order) -> transpose(k) to order }))
        }
        if (by.any { (k, _) -> k.cols != 1 || k.rows != g.rows }) throw Fail(VALUE)
        val used = max(g.usedRows, by.maxOf { it.first.usedRows })
        return sortRows(g, used, by.map { (k, order) -> Pair({ r: Int -> k.get(r, 0) }, down(order)) })
    }

    fun unique(g: Grid, byCol: Boolean, once: Boolean): Grid {
        if (byCol) return transpose(unique(transpose(g), false, once))
        // All rows past those in use are alike, and blank.
        val rows = if (g.rows > g.usedRows) g.usedRows + 1 else g.rows
        val groups = LinkedHashMap<List<Any?>, IntArray>()
        for (r in 0 until rows) {
            val key = List(g.usedCols) { c -> g.get(r, c).let { v -> if (v is String) v.lowercase() else if (v == 0.0) 0.0 else v } }
            groups.getOrPut(key) { intArrayOf(r, 0) }[1] += if (r == g.usedRows) min(g.rows - g.usedRows, 2) else 1
        }
        val kept = groups.values.filter { !once || it[1] == 1 }.map { it[0] }
        if (kept.isEmpty()) throw Fail(CALC)
        return build(kept.size, g.cols, usedCols = g.usedCols) { r, c -> g.get(kept[r], c) }
    }

    private fun size(n: Double, most: Int): Int = truncate(n).let { if (it < 0) throw Fail(VALUE) else if (it < 1) throw Fail(CALC) else if (it > most) throw Fail(VALUE) else it.toInt() }

    fun sequence(rows: Double, cols: Double, start: Double, step: Double): Grid {
        val w = size(cols, SheetBuilder.MAX_COLS)
        return build(size(rows, SheetBuilder.MAX_ROWS), w) { r, c -> start + step * (r.toLong() * w + c) }
    }

    fun random(rows: Double, cols: Double, from: Double, to: Double, whole: Boolean): Grid {
        if (from > to || (whole && (from != truncate(from) || to != truncate(to)))) throw Fail(VALUE)
        return build(size(rows, SheetBuilder.MAX_ROWS), size(cols, SheetBuilder.MAX_COLS)) { _, _ ->
            if (whole) from + truncate(Random.nextDouble() * (to - from + 1)) else from + Random.nextDouble() * (to - from)
        }
    }

    // ------------------------------------------------------------------ functions that call a LAMBDA

    /** Works out [name], whose last argument is a LAMBDA to be called for each value, row or column of the others. */
    fun calling(name: String, args: List<Formula.Node>, at: FormulaPlace): Any? {
        val lambda = args.last().eval(at)
        if (lambda is FormulaError) return lambda
        val takes = when (name) {
            "MAP" -> args.size - 1
            "BYROW", "BYCOL" -> 1
            else -> 2
        }
        if (lambda !is Formula.Function || !lambda.takes(takes)) throw Fail(VALUE)

        fun call(vararg values: Any?): Any? = try {
            lambda.call(values.map { Formula.Slot(it) }, at)
        } catch (e: Fail) {
            e.error
        }

        /** The value of a call where only one fits. */
        fun one(v: Any?): Any? = when (v) {
            is Grid -> if (v.rows == 1 && v.cols == 1) v.get(0, 0) else CALC
            is Formula.Function -> CALC
            else -> v
        }

        fun grid(n: Formula.Node): Grid = when (val v = Values.checked(n.eval(at))) {
            is Grid -> v
            else -> ArrayGrid(1, 1, 1, 1, arrayOf(v))
        }

        /** A part of [g], which stays a reference if [g] is one. */
        fun part(g: Grid, r0: Int, c0: Int, r1: Int, c1: Int): Any? = when {
            g is AreaGrid -> g.part(r0, c0, r1, c1)
            r0 == r1 && c0 == c1 -> g.get(r0, c0)
            else -> build(r1 - r0 + 1, c1 - c0 + 1) { r, c -> g.get(r0 + r, c0 + c) }
        }
        return when (name) {
            "MAP" -> {
                val grids = args.dropLast(1).map { grid(it) }
                val rows = grids.maxOf { it.rows }
                val cols = grids.maxOf { it.cols }
                build(rows, cols) { r, c -> one(call(*Array(grids.size) { i -> grids[i].let { if (r < it.rows && c < it.cols) part(it, r, c, r, c) else NA } })) }
            }
            "BYROW" -> grid(args[0]).let { g -> build(g.rows, 1) { r, _ -> one(call(part(g, r, 0, r, g.cols - 1))) } }
            "BYCOL" -> grid(args[0]).let { g -> build(1, g.cols) { _, c -> one(call(part(g, 0, c, g.rows - 1, c))) } }
            "MAKEARRAY" -> {
                fun size(i: Int, most: Int) = truncate(Values.number(Values.checked(Values.scalar(args[i].eval(at), at)))).let { if (it >= 1 && it <= most) it.toInt() else throw Fail(VALUE) }
                build(size(0, SheetBuilder.MAX_ROWS), size(1, SheetBuilder.MAX_COLS)) { r, c -> one(call(r + 1.0, c + 1.0)) }
            }
            else -> {
                val g = grid(args[1])
                if (g.rows.toLong() * g.cols > MAX_CELLS) throw NoValue()
                // With nothing to start from the first value is what there is after it.
                val from = args[0]
                var skip = from is Formula.Constant && from.value == null
                var sum: Any? = if (skip) null else try {
                    from.eval(at)
                } catch (e: Fail) {
                    e.error
                }
                fun next(r: Int, c: Int): Any? {
                    val v = part(g, r, c, r, c)
                    sum = if (skip) v else call(sum, v)
                    skip = false
                    return sum
                }
                if (name == "SCAN") return build(g.rows, g.cols) { r, c -> one(next(r, c)) }
                for (r in 0 until g.rows) for (c in 0 until g.cols) next(r, c)
                sum
            }
        }
    }

    // ------------------------------------------------------------------ functions of single values given arrays

    /** The arguments of a function of ranges that are to be single values. Given an array there, it works once for each value. */
    fun singles(name: String, count: Int): List<Int> = when (name) {
        "IFS" -> (0 until count - 1 step 2).toList()
        "SWITCH" -> listOf(0) + (1 until count - 1 step 2)
        "CHOOSE", "LOOKUP", "RANK", "RANK.EQ", "RANK.AVG", "FORECAST", "FORECAST.LINEAR" -> listOf(0)
        "PERCENTRANK", "PERCENTRANK.INC", "PERCENTRANK.EXC" -> (1 until count).toList()
        "LARGE", "SMALL", "PERCENTILE", "PERCENTILE.INC", "PERCENTILE.EXC", "QUARTILE", "QUARTILE.INC", "QUARTILE.EXC", "TRIMMEAN", "COUNTIF", "SUMIF", "AVERAGEIF" -> listOf(1)
        "COUNTIFS" -> (1 until count step 2).toList()
        "SUMIFS", "AVERAGEIFS", "MAXIFS", "MINIFS" -> (2 until count step 2).toList()
        "VLOOKUP", "HLOOKUP" -> listOf(0, 2, 3).filter { it < count }
        "XMATCH", "TEXTBEFORE", "TEXTAFTER", "NETWORKDAYS.INTL", "WORKDAY.INTL" -> listOf(0)
        "MATCH" -> listOf(0, 2).filter { it < count }
        "XLOOKUP" -> listOf(0, 4, 5).filter { it < count }
        "INDEX" -> (1 until count).toList()
        else -> emptyList()
    }

    /** Works out function [name], once for each value of the arrays among its [singles] if there are any. */
    fun call(name: String, args: List<Formula.Node>, at: FormulaPlace): Any? {
        if (name in FormulaFunctions.CALLING) return calling(name, args, at)
        val singles = if (at.arrays) singles(name, args.size) else emptyList()
        if (singles.isEmpty()) return FormulaFunctions.plain(name, args, at)
        fun value(n: Formula.Node): Any? = if (n is Formula.Constant) n.value else try {
            n.eval(at)
        } catch (e: Fail) {
            e.error
        }
        val all = args.toMutableList()
        for (i in singles) if (args[i] !is Formula.Constant) all[i] = Formula.Constant(value(args[i]) ?: 0.0)
        val many = singles.any { i -> (all[i] as Formula.Constant).value.let { it is Grid && (it.rows > 1 || it.cols > 1) } }
        if (!many) return FormulaFunctions.plain(name, all, at)
        // Those that choose among their arguments take the value in the same place of each.
        val taken = if (name == "IFS" || name == "SWITCH" || name == "CHOOSE") args.indices.toList() else singles
        for (i in args.indices) if (args[i] !is Formula.Reference && all[i] === args[i]) all[i] = Formula.Constant(value(args[i]))
        return Values.each(taken.map { value(all[it]) }, at) { values ->
            val one = all.toMutableList()
            taken.forEachIndexed { k, i -> one[i] = Formula.Constant(values[k]) }
            Values.scalar(FormulaFunctions.plain(name, one, at), at)
        }
    }
}

/** Tells, from how a formula is written, whether it takes or gives more than one value where only one was expected. */
internal class ArrayShape {
    /** Set when something that works with single values is given more. */
    private var spreads = false

    /** Set when a LAMBDA is called: what it gives is only known when it is worked out. */
    private var calls = false

    fun needsArray(root: Formula.Node): Boolean = many(root) || spreads || calls

    /** For each variable of a LET, whether it has more than one value. */
    private val variables = HashMap<Formula.Variable, Boolean>()

    private fun spread(many: Boolean): Boolean = many.also { if (it) spreads = true }

    /** For arguments whose arrays are always worked out as such. */
    private fun quietly(n: Formula.Node): Boolean {
        val before = spreads
        return many(n).also { spreads = before }
    }

    private fun line(n: Formula.Node) = n is Formula.Reference && (n.area.r0 == n.area.r1 || n.area.c0 == n.area.c1)

    private fun blank(n: Formula.Node?) = n == null || (n is Formula.Constant && (n.value == null || n.value == 0.0))

    /** Whether [n] may have more than one value. */
    private fun many(n: Formula.Node): Boolean = when (n) {
        is Formula.Constant -> n.value.let { it is Grid && (it.rows > 1 || it.cols > 1) }
        is Formula.Reference -> !n.area.single
        is Formula.Span, is Formula.Spilled -> true
        is Formula.Single -> false.also { many(n.x) }
        is Formula.Unary -> spread(many(n.x))
        is Formula.Binary -> spread(many(n.a) or many(n.b))
        is Formula.Call -> call(n.name, n.args)
        is Formula.Invoke, is Formula.Lambda, is Formula.Named, is Formula.Itself -> true.also { calls = true }
        is Formula.Let -> {
            for (v in n.variables) variables[v] = many(v.value!!)
            many(n.body)
        }
        is Formula.Variable -> variables[n] == true
        else -> false
    }

    private fun call(name: String, args: List<Formula.Node>): Boolean {
        if (name in FormulaArrays.NAMES) return true.also { args.forEach { quietly(it) } }
        if (FormulaFunctions.takesSingles(name)) return spread(args.map { many(it) }.any { it })
        val singles = FormulaArrays.singles(name, args.size)
        val several = args.mapIndexed { i, a -> if (native(name, i)) quietly(a) else many(a) }
        return spread(singles.any { several[it] }) || when (name) {
            "IF" -> spread(several[0]) || several.drop(1).any { it }
            "IFS", "SWITCH", "CHOOSE" -> several.any { it }
            "ROW", "COLUMN" -> spread(several.any { it })
            "INDEX" -> several[0] && if (args.size == 2) blank(args[1]) || !line(args[0]) else blank(args[1]) || blank(args[2])
            "XLOOKUP" -> !line(args[2]) || several.getOrElse(3) { false }
            "OFFSET" -> several[0] || !blank(args.getOrNull(3)) || !blank(args.getOrNull(4))
            "INDIRECT" -> ((args[0] as? Formula.Constant)?.value as? String)?.let { FormulaText.part(it) }?.let { it.row >= 0 && it.col >= 0 } != true
            else -> false
        }
    }

    private fun native(name: String, i: Int) = when (name) {
        "SUMPRODUCT", "CORREL", "PEARSON", "RSQ", "COVAR", "COVARIANCE.P", "COVARIANCE.S", "SLOPE", "INTERCEPT",
        "CHITEST", "CHISQ.TEST", "FTEST", "F.TEST", "SUMX2MY2", "SUMX2PY2", "SUMXMY2", "MDETERM",
        "ISREF", "TYPE", "SHEET", "SHEETS", "ISFORMULA", "FORMULATEXT" -> true
        "DSUM", "DCOUNT", "DCOUNTA", "DGET", "DMAX", "DMIN", "DAVERAGE", "DPRODUCT", "DSTDEV", "DSTDEVP", "DVAR", "DVARP" -> i != 1
        "TTEST", "T.TEST" -> i < 2
        "AGGREGATE" -> i == 2
        "FORECAST", "FORECAST.LINEAR" -> i > 0
        "TEXTBEFORE", "TEXTAFTER" -> i == 1
        "NETWORKDAYS.INTL", "WORKDAY.INTL" -> i == 3
        "INDEX" -> i == 0
        "MATCH", "XMATCH" -> i == 1
        "LOOKUP", "XLOOKUP", "XNPV" -> i == 1 || i == 2
        "XIRR" -> i < 2
        else -> false
    }
}
