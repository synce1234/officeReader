package com.officeviewer.internal.formula

import com.officeviewer.internal.SheetBuilder
import com.officeviewer.internal.edit.FormulaShifter
import kotlin.math.abs
import kotlin.math.max
import kotlin.math.min
import kotlin.math.pow

/** Excel's error values. */
internal enum class FormulaError(val code: String) {
    NULL("#NULL!"), DIV0("#DIV/0!"), VALUE("#VALUE!"), REF("#REF!"), NAME("#NAME?"), NUM("#NUM!"), NA("#N/A"), CALC("#CALC!"), SPILL("#SPILL!");

    override fun toString() = code

    companion object {
        fun of(code: String): FormulaError = entries.firstOrNull { it.code.equals(code, ignoreCase = true) } ?: VALUE
    }
}

/** Ends the work on a function or an operator with an error as its value. */
internal class Fail(val error: FormulaError) : RuntimeException(null, null, false, false)

/** Ends the work on a whole formula: its value cannot be known here, such as for a function not supported. */
internal class NoValue : RuntimeException(null, null, false, false)

/** Ends the work on a whole formula whose LAMBDAs call each other without an end. */
internal class TooDeep : RuntimeException(null, null, false, false)

/** Puts off a formula that turns out to read cells not worked out yet; see [FormulaGraph.settle]. */
internal class NotYet : RuntimeException(null, null, false, false)

/** The cells formulas are about, by the sheet's index and their place as shown. */
internal interface FormulaCells {
    /** Double, String, Boolean, [FormulaError], or null for a blank cell; throws [NoValue] when it is not known. */
    fun value(sheet: Int, row: Int, col: Int): Any?
    fun rowCount(sheet: Int): Int
    fun colCount(sheet: Int): Int
    fun isHidden(sheet: Int, row: Int): Boolean
    fun formula(sheet: Int, row: Int, col: Int): Formula?

    /** The formula in a cell as it is shown when the cell is edited, or null; throws [NoValue] where Excel may show another. */
    fun formulaText(sheet: Int, row: Int, col: Int): String?

    /** The cells that the formula in a cell fills, as `A1#` stands for; null when it has none that may fill others. */
    fun spilled(sheet: Int, row: Int, col: Int): CellArea?
}

/** What stays the same while a workbook is recalculated. */
internal class FormulaRun(
    val cells: FormulaCells,
    val now: Double,
    val date1904: Boolean,
    val scope: FormulaScope,
    /** Throws [NotYet] while some of the cells are still to be worked out. */
    val settle: (CellArea) -> Unit,
) {
    /** Cells that are not among [Formula.areas], because which they are is only known now. */
    fun found(area: CellArea) = AreaGrid(area, cells, this)

    /** Where the values of a column's cells are first found, for lookups; see [FormulaFunctions]. */
    val lookups = HashMap<CellArea, HashMap<Any, Int>>()
}

/** Where a formula is worked out. With [arrays], operators and functions take whole ranges, cell by cell. */
internal class FormulaPlace(val run: FormulaRun, val sheet: Int, val row: Int, val col: Int, var arrays: Boolean) {
    /** What the names given by the LETs and LAMBDAs around the place at work stand for. */
    var frame: Frame? = null

    /** How many LAMBDAs are at work inside each other, and how many have been called in all. */
    var depth = 0
    var calls = 0

    /** A name with what it stands for, and the names around it. */
    class Frame(val name: Formula.Variable, val slot: Formula.Slot, val outer: Frame?)

    fun find(name: Formula.Variable): Formula.Slot = generateSequence(frame) { it.outer }.first { it.name === name }.slot

    /** Does [work] where the names of [inside] are known. */
    inline fun <T> within(inside: Frame?, work: () -> T): T {
        val before = frame
        frame = inside
        try {
            return work()
        } finally {
            frame = before
        }
    }
}

/** Values in rows and columns. Those past [usedRows] and [usedCols] are blank. */
internal interface Grid {
    val rows: Int
    val cols: Int
    val usedRows: Int
    val usedCols: Int
    fun get(r: Int, c: Int): Any?
}

/** Cells of a sheet. */
internal data class CellArea(val sheet: Int, val r0: Int, val c0: Int, val r1: Int, val c1: Int) {
    fun contains(row: Int, col: Int) = row in r0..r1 && col in c0..c1
    val single: Boolean get() = r0 == r1 && c0 == c1
    fun touches(o: CellArea) = sheet == o.sheet && r0 <= o.r1 && r1 >= o.r0 && c0 <= o.c1 && c1 >= o.c0
}

internal class AreaGrid(val area: CellArea, private val cells: FormulaCells, /** Set until the cells are known to be worked out. */ private var unsettled: FormulaRun? = null) : Grid {
    override val rows = area.r1 - area.r0 + 1
    override val cols = area.c1 - area.c0 + 1
    override val usedRows = (min(area.r1, cells.rowCount(area.sheet) - 1) - area.r0 + 1).coerceAtLeast(0)
    override val usedCols = (min(area.c1, cells.colCount(area.sheet) - 1) - area.c0 + 1).coerceAtLeast(0)
    override fun get(r: Int, c: Int): Any? {
        if (r >= usedRows || c >= usedCols) return null
        unsettled?.let {
            it.settle(area)
            unsettled = null
        }
        return cells.value(area.sheet, area.r0 + r, area.c0 + c)
    }

    fun part(r0: Int, c0: Int, r1: Int, c1: Int) = AreaGrid(CellArea(area.sheet, area.r0 + r0, area.c0 + c0, area.r0 + r1, area.c0 + c1), cells, unsettled)
}

internal class ArrayGrid(override val rows: Int, override val cols: Int, override val usedRows: Int, override val usedCols: Int, private val data: Array<Any?>) : Grid {
    override fun get(r: Int, c: Int): Any? = if (r >= usedRows || c >= usedCols) null else data[r * usedCols + c]
}

/** A parsed formula: what it is worked out from, and how. */
internal class Formula(
    private val root: Node,
    /** All cells it may read, but for those only known when it is worked out, as with OFFSET; it is [volatile] then. */
    val areas: List<CellArea>,
    /** Its value may change though no cell it reads did: it uses the time or chance, or cells that cannot be told beforehand. */
    val volatile: Boolean,
    /** Its value depends on where it is. */
    val usesPlace: Boolean,
    val isSubtotal: Boolean,
    val usesNames: Boolean,
    /** Some of the cells it reads are only known when it is worked out. */
    val finds: Boolean,
    /** It has a function that gives an array. */
    val givesArray: Boolean,
) {
    /** Whether it comes to something else when whole ranges are taken, cell by cell. */
    val needsArray: Boolean by lazy(LazyThreadSafetyMode.NONE) { ArrayShape().needsArray(root) }

    /** The value: Double, String, Boolean or [FormulaError]. Throws [NoValue] when it cannot be worked out. */
    fun eval(run: FormulaRun, sheet: Int, row: Int, col: Int, array: Boolean): Any {
        return result(work(run, sheet, row, col, array) { Values.scalar(root.eval(it), it) })
    }

    private fun work(run: FormulaRun, sheet: Int, row: Int, col: Int, array: Boolean, work: (FormulaPlace) -> Any?): Any? {
        fun once() = try {
            work(FormulaPlace(run, sheet, row, col, array))
        } catch (e: Fail) {
            e.error
        } catch (_: TooDeep) {
            FormulaError.NUM
        }
        return try {
            once()
        } catch (_: StackOverflowError) {
            // A LAMBDA that calls itself takes more room than most threads have.
            var out: Result<Any?>? = null
            Thread(null, { out = runCatching { once() } }, "formula", STACK).apply {
                start()
                join()
            }
            out!!.getOrThrow()
        }
    }

    /** All its values, as a [Grid], or the only one. */
    fun evalArray(run: FormulaRun, sheet: Int, row: Int, col: Int): Any {
        val v = work(run, sheet, row, col, true) { root.eval(it) }
        return if (v !is Grid) result(v) else if (v.rows > 1 || v.cols > 1) v else result(v.get(0, 0))
    }

    abstract class Node {
        /** A plain value, or a [Grid]. An error is returned, or thrown as [Fail]. */
        abstract fun eval(at: FormulaPlace): Any?
    }

    class Constant(val value: Any?) : Node() {
        override fun eval(at: FormulaPlace) = value
    }

    class Reference(val area: CellArea) : Node() {
        override fun eval(at: FormulaPlace): Any = AreaGrid(area, at.run.cells)
    }

    /** From one reference to another, such as A1:INDEX(A:A,5). */
    class Span(private val a: Node, private val b: Node) : Node() {
        override fun eval(at: FormulaPlace): Any {
            val p = (Values.checked(a.eval(at)) as? AreaGrid ?: throw Fail(FormulaError.VALUE)).area
            val q = (Values.checked(b.eval(at)) as? AreaGrid ?: throw Fail(FormulaError.VALUE)).area
            if (p.sheet != q.sheet) throw Fail(FormulaError.VALUE)
            return at.run.found(CellArea(p.sheet, min(p.r0, q.r0), min(p.c0, q.c0), max(p.r1, q.r1), max(p.c1, q.c1)))
        }
    }

    /** All cells that the formula in a cell fills: A1#. */
    class Spilled(private val area: CellArea) : Node() {
        override fun eval(at: FormulaPlace): Any {
            val grid = AreaGrid(at.run.cells.spilled(area.sheet, area.r0, area.c0) ?: throw Fail(FormulaError.REF), at.run.cells)
            if (grid.area.single && grid.get(0, 0) == FormulaError.SPILL) throw Fail(FormulaError.SPILL)
            return grid
        }
    }

    /** One value, that in the formula's own row or column: @A1:A9. */
    class Single(val x: Node) : Node() {
        override fun eval(at: FormulaPlace): Any? = Values.own(x.eval(at), at)
    }

    object Unknown : Node() {
        override fun eval(at: FormulaPlace): Any = throw NoValue()
    }

    class Unary(private val op: Char, val x: Node) : Node() {
        override fun eval(at: FormulaPlace): Any? = Values.each(listOf(x.eval(at)), at) { (v) ->
            if (op == '+') return@each v
            val n = Values.number(v)
            if (op == '-') -n else n / 100
        }
    }

    class Binary(private val op: String, val a: Node, val b: Node) : Node() {
        override fun eval(at: FormulaPlace): Any? = Values.each(listOf(a.eval(at), b.eval(at)), at) { (x, y) -> apply(Values.checked(x), Values.checked(y)) }

        private fun apply(x: Any?, y: Any?): Any {
            when (op) {
                "&" -> return (Values.text(x) + Values.text(y)).also { if (it.length > MAX_TEXT) throw Fail(FormulaError.VALUE) }
                "=" -> return Values.compare(x, y) == 0
                "<>" -> return Values.compare(x, y) != 0
                "<" -> return Values.compare(x, y) < 0
                ">" -> return Values.compare(x, y) > 0
                "<=" -> return Values.compare(x, y) <= 0
                ">=" -> return Values.compare(x, y) >= 0
            }
            val p = Values.number(x)
            val q = Values.number(y)
            return when (op) {
                "+" -> settle(p + q, p)
                "-" -> settle(p - q, p)
                "*" -> p * q
                "/" -> if (q == 0.0) throw Fail(FormulaError.DIV0) else p / q
                else -> Values.power(p, q)
            }
        }

        /** As Excel does, takes what is left of a sum by rounding alone, as in 0.3-0.2-0.1, for zero. */
        private fun settle(sum: Double, p: Double) = if (sum != 0.0 && abs(sum) < abs(p) * 1e-15) 0.0 else sum
    }

    class Call(val name: String, val args: List<Node>) : Node() {
        override fun eval(at: FormulaPlace): Any? = try {
            FormulaFunctions.call(name, args, at)
        } catch (e: Fail) {
            e.error
        }
    }

    /**
     * A name that LET gives to [value], or that LAMBDA gives to what it is called with. References and constants
     * that LET names need none: they stand wherever their name does.
     */
    class Variable(val value: Node?) : Node() {
        override fun eval(at: FormulaPlace): Any? = at.find(this).get(at)
    }

    /** What a [Variable] stands for: a value, or [node], worked out as at [from] when it is first needed and only then. */
    class Slot private constructor(private var node: Node?, private var value: Any?, from: FormulaPlace?, val omitted: Boolean) {
        private val arrays = from?.arrays == true
        private val frame = from?.frame

        constructor(node: Node, from: FormulaPlace) : this(node, null, from, false)
        constructor(value: Any?) : this(null, value, null, false)

        fun get(at: FormulaPlace): Any? {
            val n = node ?: return value
            val before = at.arrays
            at.arrays = arrays
            try {
                value = at.within(frame) { n.eval(at) }
            } catch (e: Fail) {
                value = e.error
            } finally {
                at.arrays = before
            }
            node = null
            return value
        }

        companion object {
            /** For a parameter that nothing was given for. */
            val OMITTED = Slot(null, null, null, true)
        }
    }

    class Let(val variables: List<Variable>, val body: Node) : Node() {
        override fun eval(at: FormulaPlace): Any? = at.within(at.frame) {
            for (v in variables) at.frame = FormulaPlace.Frame(v, Slot(v.value!!, at), at.frame)
            body.eval(at)
        }
    }

    /** LAMBDA(x,y,x+y), of whose parameters the first [required] have to be given. */
    class Lambda(val parameters: List<Variable>, val required: Int, val body: Node) : Node() {
        override fun eval(at: FormulaPlace): Any = Closure(this, at.frame)
    }

    /** The name of one of Excel's functions in place of a LAMBDA that calls it: SUM for LAMBDA(x,SUM(x)). */
    class Named(private val name: String) : Node() {
        private val function = object : Function() {
            private val lambdas = HashMap<Int, Lambda>()

            override fun takes(count: Int) = count in FormulaFunctions.ARGUMENTS.getValue(name)

            override fun call(args: List<Slot>, at: FormulaPlace): Any? {
                if (!takes(args.size)) throw Fail(FormulaError.VALUE)
                val lambda = lambdas.getOrPut(args.size) { args.map { Variable(null) }.let { Lambda(it, it.size, Call(name, it)) } }
                return Closure(lambda, null).call(args, at)
            }
        }

        override fun eval(at: FormulaPlace): Any = function
    }

    /** What can be called with values. */
    abstract class Function {
        abstract fun takes(count: Int): Boolean
        abstract fun call(args: List<Slot>, at: FormulaPlace): Any?
    }

    /** The value of a LAMBDA, which knows the names there were around it. */
    private class Closure(private val lambda: Lambda, private val frame: FormulaPlace.Frame?) : Function() {
        override fun takes(count: Int) = count in lambda.required..lambda.parameters.size

        override fun call(args: List<Slot>, at: FormulaPlace): Any? {
            if (!takes(args.size)) throw Fail(FormulaError.VALUE)
            if (++at.calls > MAX_CALLS) throw NoValue()
            if (at.depth >= MAX_CALLS_DEEP) throw TooDeep()
            at.depth++
            try {
                return at.within(frame) {
                    lambda.parameters.forEachIndexed { i, p -> at.frame = FormulaPlace.Frame(p, args.getOrNull(i) ?: Slot.OMITTED, at.frame) }
                    lambda.body.eval(at)
                }
            } finally {
                at.depth--
            }
        }
    }

    /** What is before brackets called with what is in them, as LAMBDA(x,x+1)(2). */
    class Invoke(private val function: Node, private val args: List<Node>) : Node() {
        override fun eval(at: FormulaPlace): Any? {
            val f = function.eval(at)
            if (f is FormulaError) return f
            // What Excel says of something else that is called is not documented.
            if (f !is Function) throw NoValue()
            return f.call(
                args.map { a ->
                    if (a is Constant && a.value == null) Slot.OMITTED else Slot(
                        try {
                            a.eval(at)
                        } catch (e: Fail) {
                            e.error
                        },
                    )
                },
                at,
            )
        }
    }

    /** ISOMITTED */
    class IsOmitted(private val x: Node) : Node() {
        override fun eval(at: FormulaPlace): Any = if (x is Variable) at.find(x).omitted else throw NoValue()
    }

    /** A defined name inside its own LAMBDA. */
    class Itself : Node() {
        lateinit var node: Node
        override fun eval(at: FormulaPlace): Any? = at.within(null) { node.eval(at) }
    }

    companion object {
        /** A value as a cell has it. */
        fun result(v: Any?): Any = when (v) {
            null -> 0.0
            is Double -> if (v.isNaN() || v.isInfinite()) FormulaError.NUM else v
            // One that is not called.
            is Function -> FormulaError.CALC
            else -> v
        }

        /** The longest text of a cell; Excel makes no longer ones. */
        const val MAX_TEXT = 32_767

        /** So many LAMBDAs inside each other are taken for a circle. How many Excel allows is not documented. */
        private const val MAX_CALLS_DEEP = 5_000

        /** A formula that calls more LAMBDAs is not worked out. */
        private const val MAX_CALLS = 500_000

        /** The room, in bytes, for formulas that need more than usual. */
        private const val STACK = 128L shl 20
    }
}

/** How Excel takes one kind of value for another. */
internal object Values {
    private const val MAX_ARRAY = 2_000_000

    fun checked(v: Any?): Any? = if (v is FormulaError) throw Fail(v) else if (v is Formula.Function) throw NoValue() else v

    /** One value of [v]: of a range, the cell in the formula's own row or column. */
    fun scalar(v: Any?, at: FormulaPlace): Any? {
        if (v !is Grid) return v
        return if (at.arrays) v.get(0, 0) else own(v, at)
    }

    /** One value of [v], in the formula's own row or column if [v] is a range. */
    fun own(v: Any?, at: FormulaPlace): Any? {
        if (v !is Grid) return v
        if (v !is AreaGrid || v.area.single) return v.get(0, 0)
        val a = v.area
        return when {
            a.c0 == a.c1 && at.row in a.r0..a.r1 -> v.get(at.row - a.r0, 0)
            a.r0 == a.r1 && at.col in a.c0..a.c1 -> v.get(0, at.col - a.c0)
            else -> FormulaError.VALUE
        }
    }

    /** Applies [f] to single values or, where arrays are taken, to each cell of those in [args]. */
    inline fun each(args: List<Any?>, at: FormulaPlace, f: (List<Any?>) -> Any?): Any? {
        if (!at.arrays || args.none { it is Grid && (it.rows > 1 || it.cols > 1) }) {
            return try {
                f(args.map { scalar(it, at) })
            } catch (e: Fail) {
                e.error
            }
        }
        val grids = args.filterIsInstance<Grid>()
        val rows = grids.maxOf { it.rows }
        val cols = grids.maxOf { it.cols }
        val usedRows = min(rows, max(1, grids.maxOf { it.usedRows }))
        val usedCols = min(cols, max(1, grids.maxOf { it.usedCols }))
        if (usedRows.toLong() * usedCols > MAX_ARRAY) throw NoValue()
        val out = arrayOfNulls<Any?>(usedRows * usedCols)
        for (r in 0 until usedRows) for (c in 0 until usedCols) {
            out[r * usedCols + c] = try {
                f(args.map { v ->
                    if (v !is Grid) return@map v
                    val gr = if (v.rows == 1) 0 else r
                    val gc = if (v.cols == 1) 0 else c
                    if (gr >= v.rows || gc >= v.cols) FormulaError.NA else v.get(gr, gc)
                })
            } catch (e: Fail) {
                e.error
            }
        }
        return ArrayGrid(rows, cols, usedRows, usedCols, out)
    }

    private val NUMBER = Regex("""[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?""")

    /** The number a text is, or null. */
    fun parse(s: String): Double? {
        val t = s.trim()
        if (t.isEmpty() || t.length > 40) return null
        val percent = t.endsWith('%')
        val body = if (percent) t.dropLast(1).trim() else t
        if (!NUMBER.matches(body)) return null
        return body.toDouble().let { if (percent) it / 100 else it }
    }

    fun number(v: Any?): Double = when (v) {
        null -> 0.0
        is Double -> v
        is Boolean -> if (v) 1.0 else 0.0
        is String -> parse(v) ?: throw Fail(FormulaError.VALUE)
        is FormulaError -> throw Fail(v)
        else -> throw Fail(FormulaError.VALUE)
    }

    fun text(v: Any?): String = when (v) {
        null -> ""
        is String -> v
        is Boolean -> if (v) "TRUE" else "FALSE"
        is Double -> plain(v)
        is FormulaError -> throw Fail(v)
        else -> throw Fail(FormulaError.VALUE)
    }

    /** A number as text joined to other text: up to 15 digits. */
    private fun plain(v: Double): String {
        if (v == 0.0) return "0"
        if (v.isNaN() || v.isInfinite()) throw Fail(FormulaError.NUM)
        if (abs(v) < 1e15 && v == Math.rint(v)) return v.toLong().toString()
        val d = java.math.BigDecimal(v).round(java.math.MathContext(15)).stripTrailingZeros()
        if (abs(v) in 1e-9..1e21) return d.toPlainString()
        val exp = d.precision() - d.scale() - 1
        return d.movePointLeft(exp).stripTrailingZeros().toPlainString() + "E" + (if (exp < 0) "-" else "+") + abs(exp).toString().padStart(2, '0')
    }

    fun truth(v: Any?): Boolean = when (v) {
        null -> false
        is Boolean -> v
        is Double -> v != 0.0
        is String -> when (v.uppercase()) {
            "TRUE" -> true
            "FALSE" -> false
            else -> throw Fail(FormulaError.VALUE)
        }
        is FormulaError -> throw Fail(v)
        else -> throw Fail(FormulaError.VALUE)
    }

    fun power(p: Double, q: Double): Double = when {
        p == 0.0 && q == 0.0 -> throw Fail(FormulaError.NUM)
        p == 0.0 && q < 0 -> throw Fail(FormulaError.DIV0)
        else -> p.pow(q).also { if (it.isNaN() || it.isInfinite()) throw Fail(FormulaError.NUM) }
    }

    /** Numbers come before text, and text, whose case does not count, before FALSE and TRUE. A blank is like what it is compared with. */
    fun compare(x: Any?, y: Any?): Int {
        fun blank(other: Any?): Any = when (other) {
            is String -> ""
            is Boolean -> false
            else -> 0.0
        }
        fun rank(v: Any) = when (v) {
            is Double -> 0
            is String -> 1
            else -> 2
        }
        val a = x ?: blank(y)
        val b = y ?: blank(x)
        if (rank(a) != rank(b)) return rank(a).compareTo(rank(b))
        return when (a) {
            is Double -> {
                val d = b as Double
                if (a == d || abs(a - d) < max(abs(a), abs(d)) * 1e-15) 0 else a.compareTo(d)
            }
            is String -> a.lowercase().compareTo((b as String).lowercase())
            else -> (a as Boolean).compareTo(b as Boolean)
        }
    }
}

/** Finds the sheets and names a formula mentions. */
internal interface FormulaScope {
    /** The names of all sheets as the workbook has them in order, charts and hidden ones too. */
    val tabs: List<String>

    /** Where in [tabs] a sheet is. */
    fun tab(sheet: Int): Int

    /** Index of a sheet, or -1. */
    fun sheet(name: String): Int

    /** What a name stands for on [sheet], as a formula without `=`; null when there is no such name. */
    fun name(name: String, sheet: Int): String?

    /** The table of that name, or null. */
    fun table(name: String): FormulaTable?

    /** The table a cell is in, or null. */
    fun tableAt(sheet: Int, row: Int, col: Int): FormulaTable?
}

/**
 * Reads formulas. [typed] ones are the user's: a function or name nobody knows is then an error, while in a
 * formula of the file it may be one of a macro, whose value cannot be known.
 */
internal class FormulaParser private constructor(
    private val s: String,
    private val scope: FormulaScope,
    private val sheet: Int,
    private val row: Int,
    private val col: Int,
    private val typed: Boolean,
    private val found: Found,
    private val nested: Int,
) {
    private class Found {
        /** The areas read, and how many times each is mentioned. */
        val areas = LinkedHashMap<CellArea, Int>()
        var volatile = false
        var usesPlace = false
        var subtotal = false
        var names = false
        var finds = false
        var array = false

        /** The defined names being read, each inside the one before, with the number of LAMBDAs around it. */
        val reading = ArrayList<Name>()
        var lambdas = 0
    }

    private class Name(val name: String, val sheet: Int, val lambdas: Int) {
        val itself = Formula.Itself()
    }

    private class Unreadable : RuntimeException(null, null, false, false)

    private var i = 0
    private var depth = 0

    /** The names that the LETs and LAMBDAs around this place have given, and what they stand for. */
    private val variables = ArrayList<Pair<String, Formula.Node>>()

    private fun space() {
        while (i < s.length && s[i].isWhitespace()) i++
    }

    private fun eat(t: String): Boolean {
        space()
        if (!s.startsWith(t, i)) return false
        i += t.length
        return true
    }

    private fun whole(): Formula.Node {
        val n = comparison()
        space()
        if (i < s.length) throw Unreadable()
        return n
    }

    private fun comparison(): Formula.Node {
        if (++depth > MAX_DEPTH) throw Unreadable()
        var n = joined()
        while (true) {
            val op = COMPARISONS.firstOrNull { eat(it) } ?: break
            n = Formula.Binary(op, n, joined())
        }
        depth--
        return n
    }

    private fun joined(): Formula.Node {
        var n = sum()
        while (eat("&")) n = Formula.Binary("&", n, sum())
        return n
    }

    private fun sum(): Formula.Node {
        var n = product()
        while (true) {
            n = if (eat("+")) Formula.Binary("+", n, product()) else if (eat("-")) Formula.Binary("-", n, product()) else return n
        }
    }

    private fun product(): Formula.Node {
        var n = power()
        while (true) {
            n = if (eat("*")) Formula.Binary("*", n, power()) else if (eat("/")) Formula.Binary("/", n, power()) else return n
        }
    }

    private fun power(): Formula.Node {
        var n = signed()
        while (eat("^")) n = Formula.Binary("^", n, signed())
        return n
    }

    private fun signed(): Formula.Node {
        val signs = StringBuilder()
        while (true) if (eat("-")) signs.append('-') else if (eat("+")) signs.append('+') else break
        if (signs.length > MAX_DEPTH) throw Unreadable()
        var n = primary()
        while ((n is Formula.Reference || n is Formula.Call || n is Formula.Span || n is Formula.Variable || n is Formula.Invoke || n is Formula.Unknown) && eat(":")) {
            space()
            // "A1:Sheet2!B2" is no reference.
            if (s.getOrElse(i + peekWord().length) { ' ' } == '!') throw Unreadable()
            val end = primary()
            // Only where the two are matters.
            for (x in listOf(n, end)) forget(if (x is Formula.Call && x.name == "INDEX") x.args[0] else x)
            found.volatile = true
            found.finds = true
            n = Formula.Span(n, end)
        }
        while (eat("%")) n = Formula.Unary('%', n)
        for (op in signs.reversed()) n = Formula.Unary(op, n)
        return n
    }

    private fun primary(): Formula.Node {
        var n = operand()
        // A function that is a value.
        while (i < s.length && s[i] == '(') {
            i++
            n = Formula.Invoke(n, arguments())
        }
        // All that the formula in the cell fills.
        if (n is Formula.Reference && n.area.single && i < s.length && s[i] == '#') {
            i++
            return Formula.Spilled(n.area)
        }
        return n
    }

    private fun operand(): Formula.Node {
        space()
        if (i >= s.length) throw Unreadable()
        val c = s[i]
        return when {
            c == '(' -> {
                i++
                comparison().also { if (!eat(")")) throw Unreadable() }
            }
            c == '"' -> Formula.Constant(string())
            c == '{' -> array()
            c == '#' -> Formula.Constant(error()).also { if (i < s.length && s[i] == '#') i++ }
            c == '@' -> {
                i++
                found.usesPlace = true
                Formula.Single(primary())
            }
            c in '0'..'9' || c == '.' -> {
                val rows = FormulaText.part(peekWord())
                if (rows != null && FormulaText.secondEnd(s, i + peekWord().length, rows) > 0) reference(sheet) else Formula.Constant(number())
            }
            c == '\'' -> {
                val e = FormulaText.quoteEnd(s, i)
                if (e >= s.length || s[e] != '!') throw Unreadable()
                prefixed(e)
            }
            c == '[' -> {
                val from = i
                val own = scope.tableAt(sheet, row, col)
                i = FormulaText.bracketEnd(s, i)
                val e = i + peekWord().length
                val other = e < s.length && s[e] == '!'
                i = from
                if (other) prefixed(e) else table(own)
            }
            FormulaText.isWordChar(c) -> word()
            else -> throw Unreadable()
        }
    }

    private fun peekWord(): String {
        var e = i
        while (e < s.length && FormulaText.isWordChar(s[e])) e++
        return s.substring(i, e)
    }

    private fun string(): String {
        val e = FormulaText.quoteEnd(s, i)
        if (e - i < 2 || s[e - 1] != '"') throw Unreadable()
        return s.substring(i + 1, e - 1).replace("\"\"", "\"").also { i = e }
    }

    private fun number(): Double {
        val m = NUMBER.matchAt(s, i) ?: throw Unreadable()
        i = m.range.last + 1
        if (i < s.length && FormulaText.isWordChar(s[i])) throw Unreadable()
        return m.value.toDouble()
    }

    private fun error(): FormulaError {
        val e = FormulaError.entries.firstOrNull { s.startsWith(it.code, i, ignoreCase = true) } ?: throw Unreadable()
        i += e.code.length
        return e
    }

    /** {1,2;3,4} */
    private fun array(): Formula.Node {
        i++
        val rows = ArrayList<List<Any?>>()
        var line = ArrayList<Any?>()
        while (true) {
            space()
            val sign = if (eat("-")) -1 else 1
            space()
            if (i >= s.length) throw Unreadable()
            line.add(
                when {
                    s[i] == '"' -> string()
                    s[i] == '#' -> error()
                    s[i] in '0'..'9' || s[i] == '.' -> number() * sign
                    else -> when (peekWord().uppercase()) {
                        "TRUE" -> true
                        "FALSE" -> false
                        else -> throw Unreadable()
                    }.also { i += peekWord().length }
                },
            )
            if (eat(",")) continue
            rows.add(line)
            line = ArrayList()
            if (eat(";")) continue
            if (eat("}")) break
            throw Unreadable()
        }
        val cols = rows[0].size
        if (rows.any { it.size != cols }) throw Unreadable()
        return Formula.Constant(ArrayGrid(rows.size, cols, rows.size, cols, rows.flatten().toTypedArray()))
    }

    /** A reference, or a name, of the sheet whose name ends before the mark at [mark]. */
    private fun prefixed(mark: Int): Formula.Node {
        val name = FormulaText.sheetName(s.substring(i, mark + 1))
        i = mark + 1
        if ('[' in name) {
            // Another workbook, whose cells do not change here.
            if (i < s.length && s[i] == '#') error() else {
                val a = FormulaText.part(peekWord())
                i = a?.let { FormulaText.secondEnd(s, i + peekWord().length, it) }?.takeIf { it > 0 } ?: (i + peekWord().length)
            }
            return Formula.Unknown
        }
        val index = scope.sheet(name)
        // "Sheet1:Sheet3!A1" is of more than one sheet.
        if (index < 0 && ':' in name) throw Unreadable()
        if (i < s.length && s[i] == '#') return Formula.Constant(error())
        val node = reference(index)
        return if (index < 0) Formula.Constant(FormulaError.REF) else node
    }

    private fun word(): Formula.Node {
        val word = peekWord()
        val e = i + word.length
        val next = s.getOrElse(e) { ' ' }
        if (next == '!') return prefixed(e)
        if (next == '[') {
            i = e
            return table(scope.table(word))
        }
        val variable = variable(word, e)
        if (next == '(') {
            if (FormulaFunctions.knows(functionName(word)) || (variable == null && scope.name(word, sheet) == null)) {
                i = e + 1
                return call(word)
            }
            // It stands for a function.
            if (variable == null) return reference(sheet)
        }
        if (variable == null) return reference(sheet)
        i = e
        return if (variable is Formula.Reference) area(variable.area) else variable
    }

    /** What the word that ends at [end] stands for by a LET. In A:B the words are columns, whatever names there are. */
    private fun variable(word: String, end: Int): Formula.Node? {
        if (variables.isEmpty()) return null
        val a = FormulaText.part(word)
        if (a != null && FormulaText.secondEnd(s, end, a) > 0) return null
        val name = FormulaText.variableName(word)
        return variables.lastOrNull { it.first.equals(name, ignoreCase = true) }?.second
    }

    /** What follows `LET(`: names, each with its value, and what to work out with them. */
    private fun let(): Formula.Node {
        val outside = variables.size
        val own = ArrayList<Formula.Variable>()
        while (true) {
            space()
            val name = FormulaText.variableName(peekWord())
            val from = i
            i += peekWord().length
            if (!eat(",")) {
                i = from
                break
            }
            if (!FormulaText.isVariable(name) || (outside until variables.size).any { variables[it].first.equals(name, ignoreCase = true) }) throw Unreadable()
            space()
            val value = if (s.getOrElse(i) { ' ' } == ',') Formula.Constant(null) else comparison()
            if (!eat(",")) throw Unreadable()
            // It is read where the name is used.
            forget(value)
            variables.add(name to if (value is Formula.Reference || value is Formula.Constant || value === Formula.Unknown) value else Formula.Variable(value).also { own.add(it) })
        }
        if (variables.size == outside) throw Unreadable()
        val body = comparison()
        if (!eat(")")) throw Unreadable()
        while (variables.size > outside) variables.removeAt(variables.size - 1)
        return if (own.isEmpty()) body else Formula.Let(own, body)
    }

    /** What follows `LAMBDA(`: names for what it will be called with, and what to work out with them. */
    private fun lambda(): Formula.Node {
        val outside = variables.size
        val own = ArrayList<Formula.Variable>()
        var required = 0
        found.lambdas++
        while (true) {
            space()
            val from = i
            val optional = s.getOrNull(i) == '['
            i = if (optional) FormulaText.bracketEnd(s, i) else i + peekWord().length
            val word = if (optional) s.substring(from + 1, max(from + 1, i - 1)).trim() else s.substring(from, i)
            if (!eat(",")) {
                i = from
                break
            }
            val name = FormulaText.variableName(word)
            if (!FormulaText.isParameter(name) || (outside until variables.size).any { variables[it].first.equals(name, ignoreCase = true) }) throw Unreadable()
            own.add(Formula.Variable(null))
            variables.add(name to own.last())
            if (!optional && !FormulaText.isOptional(word)) required = own.size
        }
        val body = comparison()
        if (!eat(")")) throw Unreadable()
        found.lambdas--
        while (variables.size > outside) variables.removeAt(variables.size - 1)
        return Formula.Lambda(own, required, body)
    }

    /** A cell, a range or a name at [i], on sheet [on]. */
    private fun reference(on: Int): Formula.Node {
        val word = peekWord()
        if (word.isEmpty()) throw Unreadable()
        val e = i + word.length
        val a = FormulaText.part(word)
        val end = if (a == null) 0 else FormulaText.secondEnd(s, e, a)
        if (a != null && end > 0) {
            if (s.getOrElse(end) { ' ' } == '!') throw Unreadable()
            val b = FormulaText.part(s.substring(e + 1, end))!!
            i = end
            return area(
                if (a.row < 0) CellArea(on, 0, min(a.col, b.col), SheetBuilder.MAX_ROWS - 1, max(a.col, b.col))
                else if (a.col < 0) CellArea(on, min(a.row, b.row), 0, max(a.row, b.row), SheetBuilder.MAX_COLS - 1)
                else CellArea(on, min(a.row, b.row), min(a.col, b.col), max(a.row, b.row), max(a.col, b.col)),
            )
        }
        i = e
        val next = s.getOrElse(e) { ' ' }
        if (next == '#' && (a == null || a.row < 0 || a.col < 0)) throw Unreadable()
        // The first of a range that a function ends, unless it is of sheets or tables.
        if (next == ':' && (a == null || a.row < 0 || a.col < 0) && scope.name(word, on) == null) throw Unreadable()
        if (a != null && a.row >= 0 && a.col >= 0) return area(CellArea(on, a.row, a.col, a.row, a.col))
        when (word.uppercase()) {
            "TRUE" -> return Formula.Constant(true)
            "FALSE" -> return Formula.Constant(false)
        }
        found.names = true
        val text = scope.name(word, on) ?: return scope.table(word)?.let { part(it, TablePart(emptySet(), null, null)) } ?: function(FormulaText.functionValue(word).uppercase())
        val at = if (on >= 0) on else sheet
        val same = found.reading.lastOrNull { it.sheet == at && it.name.equals(word, ignoreCase = true) }
        if (same != null) return if (found.lambdas > same.lambdas) same.itself else throw Unreadable()
        if (nested >= MAX_NAMES) throw Unreadable()
        val own = Name(word, at, found.lambdas)
        found.reading.add(own)
        // A name's relative references are as seen from A1.
        val moved = FormulaShifter.offsetRelative(text.removePrefix("="), row, col)
        return FormulaParser(moved, scope, at, row, col, typed, found, nested + 1).whole().also {
            own.itself.node = it
            found.reading.removeAt(found.reading.size - 1)
        }
    }

    /** The part in brackets at [i] of a table. */
    private fun table(table: FormulaTable?): Formula.Node {
        val e = FormulaText.bracketEnd(s, i)
        if (s[e - 1] != ']') throw Unreadable()
        val part = TablePart.parse(s.substring(i + 1, e - 1))
        if (table == null || part == null) throw Unreadable()
        i = e
        return part(table, part)
    }

    private fun part(table: FormulaTable, part: TablePart): Formula.Node {
        // Changes to the table change what is read, as with a name.
        found.names = true
        if (TablePart.Item.THIS_ROW in part.items) found.usesPlace = true
        return when (val cells = table.find(part, sheet, row)) {
            is CellArea -> area(cells)
            null -> throw Unreadable()
            else -> Formula.Constant(cells)
        }
    }

    private fun area(a: CellArea): Formula.Node {
        if (a.sheet >= 0) found.areas[a] = (found.areas[a] ?: 0) + 1
        return Formula.Reference(a)
    }

    /** Takes back that the cells of [node] are read, if it is a plain reference. */
    private fun forget(node: Formula.Node) {
        val a = (node as? Formula.Reference)?.area ?: return
        val times = found.areas[a] ?: return
        if (times == 1) found.areas.remove(a) else found.areas[a] = times - 1
    }

    private fun arguments(): ArrayList<Formula.Node> {
        val args = ArrayList<Formula.Node>()
        if (!eat(")")) {
            while (true) {
                space()
                val c = s.getOrElse(i) { ' ' }
                args.add(if (c == ',' || c == ')') Formula.Constant(null) else comparison())
                if (eat(",")) continue
                if (eat(")")) break
                throw Unreadable()
            }
        }
        return args
    }

    /** The function [name] itself, as something that can be called. */
    private fun function(name: String): Formula.Node {
        if (name in FormulaFunctions.ARGUMENTS) return Formula.Named(name).also { calls(name) }
        return if (typed && !FormulaFunctions.knows(name)) Formula.Constant(FormulaError.NAME) else Formula.Unknown
    }

    /** Notes what matters of [name] for when the formula is worked out again. */
    private fun calls(name: String) {
        if (name in VOLATILE) found.volatile = true
        if (name == "OFFSET" || name == "INDIRECT") found.finds = true
        if (name in FormulaArrays.NAMES) found.array = true
        if (name == "SUBTOTAL" || name == "AGGREGATE") found.subtotal = true
    }

    private fun functionName(word: String) = word.uppercase().removePrefix("_XLFN.").removePrefix("_XLWS.")

    private fun call(word: String): Formula.Node {
        val name = functionName(word)
        if (name == "LET") return let()
        if (name == "LAMBDA") return lambda()
        val args = arguments()
        if (name == "ISOMITTED") return if (args.size == 1) Formula.IsOmitted(args[0]) else throw Unreadable()
        calls(name)
        // As the operators # and @ are written in files.
        if (name == "ANCHORARRAY" && args.size == 1) {
            val a = args[0]
            return if (a is Formula.Reference && a.area.single) Formula.Spilled(a.area) else if (a is Formula.Constant) a else throw Unreadable()
        }
        if (name == "SINGLE" && args.size == 1) {
            found.usesPlace = true
            return Formula.Single(args[0])
        }
        if (name in PLACED && args.isEmpty()) found.usesPlace = true
        val counts = FormulaFunctions.ARGUMENTS[name]
            ?: return if (typed && name !in FormulaFunctions.NOT_SUPPORTED && !word.contains("_xl", ignoreCase = true)) Formula.Constant(FormulaError.NAME) else Formula.Unknown
        if (args.size !in counts) throw Unreadable()
        // These do not read the cells they are about: OFFSET, for one, is often given its own.
        if (name in UNREAD && args.isNotEmpty()) forget(args[0])
        if ((name == "SUMIF" || name == "AVERAGEIF") && args.size == 3) {
            // The cells added up start where the third argument does, and are as many as the first has.
            val test = (args[0] as? Formula.Reference)?.area
            val sum = (args[2] as? Formula.Reference)?.area
            if (test != null && sum != null) {
                args[2] = area(
                    CellArea(
                        sum.sheet, sum.r0, sum.c0,
                        min(sum.r0 + test.r1 - test.r0, SheetBuilder.MAX_ROWS - 1), min(sum.c0 + test.c1 - test.c0, SheetBuilder.MAX_COLS - 1),
                    ),
                )
            }
        }
        return Formula.Call(name, args)
    }

    companion object {
        private const val MAX_DEPTH = 100
        private const val MAX_NAMES = 20
        private val COMPARISONS = listOf("<>", "<=", ">=", "=", "<", ">")
        private val NUMBER = Regex("""(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?""")
        private val VOLATILE = setOf("TODAY", "NOW", "RAND", "RANDBETWEEN", "RANDARRAY", "OFFSET", "INDIRECT", "CELL", "INFO", "ISFORMULA", "FORMULATEXT")
        private val UNREAD = setOf("OFFSET", "ISREF", "SHEET", "SHEETS", "ISFORMULA", "FORMULATEXT")
        private val PLACED = setOf("ROW", "COLUMN")

        /** Parses [formula], starting with `=`, of the cell at ([row], [col]) of [sheet]. */
        fun parse(formula: String, scope: FormulaScope, sheet: Int, row: Int, col: Int, typed: Boolean): Formula {
            val found = Found()
            val root = try {
                FormulaParser(formula.substring(1), scope, sheet, row, col, typed, found, 0).whole()
            } catch (_: Unreadable) {
                // What it reads is not known either, so any change may be one to it.
                found.volatile = true
                found.finds = true
                Formula.Unknown
            }
            return Formula(root, found.areas.keys.toList(), found.volatile, found.usesPlace, found.subtotal, found.names, found.finds, found.array)
        }

        /** The cells that [text] refers to, for a formula at [at]: "B2", "'Tháng 1'!A:A" or a name. */
        fun reference(text: String, at: FormulaPlace): CellArea {
            val scope = at.run.scope
            val node = try {
                FormulaParser(text, scope, at.sheet, at.row, at.col, true, Found(), 0).whole()
            } catch (_: Unreadable) {
                // Another workbook.
                if ('[' in text && '!' in text) throw NoValue()
                null
            }
            if (node is Formula.Reference) return node.area
            if (node === Formula.Unknown) throw NoValue()
            throw Fail(FormulaError.REF)
        }

        private const val R1C1_ROW = """R(\[-?\d{1,7}]|\d{1,7})?"""
        private const val R1C1_COL = """C(\[-?\d{1,7}]|\d{1,7})?"""
        private val R1C1 = Regex("($R1C1_ROW)?($R1C1_COL)?", RegexOption.IGNORE_CASE)

        /** The same for a reference such as "R2C[-1]". */
        fun referenceR1C1(text: String, at: FormulaPlace): CellArea {
            val mark = text.lastIndexOf('!')
            var sheet = at.sheet
            if (mark >= 0) {
                val name = FormulaText.sheetName(text.substring(0, mark + 1).trim())
                if ('[' in name) throw NoValue()
                sheet = at.run.scope.sheet(name)
                if (sheet < 0) throw Fail(FormulaError.REF)
            }
            val body = text.substring(mark + 1).trim()
            val parts = body.split(':').map { R1C1.matchEntire(it.trim()) }
            if (body.isEmpty() || parts.size > 2 || parts.any { it == null || it.value.isEmpty() }) {
                // Names are taken here too, but not references of the other kind.
                if (':' in body || FormulaText.part(body) != null) throw Fail(FormulaError.REF)
                return reference(text, at)
            }
            /** What one part of the reference stands for, counted from 0; -1 when it has no such part. */
            fun place(m: MatchResult, group: Int, own: Int, count: Int): Int {
                if (m.groupValues[group].isEmpty()) return -1
                val n = m.groupValues[group + 1]
                val i = if (n.isEmpty()) own else if (n[0] == '[') own + n.substring(1, n.length - 1).toInt() else n.toInt() - 1
                return if (i in 0 until count) i else throw Fail(FormulaError.REF)
            }
            val rows = parts.map { place(it!!, 1, at.row, SheetBuilder.MAX_ROWS) }
            val cols = parts.map { place(it!!, 3, at.col, SheetBuilder.MAX_COLS) }
            if (rows.any { it < 0 } != rows.all { it < 0 } || cols.any { it < 0 } != cols.all { it < 0 }) throw Fail(FormulaError.REF)
            val allRows = rows[0] < 0
            val allCols = cols[0] < 0
            return CellArea(
                sheet,
                if (allRows) 0 else rows.min(), if (allCols) 0 else cols.min(),
                if (allRows) SheetBuilder.MAX_ROWS - 1 else rows.max(), if (allCols) SheetBuilder.MAX_COLS - 1 else cols.max(),
            )
        }
    }
}
