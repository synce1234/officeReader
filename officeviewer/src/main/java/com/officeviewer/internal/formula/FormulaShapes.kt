package com.officeviewer.internal.formula

import com.officeviewer.internal.formula.FormulaError.CALC
import com.officeviewer.internal.formula.FormulaError.NA
import com.officeviewer.internal.formula.FormulaError.NUM
import com.officeviewer.internal.formula.FormulaError.VALUE
import kotlin.math.abs
import kotlin.math.max

/** The functions that put arrays together, cut them and lay them out anew, such as VSTACK, TAKE and TOCOL. */
internal object FormulaShapes {
    /** How many arguments each takes. Formulas with one of these take whole ranges wherever they are. */
    val ARGUMENTS = mapOf(
        "VSTACK" to 1..255, "HSTACK" to 1..255, "TOROW" to 1..3, "TOCOL" to 1..3, "TAKE" to 2..3, "DROP" to 2..3, "EXPAND" to 2..4,
        "CHOOSECOLS" to 2..255, "CHOOSEROWS" to 2..255, "WRAPROWS" to 2..3, "WRAPCOLS" to 2..3,
    )

    /** The arrays one below the other; what narrower ones lack is #N/A. */
    fun stack(all: List<Grid>): Grid {
        val rows = all.sumOf { it.rows.toLong() }
        val cols = all.maxOf { it.cols }
        if (rows * cols > FormulaArrays.MAX_CELLS) throw NoValue()
        val starts = all.runningFold(0) { n, g -> n + g.rows }
        val from = IntArray(rows.toInt())
        all.forEachIndexed { i, g -> from.fill(i, starts[i], starts[i] + g.rows) }
        return FormulaArrays.build(rows.toInt(), cols) { r, c -> all[from[r]].let { g -> if (c < g.cols) g.get(r - starts[from[r]], c) else NA } }
    }

    /** The first [count] rows or columns of [size], or the last when it is below zero; all but those if [drop]. */
    private fun kept(count: Double?, size: Int, drop: Boolean): IntRange {
        if (count == null) return 0 until size
        val n = minOf(abs(count), size.toDouble()).toInt()
        val left = if (drop) size - n else n
        if (left == 0) throw Fail(CALC)
        return if ((count > 0) != drop) 0 until left else size - left until size
    }

    fun cut(g: Grid, rows: Double?, cols: Double?, drop: Boolean): Grid {
        val r = kept(rows, g.rows, drop)
        val c = kept(cols, g.cols, drop)
        // Of cells what is left is still a reference.
        if (g is AreaGrid) return g.part(r.first, c.first, r.last, c.last)
        return FormulaArrays.build(r.last - r.first + 1, c.last - c.first + 1) { i, k -> g.get(r.first + i, c.first + k) }
    }

    /** The values of [g] below each other. [ignore] leaves out blank cells (1), errors (2) or both (3). */
    fun toCol(g: Grid, ignore: Int, byCol: Boolean): Grid {
        if (ignore !in 0..3) throw Fail(VALUE)
        val noBlanks = ignore % 2 == 1
        // Past the cells in use there are only blank ones.
        val rows = if (noBlanks) g.usedRows else g.rows
        val cols = if (noBlanks) g.usedCols else g.cols
        val out = ArrayList<Any?>()
        fun add(v: Any?) {
            if ((v == null && noBlanks) || (v is FormulaError && ignore >= 2)) return
            if (out.size >= FormulaArrays.MAX_CELLS) throw NoValue()
            out.add(v)
        }
        if (byCol) for (c in 0 until cols) for (r in 0 until rows) add(g.get(r, c))
        else for (r in 0 until rows) for (c in 0 until cols) add(g.get(r, c))
        if (out.isEmpty()) throw Fail(CALC)
        return ArrayGrid(out.size, 1, out.size, 1, out.toTypedArray())
    }

    /** The rows of [g] with these numbers, counted from the end below zero. */
    fun chooseRows(g: Grid, numbers: List<Double>): Grid {
        val rows = numbers.map { n -> if (n == 0.0 || abs(n) > g.rows) throw Fail(VALUE) else if (n > 0) n.toInt() - 1 else g.rows + n.toInt() }
        return FormulaArrays.build(rows.size, g.cols, usedCols = g.usedCols) { r, c -> g.get(rows[r], c) }
    }

    /** The values of a row or column [g] in rows of [width]; [pad] fills up the last. */
    fun wrapRows(g: Grid, width: Double, pad: Any?): Grid {
        if (g.rows > 1 && g.cols > 1) throw Fail(VALUE)
        if (width < 1) throw Fail(NUM)
        if (width > FormulaArrays.MAX_CELLS) throw NoValue()
        val count = max(g.rows, g.cols)
        val cols = width.toInt()
        return FormulaArrays.build((count - 1) / cols + 1, cols) { r, c ->
            val i = r * cols + c
            if (i >= count) pad else if (g.rows == 1) g.get(0, i) else g.get(i, 0)
        }
    }

    fun expand(g: Grid, rows: Double?, cols: Double?, pad: Any?): Grid {
        fun size(n: Double?, now: Int) = if (n == null) now else if (n < now) throw Fail(VALUE) else if (n > FormulaArrays.MAX_CELLS) throw NoValue() else n.toInt()
        return FormulaArrays.build(size(rows, g.rows), size(cols, g.cols)) { r, c -> if (r < g.rows && c < g.cols) g.get(r, c) else pad }
    }
}
