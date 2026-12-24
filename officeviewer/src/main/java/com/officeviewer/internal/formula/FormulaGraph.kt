package com.officeviewer.internal.formula

/**
 * The formulas of a workbook and which cells each is worked out from, so that after a change only those that
 * depend on it are worked out again, each after all it depends on.
 */
internal class FormulaGraph {
    class Entry(val sheet: Int, val row: Int, val col: Int, val formula: Formula, val array: Boolean) {
        /** How many of the changed cells it reads have not been worked out yet. */
        var waits = 0
        var mark = 0
    }

    /** A range and the formulas that read it. These wait for the range as one, not for each of its cells. */
    private class Range(val area: CellArea) {
        val readers = ArrayList<Entry>(1)
        var waits = 0
        var mark = 0
    }

    private val entries = HashMap<Long, Entry>()

    /** Formulas reading a single cell, by the cell. */
    private val byCell = HashMap<Long, ArrayList<Entry>>()

    /** Formulas reading a range, by sheet and range. */
    private val byArea = HashMap<Int, LinkedHashMap<CellArea, Range>>()
    private var pass = 0

    val volatile = LinkedHashSet<Entry>()
    val all: Collection<Entry> get() = entries.values

    fun clear() {
        entries.clear()
        byCell.clear()
        byArea.clear()
        volatile.clear()
    }

    fun get(sheet: Int, row: Int, col: Int): Entry? = entries[key(sheet, row, col)]

    /** Puts a formula in a cell; null takes away the one there. */
    fun set(sheet: Int, row: Int, col: Int, formula: Formula?, array: Boolean = false) {
        val k = key(sheet, row, col)
        entries.remove(k)?.let { old ->
            volatile.remove(old)
            for (a in old.formula.areas) {
                if (a.single) byCell[key(a.sheet, a.r0, a.c0)]?.remove(old) else {
                    val list = byArea[a.sheet]?.get(a) ?: continue
                    list.readers.remove(old)
                    if (list.readers.isEmpty()) byArea[a.sheet]?.remove(a)
                }
            }
        }
        if (formula == null) return
        val e = Entry(sheet, row, col, formula, array)
        entries[k] = e
        if (formula.volatile) volatile.add(e)
        for (a in formula.areas) {
            if (a.single) byCell.getOrPut(key(a.sheet, a.r0, a.c0)) { ArrayList(1) }.add(e)
            else byArea.getOrPut(a.sheet) { LinkedHashMap() }.getOrPut(a) { Range(a) }.readers.add(e)
        }
    }

    private inline fun ranges(sheet: Int, row: Int, col: Int, each: (Range) -> Unit) {
        byArea[sheet]?.values?.forEach { if (it.area.contains(row, col)) each(it) }
    }

    /**
     * Has [work] work out the formulas in [changed] cells and all that depend on those cells, in order.
     * Formulas that depend on themselves go to [circular] instead.
     */
    fun recalculate(changed: Collection<LongArray>, work: (Entry) -> Unit, circular: (Entry) -> Unit) {
        val mark = ++pass
        val affected = ArrayList<Entry>()
        fun reach(e: Entry) {
            if (e.mark == mark) return
            e.mark = mark
            e.waits = 0
            affected.add(e)
        }
        for ((sheet, row, col) in changed) {
            val at = get(sheet.toInt(), row.toInt(), col.toInt())
            if (at != null) reach(at) else {
                byCell[key(sheet.toInt(), row.toInt(), col.toInt())]?.forEach { reach(it) }
                ranges(sheet.toInt(), row.toInt(), col.toInt()) { r -> r.readers.forEach { reach(it) } }
            }
        }
        volatile.forEach { reach(it) }
        var i = 0
        while (i < affected.size) {
            val e = affected[i++]
            byCell[key(e.sheet, e.row, e.col)]?.forEach {
                reach(it)
                it.waits++
            }
            ranges(e.sheet, e.row, e.col) { r ->
                if (r.mark != mark) {
                    r.mark = mark
                    r.waits = 0
                    for (it in r.readers) {
                        reach(it)
                        it.waits++
                    }
                }
                r.waits++
            }
        }

        val ready = ArrayDeque<Entry>()
        for (e in affected) if (e.waits == 0) ready.add(e)
        var left = affected.size
        fun free(e: Entry) {
            if (--e.waits == 0 && e.mark == mark) ready.add(e)
        }
        fun done(e: Entry) {
            byCell[key(e.sheet, e.row, e.col)]?.forEach { free(it) }
            ranges(e.sheet, e.row, e.col) { r -> if (--r.waits == 0) r.readers.forEach { free(it) } }
        }
        fun run() {
            while (ready.isNotEmpty()) {
                val e = ready.removeFirst()
                left--
                e.mark = -mark
                work(e)
                done(e)
            }
        }
        run()
        if (left == 0) return

        // What still waits is in a circle or comes after one.
        val circle = circles(affected.filter { it.mark == mark })
        for (e in circle) {
            left--
            e.mark = -mark
            circular(e)
        }
        for (e in circle) done(e)
        run()
    }

    /** Those of [waiting] that depend on themselves, by way of others or not (Tarjan's algorithm, without recursion). */
    private fun circles(waiting: List<Entry>): List<Entry> {
        class State(val node: Any, val index: Int) {
            var low = index
            var onStack = true
            var self = false
            val next = ArrayList<Any>()
            var i = 0
        }
        val states = HashMap<Any, State>()
        val stack = ArrayList<State>()
        val out = ArrayList<Entry>()
        val mark = waiting.first().mark
        fun enter(node: Any): State = State(node, states.size).also { s ->
            states[node] = s
            stack.add(s)
            if (node is Entry) {
                byCell[key(node.sheet, node.row, node.col)]?.forEach { if (it.mark == mark) s.next.add(it) }
                s.self = node in s.next
                ranges(node.sheet, node.row, node.col) { s.next.add(it) }
            } else {
                (node as Range).readers.forEach { if (it.mark == mark) s.next.add(it) }
            }
        }
        for (first in waiting) {
            if (first in states) continue
            val path = arrayListOf(enter(first))
            while (path.isNotEmpty()) {
                val s = path.last()
                if (s.i < s.next.size) {
                    val to = s.next[s.i++]
                    val t = states[to]
                    if (t == null) path.add(enter(to)) else if (t.onStack) s.low = minOf(s.low, t.index)
                    continue
                }
                path.removeAt(path.size - 1)
                path.lastOrNull()?.let { it.low = minOf(it.low, s.low) }
                if (s.low == s.index) {
                    val from = stack.indexOfLast { it === s }
                    val group = stack.subList(from, stack.size)
                    if (group.size > 1 || s.self) group.forEach { if (it.node is Entry) out.add(it.node) }
                    group.forEach { it.onStack = false }
                    group.clear()
                }
            }
        }
        return out
    }

    companion object {
        private fun key(sheet: Int, row: Int, col: Int): Long = (sheet.toLong() shl 40) or (row.toLong() shl 20) or col.toLong()
    }
}
