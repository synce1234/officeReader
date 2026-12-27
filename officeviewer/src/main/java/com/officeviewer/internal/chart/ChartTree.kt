package com.officeviewer.internal.chart

import com.officeviewer.model.ChartNode

/** Puts the rows of a treemap or sunburst chart together into branches. */
internal object ChartTree {

    private class Branch(val label: String, val color: Int, val row: Int, var own: Double = 0.0) {
        val children = ArrayList<Branch>()
        fun toNode(): ChartNode {
            val below = children.map { it.toNode() }.toMutableList()
            // A branch with an amount of its own shows that next to its children, without a name.
            if (own > 0 && below.isNotEmpty()) below.add(ChartNode("", own, color, row))
            return ChartNode(label, if (below.isEmpty()) own else below.sumOf { it.value }, color, row, below)
        }
    }

    /**
     * [levels] are the labels of the rows from the outermost level in. A label left empty is that of the row
     * above, unless the row has none further in: then the row ends there. [branchColor] gives the color of each
     * outermost branch by the order they first appear in, [rowColors] those of rows that have their own.
     */
    fun build(levels: List<List<String>>, values: List<Double?>, rowColors: Map<Int, Int>, branchColor: (Int) -> Int): List<ChartNode> {
        val roots = ArrayList<Branch>()
        val order = HashMap<String, Int>()
        var above = emptyList<String>()
        for (i in values.indices) {
            val path = path(levels.map { it.getOrNull(i)?.trim() ?: "" }, above)
            above = path
            val color = branchColor(order.getOrPut(path[0]) { order.size })
            // There is no room to draw nothing or less.
            val v = values[i]?.takeIf { it > 0 } ?: continue
            var siblings = roots
            for (label in path.dropLast(1)) {
                val branch = siblings.firstOrNull { it.label == label } ?: Branch(label, color, i).also { siblings.add(it) }
                siblings = branch.children
            }
            siblings.add(Branch(path.last(), rowColors[i] ?: color, i, v))
        }
        return roots.map { it.toNode() }
    }

    private fun path(labels: List<String>, above: List<String>): List<String> {
        val last = labels.indexOfLast { it.isNotEmpty() }
        if (last < 0) return above.dropLast(1) + ""
        val out = ArrayList<String>()
        var same = true
        for (d in 0..last) {
            if (labels[d].isNotEmpty()) {
                same = same && above.getOrNull(d) == labels[d]
                out.add(labels[d])
            } else if (same && d < above.size) {
                out.add(above[d])
            } else {
                same = false
            }
        }
        return out
    }
}
