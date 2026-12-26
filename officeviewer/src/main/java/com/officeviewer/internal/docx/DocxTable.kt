package com.officeviewer.internal.docx

import com.officeviewer.internal.docx.DocxTextPatcher.W_NS
import com.officeviewer.internal.edit.XmlDom
import com.officeviewer.model.VMerge
import org.w3c.dom.Attr
import org.w3c.dom.Element
import org.w3c.dom.Node
import kotlin.math.roundToInt

/**
 * Adds and removes rows and columns of the table [tbl], which is changed in place. Cells are found by the
 * columns of the table's grid they take up, so merged cells grow, shrink or stay whole as in Word.
 */
internal class DocxTable(private val tbl: Element) {

    /** A cell from grid column [start] on, [span] columns wide. */
    class Cell(val el: Element, val start: Int, val span: Int, val merge: VMerge) {
        val end get() = start + span
    }

    /** A row whose cells start after [before] grid columns and leave [after] at its end. */
    class Row(val el: Element, val before: Int, val cells: List<Cell>, val after: Int) {
        val end get() = cells.lastOrNull()?.end ?: before
        fun startingAt(column: Int) = cells.firstOrNull { it.start == column }
    }

    val rows: List<Row> get() = parts(tbl, "tr").map { tr ->
        val pr = XmlDom.firstChild(tr, "trPr")
        val before = number(pr, "gridBefore")
        var at = before
        val cells = parts(tr, "tc").map { tc ->
            val tcPr = XmlDom.firstChild(tc, "tcPr")
            val merge = tcPr?.let { XmlDom.firstChild(it, "vMerge") }
            val kind = if (merge == null) VMerge.NONE else if (attr(merge, "val") == "restart") VMerge.RESTART else VMerge.CONTINUE
            Cell(tc, at, number(tcPr, "gridSpan").coerceAtLeast(1), kind).also { at = it.end }
        }
        Row(tr, before, cells, number(pr, "gridAfter"))
    }

    // ------------------------------------------------------------------ rows

    /** Adds an empty row above or [below] the cell [tc], shaped like the row there; returns its cell in that column. */
    fun insertRow(tc: Element, below: Boolean, by: Reviser? = null): Element? {
        val all = rows
        var r = all.indexOfFirst { row -> row.cells.any { it.el === tc } }
        val cell = all.getOrNull(r)?.cells?.first { it.el === tc } ?: return null
        // Below a merged cell is below all the rows it goes over.
        if (below && cell.merge != VMerge.NONE) while (all.getOrNull(r + 1)?.startingAt(cell.start)?.merge == VMerge.CONTINUE) r++
        val like = all[r]
        if (inLocked(like.el)) return null
        val following = if (below) all.getOrNull(r + 1) else like
        val tr = like.el.cloneNode(false) as Element
        withoutIds(tr)
        for (name in listOf("tblPrEx", "trPr")) XmlDom.firstChild(like.el, name)?.let { tr.appendChild(cleaned(it)) }
        // Only the rows at the top of a table are repeated on each page.
        if (below && following?.el?.let { XmlDom.firstChild(it, "trPr") }?.let { XmlDom.firstChild(it, "tblHeader") } == null) {
            XmlDom.firstChild(tr, "trPr")?.let { XmlDom.removeChildren(it, "tblHeader") }
        }
        var out: Element? = null
        for (c in like.cells) {
            val new = emptyCell(c.el)
            // A merged cell the new row cuts through goes on over it.
            setMerge(new, if (following?.startingAt(c.start)?.merge == VMerge.CONTINUE) VMerge.CONTINUE else VMerge.NONE)
            // In a column that was added or deleted, the new cell was too.
            XmlDom.firstChild(c.el, "tcPr")?.let { pr -> XmlDom.childElements(pr).firstOrNull { XmlDom.localNameOf(it).let { n -> n == "cellIns" || n == "cellDel" } } }
                ?.let { properties(new).appendChild(it.cloneNode(true)) }
            tr.appendChild(new)
            if (c.start == cell.start) out = new
        }
        if (by != null) {
            markRow(tr, "ins", by)
            for (p in paragraphs(tr)) DocxRevisions.setMark(p, "ins", by)
        }
        val place = outermost(like.el, tbl, below)
        place.parentNode.insertBefore(tr, if (below) place.nextSibling else place)
        return out
    }

    /** Takes out the row of the cell [tc]; false when it holds what may not go. */
    fun deleteRow(tc: Element): Boolean = rowOf(tc)?.let { takeOut(it.el) } == true

    private fun rowOf(tc: Element) = rows.firstOrNull { row -> row.cells.any { it.el === tc } }

    private fun takeOut(tr: Element): Boolean {
        val all = rows
        val r = all.indexOfFirst { it.el === tr }
        val row = all.getOrNull(r) ?: return false
        if (!canGo(row.el)) return false
        for (c in row.cells) {
            if (c.merge != VMerge.RESTART) continue
            // The merged cell that starts here now starts a row further down, with what it holds.
            val next = all.getOrNull(r + 1)?.startingAt(c.start)?.takeIf { it.merge == VMerge.CONTINUE } ?: continue
            for (e in XmlDom.childElements(next.el)) if (XmlDom.localNameOf(e) != "tcPr") next.el.removeChild(e)
            for (e in XmlDom.childElements(c.el)) if (XmlDom.localNameOf(e) != "tcPr") next.el.appendChild(e)
            setMerge(next.el, if (all.getOrNull(r + 2)?.startingAt(c.start)?.merge == VMerge.CONTINUE) VMerge.RESTART else VMerge.NONE)
        }
        remove(row.el, tbl)
        return true
    }

    // ------------------------------------------------------------------ columns

    /**
     * Adds an empty column to the left or [right] of the cell [tc]; returns its cell in that row. The table
     * stays as wide as it was: all columns give way in proportion.
     */
    fun insertColumn(tc: Element, right: Boolean, by: Reviser? = null): Element? {
        val all = rows
        val cell = all.firstNotNullOfOrNull { row -> row.cells.firstOrNull { it.el === tc } } ?: return null
        if (all.any { row -> row.cells.any { inLocked(it.el) } }) return null
        val grid = grid(all)
        if (grid.size >= MAX_COLUMNS) return null
        val at = if (right) cell.end else cell.start
        val width = width(grid[if (right) at - 1 else at])
        val total = grid.sumOf { width(it) }
        fun gridWidth(c: Cell) = (c.start until c.end).sumOf { width(grid[it]) }

        var out: Element? = null
        val added = ArrayList<Element>()
        for (row in all) {
            if (row.cells.isEmpty()) continue
            val across = row.cells.firstOrNull { it.start < at && at < it.end }
            when {
                at < row.before -> widen(row.el, "gridBefore", "wBefore", row.before, width)
                across != null -> {
                    val pr = properties(across.el)
                    setSpan(pr, across.span + 1)
                    scale(XmlDom.firstChild(pr, "tcW"), 1f + width.toFloat() / gridWidth(across).coerceAtLeast(1))
                }
                at > row.end -> if (at <= row.end + row.after) widen(row.el, "gridAfter", "wAfter", row.after, width)
                else -> {
                    val beside = row.cells.firstOrNull { if (right) it.end == at else it.start == at }
                    val like = beside ?: row.cells.first { if (right) it.start == at else it.end == at }
                    val new = emptyCell(like.el)
                    val pr = properties(new)
                    setSpan(pr, 1)
                    // Next to a merged cell the new ones are merged as well; a row that ends early has another neighbour.
                    if (beside == null) setMerge(new, VMerge.NONE)
                    scale(XmlDom.firstChild(pr, "tcW"), width.toFloat() / gridWidth(like).coerceAtLeast(1))
                    val after = like.end == at
                    val place = outermost(like.el, row.el, after)
                    place.parentNode.insertBefore(new, if (after) place.nextSibling else place)
                    if (like.el === tc) out = new
                    added.add(new)
                }
            }
        }
        val column = DocxTextPatcher.create(tbl, "gridCol")
        column.setAttributeNS(W_NS, name(tbl, "w"), width.toString())
        if (at < grid.size) grid[at].parentNode.insertBefore(column, grid[at]) else grid.last().let { it.parentNode.insertBefore(column, it.nextSibling) }

        resize(grid + column, total.toFloat() / (total + width).coerceAtLeast(1))
        if (by != null) for (c in added) {
            markCell(c, "cellIns", by)
            for (p in paragraphs(c)) DocxRevisions.setMark(p, "ins", by)
        }
        return out
    }

    /** Makes all columns [factor] times as wide. */
    private fun resize(grid: List<Element>, factor: Float) {
        for (g in grid) g.setAttributeNS(W_NS, name(tbl, "w"), (width(g) * factor).roundToInt().toString())
        for (row in rows) {
            for (c in row.cells) scale(XmlDom.firstChild(c.el, "tcPr")?.let { XmlDom.firstChild(it, "tcW") }, factor)
            XmlDom.firstChild(row.el, "trPr")?.let { pr -> for (n in listOf("wBefore", "wAfter")) scale(XmlDom.firstChild(pr, n), factor) }
        }
    }

    /** Takes out the grid columns of the cell [tc]; wider cells over them get narrower. False when they hold what may not go. */
    fun deleteColumn(tc: Element): Boolean {
        val all = rows
        val cell = all.firstNotNullOfOrNull { row -> row.cells.firstOrNull { it.el === tc } } ?: return false
        return takeOut(cell.start, cell.end, keepWidth = false)
    }

    /** Takes out the grid columns [from] until [to]; the others fill their place if the table is to [keepWidth]. */
    private fun takeOut(from: Int, to: Int, keepWidth: Boolean): Boolean {
        val all = rows
        fun gone(c: Cell) = c.start >= from && c.end <= to
        if (all.any { row -> row.cells.any { inLocked(it.el) || (gone(it) && !canGo(it.el)) } }) return false
        val grid = grid(all)
        val total = grid.sumOf { width(it) }
        fun taken(a: Int, b: Int) = (minOf(b, to) - maxOf(a, from)).coerceAtLeast(0)
        fun widthTaken(a: Int, b: Int) = (maxOf(a, from) until minOf(b, to, grid.size)).sumOf { width(grid[it]) }
        for (row in all) {
            if (row.cells.all { gone(it) }) {
                remove(row.el, tbl)
                continue
            }
            if (taken(0, row.before) > 0) widen(row.el, "gridBefore", "wBefore", row.before, -widthTaken(0, row.before), -taken(0, row.before))
            if (row.after > 0 && taken(row.end, row.end + row.after) > 0) {
                widen(row.el, "gridAfter", "wAfter", row.after, -widthTaken(row.end, row.end + row.after), -taken(row.end, row.end + row.after))
            }
            for (c in row.cells) {
                if (gone(c)) {
                    remove(c.el, row.el)
                } else if (taken(c.start, c.end) > 0) {
                    val pr = properties(c.el)
                    val whole = (c.start until c.end).sumOf { width(grid[it]) }.coerceAtLeast(1)
                    setSpan(pr, c.span - taken(c.start, c.end))
                    scale(XmlDom.firstChild(pr, "tcW"), 1f - widthTaken(c.start, c.end).toFloat() / whole)
                }
            }
        }
        for (i in from until minOf(to, grid.size)) grid[i].parentNode.removeChild(grid[i])
        val left = grid.filterIndexed { i, _ -> i !in from until to }
        val width = left.sumOf { width(it) }
        if (keepWidth && width > 0) resize(left, total.toFloat() / width)
        return true
    }

    // ------------------------------------------------------------------ tracked changes

    /**
     * Marks the row of the cell [tc] as deleted by [by]; one they added themselves just goes. False when
     * it holds what may not go, or is marked already.
     */
    fun markRowDeleted(tc: Element, by: Reviser): Boolean = rowOf(tc)?.let { markRowsDeleted(listOf(it), by) } == true

    /** [markRowDeleted] for all rows. */
    fun markAllDeleted(by: Reviser): Boolean = markRowsDeleted(rows, by)

    private fun markRowsDeleted(chosen: List<Row>, by: Reviser): Boolean {
        if (chosen.any { !canGo(it.el) }) return false
        var done = false
        val marked = HashSet<Element>()
        for (row in chosen) {
            if (rowMark(row.el, "ins")?.let { DocxRevisions.authorOf(it) } == by.author) {
                takeOut(row.el)
                done = true
            } else if (rowMark(row.el, "del") == null) {
                markRow(row.el, "del", by)
                marked.add(row.el)
                done = true
            }
        }
        val all = rows
        fun deleted(r: Int) = rowMark(all[r].el, "del") != null
        // What a merged cell holds stays as long as one of its rows does.
        for (r in all.indices) if (deleted(r)) for (c in all[r].cells) {
            var last = r
            while (c.merge != VMerge.NONE && all.getOrNull(last + 1)?.startingAt(c.start)?.merge == VMerge.CONTINUE) last++
            if ((r..last).all(::deleted) && (r..last).any { all[it].el in marked }) strike(c.el, by)
        }
        return done
    }

    /** [markRowDeleted] for the grid columns of the cell [tc]. */
    fun markColumnDeleted(tc: Element, by: Reviser): Boolean {
        val all = rows
        val cell = all.firstNotNullOfOrNull { row -> row.cells.firstOrNull { it.el === tc } } ?: return false
        if (all.any { row -> row.cells.any { inLocked(it.el) } }) return false
        val gone = all.flatMap { it.cells }.filter { it.start >= cell.start && it.end <= cell.end }
        if (gone.any { !canGo(it.el) } || gone.all { cellMark(it.el, "cellDel") != null }) return false
        // Columns they added themselves just go, also those a wider cell goes over.
        val own = gone.filter { c -> cellMark(c.el, "cellIns")?.let { DocxRevisions.authorOf(it) } == by.author }
        for ((from, to) in overlapping(own.map { it.start to it.end }).asReversed()) {
            if (gone.all { it.start < from || it.end > to || it in own }) takeOut(from, to, keepWidth = true)
        }
        val now = rows.flatMap { it.cells }
        val left = now.firstOrNull { it.el === tc } ?: return true
        for (c in now.filter { it.start >= left.start && it.end <= left.end }) if (cellMark(c.el, "cellDel") == null) {
            markCell(c.el, "cellDel", by)
            strike(c.el, by)
        }
        return true
    }

    /**
     * Accepts, or rejects, those of [chosen] that are changes of this table: its rows, cells and properties.
     * All rows may be gone afterwards. False when nothing could be done.
     */
    fun resolve(chosen: Set<Element>, accept: Boolean): Boolean {
        var done = false
        fun settle(mark: Element?): Boolean {
            if (mark == null || mark !in chosen) return false
            val pr = mark.parentNode as Element
            pr.removeChild(mark)
            DocxFormatChanges.dropEmpty(pr)
            done = true
            return true
        }
        for (row in rows) {
            settle(rowMark(row.el, if (accept) "ins" else "del"))
            for (c in row.cells) settle(cellMark(c.el, if (accept) "cellIns" else "cellDel"))
        }
        for (row in rows) if (rowMark(row.el, if (accept) "del" else "ins").let { it != null && it in chosen } && takeOut(row.el)) done = true

        var broken = false
        val locked = HashSet<Element>()
        while (true) {
            val going = rows.flatMap { it.cells }.filter { c -> cellMark(c.el, if (accept) "cellDel" else "cellIns").let { it != null && it in chosen && it !in locked } }
            // Cells over each other are of one column, however they are merged.
            val column = overlapping(going.map { it.start to it.end }).firstOrNull() ?: break
            val cells = going.filter { it.start >= column.first && it.end <= column.second }.map { it.el }
            val whole = rows.flatMap { it.cells }.all { it.start < column.first || it.end > column.second || cells.any { c -> c === it.el } }
            if (cells.any { !canGo(it) } || (whole && !takeOut(column.first, column.second, keepWidth = !accept))) {
                cells.forEach { c -> locked.add(cellMark(c, if (accept) "cellDel" else "cellIns")!!) }
                continue
            }
            if (!whole) {
                takeOut(cells)
                broken = true
            }
            done = true
        }

        for (pr in propertiesOfAll()) {
            val change = XmlDom.childElements(pr).firstOrNull { it in chosen && XmlDom.localNameOf(it) in PROPERTY_CHANGES } ?: continue
            if (XmlDom.localNameOf(change) == "tblGridChange") {
                val old = XmlDom.firstChild(change, "tblGrid")?.let { XmlDom.childElements(it, "gridCol") }.orEmpty()
                val now = XmlDom.childElements(pr, "gridCol")
                // Columns that were added or deleted since have no width there.
                if (!accept && old.size == now.size) for (i in now.indices) now[i].setAttributeNS(W_NS, name(tbl, "w"), attr(old[i], "w"))
                pr.removeChild(change)
            } else {
                DocxFormatChanges.resolve(change, accept)
                if (!accept) broken = true
            }
            done = true
        }
        if (broken) squareOff()
        return done
    }

    /** The elements whose last child may be a change of properties, in this table but not those in it. */
    private fun propertiesOfAll(): List<Element> =
        listOfNotNull(XmlDom.firstChild(tbl, "tblPr"), XmlDom.firstChild(tbl, "tblGrid")) + rows.flatMap { row ->
            listOfNotNull(XmlDom.firstChild(row.el, "tblPrEx"), XmlDom.firstChild(row.el, "trPr")) + row.cells.mapNotNull { XmlDom.firstChild(it.el, "tcPr") }
        }

    /** Takes [cells] out, which are not all there is of a column: those after them move up. */
    private fun takeOut(cells: List<Element>) {
        for (row in rows) {
            val gone = row.cells.filter { c -> cells.any { it === c.el } }
            if (gone.isEmpty()) continue
            if (gone.size == row.cells.size) remove(row.el, tbl) else for (c in gone) remove(c.el, row.el)
        }
    }

    /** Ends merged cells that have nothing above to go on from, and makes all rows end at the same column. */
    private fun squareOff() {
        var above: Row? = null
        for (row in rows) {
            for (c in row.cells) {
                if (c.merge != VMerge.CONTINUE) continue
                val from = above?.startingAt(c.start)
                if (from == null || from.span != c.span || from.merge == VMerge.NONE) setMerge(c.el, VMerge.NONE)
            }
            // Read again, with the merged cells as they are now.
            above = rows.first { it.el === row.el }
        }
        val all = rows
        val end = all.maxOfOrNull { it.end } ?: return
        for (row in all) {
            val pr = XmlDom.firstChild(row.el, "trPr") ?: if (row.end == end) continue else {
                DocxTextPatcher.create(tbl, "trPr").also { row.el.insertBefore(it, XmlDom.firstChild(row.el, "tblPrEx")?.nextSibling ?: row.el.firstChild) }
            }
            if (row.after == end - row.end) continue
            XmlDom.removeChildren(pr, "gridAfter")
            XmlDom.removeChildren(pr, "wAfter")
            if (row.end < end) {
                val e = DocxTextPatcher.create(tbl, "gridAfter")
                e.setAttributeNS(W_NS, name(tbl, "val"), (end - row.end).toString())
                pr.insertBefore(e, pr.firstChild)
            }
            DocxFormatChanges.dropEmpty(pr)
        }
        for (g in grid(rows).drop(end)) g.parentNode.removeChild(g)
    }

    private fun rowMark(tr: Element, name: String) = XmlDom.firstChild(tr, "trPr")?.let { XmlDom.firstChild(it, name) }

    private fun cellMark(tc: Element, name: String) = XmlDom.firstChild(tc, "tcPr")?.let { XmlDom.firstChild(it, name) }

    private fun markRow(tr: Element, name: String, by: Reviser) {
        val pr = XmlDom.firstChild(tr, "trPr")
            ?: DocxTextPatcher.create(tbl, "trPr").also { tr.insertBefore(it, XmlDom.firstChild(tr, "tblPrEx")?.nextSibling ?: tr.firstChild) }
        pr.insertBefore(DocxRevisions.change(tbl, name, by), XmlDom.firstChild(pr, "trPrChange"))
    }

    /** The schema has room for one mark in a cell. */
    private fun markCell(tc: Element, name: String, by: Reviser) {
        val pr = properties(tc)
        for (n in CELL_MARKS) XmlDom.removeChildren(pr, n)
        pr.insertBefore(DocxRevisions.change(tbl, name, by), XmlDom.firstChild(pr, "tcPrChange"))
    }

    /** Marks all that is in [e] as deleted. */
    private fun strike(e: Element, by: Reviser) {
        for (p in paragraphs(e)) {
            DocxRevisions.delete(p, 0, Int.MAX_VALUE, by)
            if (DocxRevisions.markChange(p, DocxRevisions.DELETED) == null) DocxRevisions.setMark(p, "del", by)
        }
    }

    private fun paragraphs(e: Element): List<Element> =
        XmlDom.childElements(e).flatMap { if (XmlDom.localNameOf(it) == "p") listOf(it) else paragraphs(it) }

    /** The cell shown at grid column [column] of row [r], or the nearest there is: a merged cell is that of its first row. */
    fun cellNear(r: Int, column: Int): Element? {
        val all = rows.filter { it.cells.isNotEmpty() }
        if (all.isEmpty()) return null
        var row = r.coerceIn(0, all.size - 1)
        val cell = all[row].cells.lastOrNull { it.start <= column } ?: all[row].cells.first()
        var shown = cell
        while (shown.merge == VMerge.CONTINUE && row > 0) shown = all[--row].startingAt(cell.start) ?: break
        return shown.el
    }

    // ------------------------------------------------------------------ parts of the table

    /** The rows of a table, or cells of a row, also those in content controls. */
    private fun parts(parent: Element, name: String): List<Element> = XmlDom.childElements(parent).flatMap { c ->
        when (XmlDom.localNameOf(c)) {
            name -> listOf(c)
            "sdt", "sdtContent", "customXml" -> parts(c, name)
            else -> emptyList()
        }
    }

    /** The table's grid columns, with those its cells take up that it does not name. */
    private fun grid(all: List<Row>): List<Element> {
        val grid = XmlDom.firstChild(tbl, "tblGrid") ?: DocxTextPatcher.create(tbl, "tblGrid").also { g ->
            val pr = XmlDom.firstChild(tbl, "tblPr")
            tbl.insertBefore(g, if (pr != null) pr.nextSibling else tbl.firstChild)
        }
        val columns = XmlDom.childElements(grid, "gridCol").toMutableList()
        val end = XmlDom.firstChild(grid, "tblGridChange")
        while (columns.size < all.maxOf { it.end + it.after }) {
            val i = columns.size
            val w = all.firstNotNullOfOrNull { row ->
                row.startingAt(i)?.takeIf { it.span == 1 }?.let { XmlDom.firstChild(it.el, "tcPr") }?.let { XmlDom.firstChild(it, "tcW") }
                    ?.takeIf { attr(it, "type") == "dxa" }?.let { attr(it, "w").toIntOrNull() }?.takeIf { it > 0 }
            }
            columns.add(
                DocxTextPatcher.create(tbl, "gridCol").also {
                    it.setAttributeNS(W_NS, name(tbl, "w"), (w ?: DEFAULT_WIDTH).toString())
                    grid.insertBefore(it, end)
                },
            )
        }
        return columns
    }

    private fun width(column: Element) = attr(column, "w").toFloatOrNull()?.toInt()?.coerceAtLeast(0) ?: 0

    /** A copy of cell [tc] with one empty paragraph that looks like its first. */
    private fun emptyCell(tc: Element): Element {
        val out = tc.cloneNode(false) as Element
        withoutIds(out)
        XmlDom.firstChild(tc, "tcPr")?.let { out.appendChild(cleaned(it)) }
        val p = DocxTextPatcher.create(tbl, "p")
        val first = firstParagraph(tc)
        val look = first?.let { XmlDom.firstChild(it, "pPr") }?.let { cleaned(it) }
        look?.let { p.appendChild(it) }
        // Text typed in it is to look like the text beside it, which often has its look from its runs alone.
        val run = first?.let { f -> XmlDom.childElements(f, "r").firstNotNullOfOrNull { XmlDom.firstChild(it, "rPr") } }
        if (run != null && look?.let { XmlDom.firstChild(it, "rPr") } == null) {
            val pr = look ?: DocxTextPatcher.create(tbl, "pPr").also { p.appendChild(it) }
            pr.appendChild(cleaned(run))
        }
        out.appendChild(p)
        return out
    }

    private fun firstParagraph(e: Element): Element? = XmlDom.childElements(e).firstNotNullOfOrNull { c ->
        when (XmlDom.localNameOf(c)) {
            "p" -> c
            "sdt", "sdtContent", "customXml" -> firstParagraph(c)
            else -> null
        }
    }

    /** A copy of properties [pr] without what is true of the one place only. */
    private fun cleaned(pr: Element): Element = (pr.cloneNode(true) as Element).also { clean(it) }

    private fun clean(e: Element) {
        for (c in XmlDom.childElements(e)) if (XmlDom.localNameOf(c) in OWN) e.removeChild(c) else clean(c)
    }

    private fun withoutIds(e: Element) {
        for (i in e.attributes.length - 1 downTo 0) e.removeAttributeNode(e.attributes.item(i) as Attr)
    }

    // ------------------------------------------------------------------ properties

    private fun attr(e: Element, name: String): String = e.getAttributeNS(W_NS, name).orEmpty()

    private fun number(pr: Element?, name: String): Int =
        pr?.let { XmlDom.firstChild(it, name) }?.let { attr(it, "val").toIntOrNull() }?.coerceAtLeast(0) ?: 0

    private fun name(like: Element, local: String) = like.prefix?.takeIf { it.isNotEmpty() }?.let { "$it:$local" } ?: "w:$local"

    private fun properties(tc: Element): Element =
        XmlDom.firstChild(tc, "tcPr") ?: DocxTextPatcher.create(tbl, "tcPr").also { tc.insertBefore(it, tc.firstChild) }

    private fun setSpan(pr: Element, span: Int) = setValue(pr, "gridSpan", if (span > 1) span.toString() else null)

    private fun setMerge(tc: Element, merge: VMerge) = setValue(
        properties(tc),
        "vMerge",
        when (merge) {
            VMerge.NONE -> null
            VMerge.RESTART -> "restart"
            VMerge.CONTINUE -> "continue"
        },
    )

    /** Sets property [name] of a cell, in the place the schema has for it; null takes it away. */
    private fun setValue(pr: Element, name: String, value: String?) {
        XmlDom.removeChildren(pr, name)
        if (value == null) return
        val e = DocxTextPatcher.create(tbl, name)
        e.setAttributeNS(W_NS, name(tbl, "val"), value)
        val before = CELL_START.take(CELL_START.indexOf(name))
        pr.insertBefore(e, XmlDom.childElements(pr).firstOrNull { XmlDom.localNameOf(it) !in before })
    }

    /** Multiplies a width given in twips or as a share of the table. */
    private fun scale(w: Element?, factor: Float) {
        if (w == null || attr(w, "type").let { it == "auto" || it == "nil" }) return
        val now = attr(w, "w").toFloatOrNull() ?: return
        w.setAttributeNS(W_NS, name(tbl, "w"), (now * factor).roundToInt().toString())
    }

    /** Changes the empty grid columns before or after a row's cells by [columns], [width] twips wide. */
    private fun widen(tr: Element, count: String, size: String, now: Int, width: Int, columns: Int = 1) {
        val pr = XmlDom.firstChild(tr, "trPr") ?: return
        if (now + columns <= 0) {
            XmlDom.removeChildren(pr, count)
            XmlDom.removeChildren(pr, size)
            return
        }
        XmlDom.firstChild(pr, count)?.setAttributeNS(W_NS, name(tbl, "val"), (now + columns).toString())
        val w = XmlDom.firstChild(pr, size)?.takeIf { attr(it, "type") == "dxa" } ?: return
        w.setAttributeNS(W_NS, name(tbl, "w"), ((attr(w, "w").toFloatOrNull()?.toInt() ?: 0) + width).coerceAtLeast(0).toString())
    }

    // ------------------------------------------------------------------ content controls

    /** The content control around [e] in [top] that [e] is at the start (or [end]) of, or [e] itself. */
    private fun outermost(e: Element, top: Element, end: Boolean): Element {
        var out = e
        while (out.parentNode !== top) {
            if ((if (end) following(out) else preceding(out)) != null) break
            out = around(out)
        }
        return out
    }

    private fun around(e: Element): Element {
        val parent = e.parentNode as Element
        return if (XmlDom.localNameOf(parent) == "sdtContent") parent.parentNode as Element else parent
    }

    private fun following(n: Node): Element? = generateSequence(n.nextSibling) { it.nextSibling }.filterIsInstance<Element>().firstOrNull()

    private fun preceding(n: Node): Element? = generateSequence(n.previousSibling) { it.previousSibling }.filterIsInstance<Element>().firstOrNull()

    /** Takes [e] out of [top], with content controls left empty, but not the ends of ranges that go on outside it. */
    private fun remove(e: Element, top: Element) {
        var out = e
        while (out.parentNode !== top && following(out) == null && preceding(out) == null) out = around(out)
        for (mark in DocxTextPatcher.openRanges(e)) out.parentNode.insertBefore(mark, out)
        out.parentNode.removeChild(out)
    }

    private fun inLocked(e: Element): Boolean =
        generateSequence(e.parentNode) { it.parentNode }.takeWhile { it !== tbl }.any { it is Element && locked(it) }

    private fun canGo(e: Element): Boolean = !inLocked(e) && removable(e)

    companion object {
        /** As many columns as Word allows. */
        private const val MAX_COLUMNS = 63
        private const val DEFAULT_WIDTH = 1440

        /** What the properties of a cell start with, in order. */
        private val CELL_START = listOf("cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge")

        /** Properties that tell of one place, or of how it was changed. */
        private val OWN = setOf(
            "cnfStyle", "sectPr", "ins", "del", "moveFrom", "moveTo", "cellIns", "cellDel", "cellMerge",
            "rPrChange", "pPrChange", "tcPrChange", "trPrChange", "tblPrExChange",
        )

        private val CELL_MARKS = setOf("cellIns", "cellDel", "cellMerge")

        val PROPERTY_CHANGES = setOf("tblPrChange", "tblGridChange", "tblPrExChange", "trPrChange", "tcPrChange")

        /** What a table, its rows and cells have their own changes in, and how those are named. */
        val PROPERTIES = setOf("tblPr", "tblGrid", "tblPrEx", "trPr", "tcPr")
        val CHANGES = PROPERTY_CHANGES + setOf("ins", "del", "cellIns", "cellDel")

        /** The stretches that [ranges], each from its first until its second, make where they overlap. */
        fun overlapping(ranges: List<Pair<Int, Int>>): List<Pair<Int, Int>> {
            val out = ArrayList<Pair<Int, Int>>()
            for (r in ranges.sortedBy { it.first }) {
                val last = out.lastOrNull()
                if (last != null && r.first < last.second) out[out.size - 1] = last.first to maxOf(last.second, r.second) else out.add(r)
            }
            return out
        }

        private fun locked(e: Element): Boolean {
            if (XmlDom.localNameOf(e) != "sdt") return false
            val lock = XmlDom.firstChild(e, "sdtPr")?.let { XmlDom.firstChild(it, "lock") } ?: return DocxTextPatcher.isLocked(e)
            return lock.getAttributeNS(W_NS, "val") != "unlocked"
        }

        /** Whether [e] can go: no content control in it is locked, and no field starts or ends in it alone. */
        fun removable(e: Element): Boolean {
            val controls = e.getElementsByTagNameNS("*", "sdt")
            for (i in 0 until controls.length) if (locked(controls.item(i) as Element)) return false
            val fields = e.getElementsByTagNameNS("*", "fldChar")
            val kinds = (0 until fields.length).map { (fields.item(it) as Element).getAttributeNS(W_NS, "fldCharType") }
            return kinds.count { it == "begin" } == kinds.count { it == "end" }
        }
    }
}
