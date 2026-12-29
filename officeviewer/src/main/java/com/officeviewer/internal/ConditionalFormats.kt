package com.officeviewer.internal

import com.officeviewer.model.BorderLine
import com.officeviewer.model.Borders
import com.officeviewer.model.CellKind
import com.officeviewer.model.CellRange
import com.officeviewer.model.CellStyle
import com.officeviewer.model.DataBar
import com.officeviewer.model.SheetCell
import com.officeviewer.model.SheetRow
import java.util.Calendar
import java.util.TimeZone
import kotlin.math.ceil
import kotlin.math.floor
import kotlin.math.max
import kotlin.math.min
import kotlin.math.sqrt

/** The formatting a conditional rule applies; null fields are left as the cell has them. */
internal class CfStyle(
    val color: Int? = null,
    val bold: Boolean? = null,
    val italic: Boolean? = null,
    val underline: Boolean? = null,
    val strike: Boolean? = null,
    val fill: Int? = null,
    val borders: Borders? = null,
)

/** A threshold of a color scale or data bar: min, max, num, percent, percentile, formula, autoMin or autoMax. */
internal class Cfvo(val type: String, val value: String? = null)

internal class ColorScaleRule(val points: List<Cfvo>, val colors: List<Int>)

internal class DataBarRule(
    val min: Cfvo,
    val max: Cfvo,
    val color: Int,
    /** Shortest and longest bar, in percent of the cell's width. */
    val minLength: Int = 10,
    val maxLength: Int = 90,
    val showValue: Boolean = true,
    val gradient: Boolean = true,
    val border: Int? = null,
    val negativeColor: Int? = null,
    val negativeBorder: Int? = null,
    /** automatic, middle or none: where negative bars start. */
    val axis: String = "automatic",
    val axisColor: Int = 0xFF000000.toInt(),
)

internal class CfRule(
    val type: String,
    val priority: Int,
    val stopIfTrue: Boolean = false,
    val style: CfStyle? = null,
    val operator: String? = null,
    val formulas: List<String> = emptyList(),
    val text: String? = null,
    val rank: Int = 10,
    val percent: Boolean = false,
    val bottom: Boolean = false,
    val aboveAverage: Boolean = true,
    val equalAverage: Boolean = false,
    val stdDev: Int = 0,
    val timePeriod: String? = null,
    val scale: ColorScaleRule? = null,
    val bar: DataBarRule? = null,
)

/**
 * Rules applied to the cells of [ranges]. Relative references in their formulas are written for
 * the cell at [baseRow], [baseCol]: the top-left of the first range unless the file says otherwise.
 */
internal class CondFormat(
    val ranges: List<CellRange>,
    val rules: List<CfRule>,
    val baseRow: Int = ranges.first().firstRow,
    val baseCol: Int = ranges.first().firstCol,
)

/**
 * Applies conditional formatting to a built sheet, as Excel shows it: rules in priority order, the
 * first matching rule setting each property, "stop if true" ending the rules below for that cell.
 * A rule that cannot be evaluated is skipped; the cells keep their own formatting.
 */
internal object ConditionalFormats {

    /** Cells looked at by one rule at most, so a rule on whole columns of a huge sheet stays quick. */
    private const val MAX_CELLS = 2_000_000

    private class Acc {
        var color: Int? = null
        var bold: Boolean? = null
        var italic: Boolean? = null
        var underline: Boolean? = null
        var strike: Boolean? = null
        var fill: Int? = null
        var top: BorderLine? = null
        var left: BorderLine? = null
        var bottom: BorderLine? = null
        var right: BorderLine? = null
        var bar: DataBar? = null
        var stopped = false

        fun add(s: CfStyle) {
            if (color == null) color = s.color
            if (bold == null) bold = s.bold
            if (italic == null) italic = s.italic
            if (underline == null) underline = s.underline
            if (strike == null) strike = s.strike
            if (fill == null) fill = s.fill
            s.borders?.let { b ->
                if (top == null) top = b.top
                if (left == null) left = b.left
                if (bottom == null) bottom = b.bottom
                if (right == null) right = b.right
            }
        }
    }

    private fun key(r: Int, c: Int): Long = (r.toLong() shl 32) or c.toLong()
    private fun row(k: Long): Int = (k ushr 32).toInt()
    private fun col(k: Long): Int = k.toInt()

    /** Formats the cells of [rows] (replacing rows whose cells change) with [formats]. */
    fun apply(rows: Array<SheetRow?>, colCount: Int, formats: List<CondFormat>, date1904: Boolean) {
        if (formats.isEmpty()) return
        val rowCount = rows.size
        fun cell(r: Int, c: Int): SheetCell? = rows.getOrNull(r)?.get(c)
        fun value(r: Int, c: Int): Any? {
            val cell = cell(r, c) ?: return null
            return when (cell.kind) {
                CellKind.EMPTY -> null
                CellKind.NUMBER -> cell.number.takeIf { !it.isNaN() } ?: cell.text.toDoubleOrNull() ?: cell.text
                CellKind.BOOLEAN -> cell.text == "TRUE"
                CellKind.ERROR -> CfFormula.CfError
                CellKind.TEXT -> cell.text
            }
        }
        val offset = if (date1904) 1462 else 0
        val today = today() - offset
        val accs = HashMap<Long, Acc>()
        val ordered = formats.flatMap { f -> f.rules.map { f to it } }.sortedBy { it.second.priority }
        for ((f, rule) in ordered) {
            // The cells of the rule's ranges inside the used area.
            var size = 0L
            for (rg in f.ranges) {
                size += (min(rg.lastRow, rowCount - 1) - rg.firstRow + 1).coerceAtLeast(0).toLong() *
                    (min(rg.lastCol, colCount - 1) - rg.firstCol + 1).coerceAtLeast(0)
            }
            val keys = LongArray(min(size, MAX_CELLS.toLong()).toInt())
            var n = 0
            for (rg in f.ranges) {
                for (r in rg.firstRow..min(rg.lastRow, rowCount - 1)) {
                    for (c in rg.firstCol..min(rg.lastCol, colCount - 1)) {
                        if (n < keys.size) keys[n++] = key(r, c)
                    }
                }
            }
            if (n == 0) continue
            val test = try {
                tester(rule, keys, CellRange(f.baseRow, f.baseCol, f.baseRow, f.baseCol), ::value, ::cell, today, offset)
            } catch (e: CfFormula.Unsupported) {
                null
            } ?: continue
            for (k in keys) {
                val acc = accs[k]
                if (acc?.stopped == true) continue
                val hit = test(row(k), col(k)) ?: continue
                val a = acc ?: Acc().also { accs[k] = it }
                when (hit) {
                    is CfStyle -> a.add(hit)
                    is DataBar -> if (a.bar == null) a.bar = hit
                }
                if (rule.stopIfTrue) a.stopped = true
            }
        }
        if (accs.isEmpty()) return
        // Rebuild the rows whose cells changed.
        for ((r, entries) in accs.entries.groupBy { row(it.key) }) {
            val cols = HashMap<Int, SheetCell>()
            rows[r]?.let { for (i in it.columns.indices) cols[it.columns[i]] = it.cells[i] }
            for ((k, a) in entries) {
                val c = col(k)
                val old = cols[c] ?: SheetCell("", CellKind.EMPTY, CellStyle.DEFAULT)
                val st = old.style
                val style = st.copy(
                    color = a.color ?: st.color,
                    bold = a.bold ?: st.bold,
                    italic = a.italic ?: st.italic,
                    underline = a.underline ?: st.underline,
                    strike = a.strike ?: st.strike,
                    fill = a.fill ?: st.fill,
                    borders = Borders(
                        a.top ?: st.borders.top,
                        a.left ?: st.borders.left,
                        a.bottom ?: st.borders.bottom,
                        a.right ?: st.borders.right,
                    ),
                )
                // A color from conditional formatting wins over one from the number format.
                val formatColor = if (a.color != null) null else old.formatColor
                cols[c] = SheetCell(old.text, old.kind, style, formatColor, old.number, a.bar ?: old.bar, old.general)
            }
            val sorted = cols.keys.sorted()
            rows[r] = SheetRow(sorted.toIntArray(), Array(sorted.size) { cols.getValue(sorted[it]) })
        }
    }

    /**
     * What [rule] does to a cell: a [CfStyle] or [DataBar] for the cells it formats, null for the
     * others; or no function at all for a rule that formats nothing.
     */
    private fun tester(
        rule: CfRule,
        keys: LongArray,
        base: CellRange,
        value: (Int, Int) -> Any?,
        cell: (Int, Int) -> SheetCell?,
        today: Double,
        offset: Int,
    ): ((Int, Int) -> Any?)? {
        val style = rule.style ?: CfStyle()
        fun numbers(): DoubleArray {
            val out = DoubleArray(keys.size)
            var n = 0
            for (k in keys) {
                val v = value(row(k), col(k))
                if (v is Double) out[n++] = v
            }
            return out.copyOf(n).also { it.sort() }
        }
        // Relative references in a rule's formulas count from its base cell.
        fun ctx(r: Int, c: Int) = CfFormula.Context(r - base.firstRow, c - base.firstCol, r, c, today, value)
        fun text(r: Int, c: Int): String? = cell(r, c)?.let { if (it.kind == CellKind.EMPTY) "" else it.text }

        return when (rule.type) {
            "cellIs" -> {
                val fs = rule.formulas.map { CfFormula.parse(it) }
                if (fs.isEmpty()) return null
                val op = rule.operator ?: "equal"
                if ((op == "between" || op == "notBetween") && fs.size < 2) return null
                val consts = fs.map { f -> if (f.constant) f.eval(ctx(base.firstRow, base.firstCol)) else NOT_CONST }
                fun operand(i: Int, r: Int, c: Int) = consts[i].takeIf { it !== NOT_CONST } ?: fs[i].eval(ctx(r, c))
                val test: (Int, Int) -> Any? = { r, c -> if (cellIs(op, value(r, c), { operand(0, r, c) }, { operand(1, r, c) })) style else null }
                test
            }
            "expression" -> {
                val f = CfFormula.parse(rule.formulas.firstOrNull() ?: return null)
                val test: (Int, Int) -> Any? = { r, c -> if (CfFormula.truthy(f.eval(ctx(r, c)))) style else null }
                test
            }
            "containsText", "notContainsText", "beginsWith", "endsWith" -> {
                val find = (rule.text ?: return null).lowercase()
                val test: (Int, Int) -> Any? = { r, c ->
                    val s = text(r, c)?.lowercase()
                    val hit = when (rule.type) {
                        "containsText" -> s != null && s.contains(find)
                        "notContainsText" -> s == null || !s.contains(find)
                        "beginsWith" -> s != null && s.startsWith(find)
                        else -> s != null && s.endsWith(find)
                    }
                    if (hit) style else null
                }
                test
            }
            "containsBlanks", "notContainsBlanks" -> { r, c ->
                val blank = text(r, c).isNullOrBlank()
                if (blank == (rule.type == "containsBlanks")) style else null
            }
            "containsErrors", "notContainsErrors" -> { r, c ->
                val error = cell(r, c)?.kind == CellKind.ERROR
                if (error == (rule.type == "containsErrors")) style else null
            }
            "aboveAverage" -> {
                val nums = numbers()
                if (nums.isEmpty()) return null
                val mean = nums.average()
                val sd = if (rule.stdDev > 0) sqrt(nums.sumOf { (it - mean) * (it - mean) } / nums.size) else 0.0
                val limit = if (rule.aboveAverage) mean + rule.stdDev * sd else mean - rule.stdDev * sd
                val test: (Int, Int) -> Any? = { r, c ->
                    val v = value(r, c) as? Double
                    val hit = v != null && when {
                        rule.aboveAverage -> if (rule.equalAverage) v >= limit else v > limit
                        else -> if (rule.equalAverage) v <= limit else v < limit
                    }
                    if (hit) style else null
                }
                test
            }
            "top10" -> {
                val nums = numbers()
                if (nums.isEmpty()) return null
                val n = if (rule.percent) floor(nums.size * rule.rank / 100.0).toInt().coerceAtLeast(1) else rule.rank
                if (n <= 0) return null
                val k = min(n, nums.size)
                val limit = if (rule.bottom) nums[k - 1] else nums[nums.size - k]
                val test: (Int, Int) -> Any? = { r, c ->
                    val v = value(r, c) as? Double
                    if (v != null && (if (rule.bottom) v <= limit else v >= limit)) style else null
                }
                test
            }
            "duplicateValues", "uniqueValues" -> {
                fun id(v: Any?): Any? = when (v) {
                    null, CfFormula.CfError -> null
                    is String -> if (v.isEmpty()) null else "t" + v.lowercase()
                    else -> v
                }
                val counts = HashMap<Any, Int>()
                for (k in keys) id(value(row(k), col(k)))?.let { counts[it] = (counts[it] ?: 0) + 1 }
                val dup = rule.type == "duplicateValues"
                val test: (Int, Int) -> Any? = { r, c ->
                    val n = id(value(r, c))?.let { counts[it] } ?: 0
                    if (n > 0 && (n > 1) == dup) style else null
                }
                test
            }
            "timePeriod" -> {
                val (from, to) = period(rule.timePeriod ?: return null, today + offset) ?: return null
                val first = from - offset
                val last = to - offset
                val test: (Int, Int) -> Any? = { r, c ->
                    val v = (value(r, c) as? Double)?.let { floor(it) }
                    if (v != null && v >= first && v <= last) style else null
                }
                test
            }
            "colorScale" -> {
                val scale = rule.scale ?: return null
                if (scale.points.size < 2 || scale.colors.size < scale.points.size) return null
                val nums = numbers()
                if (nums.isEmpty()) return null
                val t = scale.points.map { threshold(it, nums, base, today, value) ?: return null }
                val test: (Int, Int) -> Any? = { r, c ->
                    (value(r, c) as? Double)?.let { CfStyle(fill = scaleColor(it, t, scale.colors)) }
                }
                test
            }
            "dataBar" -> {
                val bar = rule.bar ?: return null
                val nums = numbers()
                if (nums.isEmpty()) return null
                val lo = threshold(bar.min, nums, base, today, value) ?: return null
                val hi = threshold(bar.max, nums, base, today, value) ?: return null
                val test: (Int, Int) -> Any? = { r, c -> (value(r, c) as? Double)?.let { dataBar(it, min(lo, hi), max(lo, hi), bar) } }
                test
            }
            else -> null // iconSet and anything newer: not shown
        }
    }

    private val NOT_CONST = Any()

    private fun cellIs(op: String, v: Any?, a: () -> Any?, b: () -> Any?): Boolean {
        val x = a()
        if (v === CfFormula.CfError || x === CfFormula.CfError) return false
        if (op == "between" || op == "notBetween") {
            val y = b()
            if (y === CfFormula.CfError) return false
            // Excel takes the two bounds in either order.
            val swap = CfFormula.compare(x, y) > 0
            val lo = if (swap) y else x
            val hi = if (swap) x else y
            val inside = CfFormula.compare(v, lo) >= 0 && CfFormula.compare(v, hi) <= 0
            return if (op == "between") inside else !inside
        }
        val cmp = CfFormula.compare(v, x)
        return when (op) {
            "equal" -> cmp == 0
            "notEqual" -> cmp != 0
            "greaterThan" -> cmp > 0
            "greaterThanOrEqual" -> cmp >= 0
            "lessThan" -> cmp < 0
            "lessThanOrEqual" -> cmp <= 0
            else -> false
        }
    }

    private fun threshold(
        v: Cfvo,
        sorted: DoubleArray,
        base: CellRange,
        today: Double,
        value: (Int, Int) -> Any?,
    ): Double? {
        val lo = sorted.first()
        val hi = sorted.last()
        fun given(): Double? {
            val s = v.value ?: return null
            s.trim().toDoubleOrNull()?.let { return it }
            val f = CfFormula.parse(s)
            return CfFormula.num(f.eval(CfFormula.Context(0, 0, base.firstRow, base.firstCol, today, value)))
        }
        return when (v.type) {
            "min" -> lo
            "max" -> hi
            "autoMin" -> min(lo, 0.0)
            "autoMax" -> max(hi, 0.0)
            "num", "formula" -> given()
            "percent" -> given()?.let { lo + (hi - lo) * it / 100 }
            "percentile" -> given()?.let { percentile(sorted, it / 100) }
            else -> null
        }
    }

    /** PERCENTILE.INC of sorted values. */
    private fun percentile(sorted: DoubleArray, p: Double): Double {
        val x = (sorted.size - 1) * p.coerceIn(0.0, 1.0)
        val i = floor(x).toInt()
        val j = ceil(x).toInt()
        return sorted[i] + (sorted[j] - sorted[i]) * (x - i)
    }

    private fun scaleColor(v: Double, t: List<Double>, colors: List<Int>): Int {
        if (v <= t.first()) return colors.first()
        if (v >= t.last()) return colors[t.size - 1]
        for (i in 0 until t.size - 1) {
            if (v <= t[i + 1]) {
                val span = t[i + 1] - t[i]
                val f = if (span <= 0) 1.0 else (v - t[i]) / span
                return Colors.mix(colors[i + 1], colors[i], f.toFloat())
            }
        }
        return colors[t.size - 1]
    }

    private fun dataBar(v: Double, lo: Double, hi: Double, bar: DataBarRule): DataBar {
        val minL = bar.minLength.coerceIn(0, 100) / 100f
        val maxL = bar.maxLength.coerceIn(0, 100) / 100f
        val negative = v < 0 && bar.axis != "none"
        val color = if (negative) bar.negativeColor ?: bar.color else bar.color
        val border = if (negative) bar.negativeBorder ?: bar.border else bar.border
        if (bar.axis == "none" || lo >= 0) {
            val f = if (hi > lo) ((v - lo) / (hi - lo)).coerceIn(0.0, 1.0).toFloat() else 1f
            return DataBar(0f, minL + (maxL - minL) * f, color, bar.gradient, border, null, bar.axisColor, !bar.showValue)
        }
        // Negative values: bars grow both ways from an axis, placed at the share of the range
        // below zero, or in the middle.
        val middle = bar.axis == "middle"
        val axis = if (middle) 0.5f else if (hi <= 0) 1f else (-lo / (hi - lo)).toFloat()
        val to = if (v >= 0) {
            val top = if (middle) max(-lo, hi) else hi
            axis + (1 - axis) * (if (top > 0) (v / top).coerceIn(0.0, 1.0).toFloat() else 0f)
        } else {
            val bottom = if (middle) max(-lo, hi) else -lo
            axis - axis * (if (bottom > 0) (-v / bottom).coerceIn(0.0, 1.0).toFloat() else 0f)
        }
        return DataBar(axis, to, color, bar.gradient, border, axis, bar.axisColor, !bar.showValue)
    }

    /** Today's date as a serial number counted from 1900, as TODAY() gives it. */
    private fun today(): Double {
        val now = Calendar.getInstance()
        val utc = Calendar.getInstance(TimeZone.getTimeZone("UTC")).apply {
            clear()
            set(now.get(Calendar.YEAR), now.get(Calendar.MONTH), now.get(Calendar.DAY_OF_MONTH))
        }
        return ((utc.timeInMillis - EPOCH) / DAY).toDouble()
    }

    /** First and last day of a time period, as serial numbers counted from 1900. */
    private fun period(name: String, today: Double): Pair<Double, Double>? {
        val dow = ((today.toLong() - 1) % 7 + 7) % 7 // 0 = Sunday
        val sunday = today - dow
        return when (name) {
            "today" -> today to today
            "yesterday" -> today - 1 to today - 1
            "tomorrow" -> today + 1 to today + 1
            "last7Days" -> today - 6 to today
            "thisWeek" -> sunday to sunday + 6
            "lastWeek" -> sunday - 7 to sunday - 1
            "nextWeek" -> sunday + 7 to sunday + 13
            "thisMonth", "lastMonth", "nextMonth" -> {
                val c = Calendar.getInstance(TimeZone.getTimeZone("UTC")).apply {
                    timeInMillis = EPOCH + today.toLong() * DAY
                    set(Calendar.DAY_OF_MONTH, 1)
                    add(Calendar.MONTH, if (name == "lastMonth") -1 else if (name == "nextMonth") 1 else 0)
                }
                val first = (c.timeInMillis - EPOCH) / DAY
                c.add(Calendar.MONTH, 1)
                val next = (c.timeInMillis - EPOCH) / DAY
                first.toDouble() to next - 1.0
            }
            else -> null
        }
    }

    private const val DAY = 86_400_000L

    /** 1899-12-30, day 0 of Excel's serial dates (which counts 1900 as a leap year). */
    private val EPOCH: Long = Calendar.getInstance(TimeZone.getTimeZone("UTC")).apply {
        clear()
        set(1899, Calendar.DECEMBER, 30)
    }.timeInMillis
}
