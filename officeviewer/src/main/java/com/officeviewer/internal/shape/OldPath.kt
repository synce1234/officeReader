package com.officeviewer.internal.shape

import com.officeviewer.model.GeomPath
import com.officeviewer.model.PathCommand
import kotlin.math.PI
import kotlin.math.abs
import kotlin.math.atan2
import kotlin.math.cos
import kotlin.math.max
import kotlin.math.min
import kotlin.math.sin
import kotlin.math.sqrt
import kotlin.math.tan

/** The formulas of shapes from before DrawingML, which VML and the binary files have alike. */
internal object OldFormula {
    /** What VML calls them, in the order of their numbers in binary files. */
    val NAMES = listOf("sum", "prod", "mid", "abs", "min", "max", "if", "mod", "atan2", "sin", "cos", "cosatan2", "sinatan2", "sqrt", "sumangle", "ellipse", "tan")

    /** The most formulas a shape may have. */
    const val MOST = 128

    /** An angle in 65536ths of a degree. */
    private const val ANGLE = PI / 180 / 65536
    private const val PIXEL = 9525.0

    /** What VML calls values that every shape has, with their numbers in binary files. */
    val NAMED = mapOf(
        "xcenter" to 0x0140, "ycenter" to 0x0141, "width" to 0x0142, "height" to 0x0143, "xlimo" to 0x0153, "ylimo" to 0x0154, "lineDrawn" to 0x01FC,
        "pixelLineWidth" to 0x04F7, "pixelWidth" to 0x04F8, "pixelHeight" to 0x04F9, "emuWidth" to 0x04FC, "emuHeight" to 0x04FD, "emuWidth2" to 0x04FE, "emuHeight2" to 0x04FF,
    )

    /** The value every shape has with the number [id], for one in [s]; null for other numbers. */
    fun named(id: Int, s: OldSpace): Double? = when (id) {
        0x0140 -> s.left + s.w / 2
        0x0141 -> s.top + s.h / 2
        0x0142 -> s.w
        0x0143 -> s.h
        0x0153 -> s.limo?.first ?: 0.0
        0x0154 -> s.limo?.second ?: 0.0
        0x01FC, 0x04F7 -> 1.0
        0x04F8 -> s.toW / PIXEL
        0x04F9 -> s.toH / PIXEL
        0x04FC -> s.toW
        0x04FD -> s.toH
        0x04FE -> s.toW / 2
        0x04FF -> s.toH / 2
        else -> null
    }

    fun result(name: String, a: Double, b: Double, c: Double): Double {
        val v = when (name) {
            "val" -> a
            "sum" -> a + b - c
            "prod", "product" -> a * b / c
            "mid" -> (a + b) / 2
            "abs" -> abs(a)
            "min" -> min(a, b)
            "max" -> max(a, b)
            "if" -> if (a > 0) b else c
            "mod" -> sqrt(a * a + b * b + c * c)
            "atan2" -> atan2(b, a) / ANGLE
            "sin" -> a * sin(b * ANGLE)
            "cos" -> a * cos(b * ANGLE)
            "cosatan2" -> a * cos(atan2(c, b))
            "sinatan2" -> a * sin(atan2(c, b))
            "sqrt" -> sqrt(a)
            "sumangle" -> a + b * 65536 - c * 65536
            "ellipse" -> c * sqrt(1 - (a / b) * (a / b))
            "tan" -> a * tan(b * ANGLE)
            else -> 0.0
        }
        return if (v.isFinite()) v else 0.0
    }
}

/**
 * The space a shape from before DrawingML is drawn in: from ([left], [top]), [w] by [h]. What is right of and below [limo] keeps its form
 * when the space is stretched to the shape, which is [toW] by [toH] EMU.
 */
@Suppress("LongParameterList")
internal class OldSpace(
    val left: Double, val top: Double, val w: Double, val h: Double, val toW: Double, val toH: Double, val limo: Pair<Double, Double>? = null,
) {
    // A stretched space is measured with the same scale both ways.
    private val scale = min(toW / w, toH / h)
    private val stretched = limo != null && scale > 0
    val fullW = if (stretched) toW / scale else w
    val fullH = if (stretched) toH / scale else h

    fun x(v: Double) = (v - left + if (stretched && v > limo!!.first) fullW - w else 0.0).toFloat()

    fun y(v: Double) = (v - top + if (stretched && v > limo!!.second) fullH - h else 0.0).toFloat()
}

/** Puts together the paths of a shape in [space]. */
internal class OldPath(private val space: OldSpace) {
    private val paths = ArrayList<GeomPath>()
    private var commands = ArrayList<PathCommand>()
    private var filled = true
    private var stroked = true
    private var count = 0
    private var startX = 0.0
    private var startY = 0.0

    /** Where the path is in the space. */
    var atX = 0.0
        private set
    var atY = 0.0
        private set

    private fun x(v: Double) = space.x(v)

    private fun y(v: Double) = space.y(v)

    private fun add(c: PathCommand) {
        if (++count > MAX_COMMANDS) throw IllegalArgumentException("path too long")
        commands.add(c)
    }

    private fun at(px: Double, py: Double) {
        atX = px
        atY = py
    }

    fun move(px: Double, py: Double) {
        add(PathCommand.MoveTo(x(px), y(py)))
        startX = px
        startY = py
        at(px, py)
    }

    fun line(px: Double, py: Double) {
        begin()
        add(PathCommand.LineTo(x(px), y(py)))
        at(px, py)
    }

    fun curve(x1: Double, y1: Double, x2: Double, y2: Double, px: Double, py: Double) {
        begin()
        add(PathCommand.CubicTo(x(x1), y(y1), x(x2), y(y2), x(px), y(py)))
        at(px, py)
    }

    /** Curves with the control points [points], each going on halfway to the next, up to the last point. */
    fun quadratics(points: List<Pair<Double, Double>>) {
        begin()
        for (i in 0 until points.size - 1) {
            val (cx, cy) = points[i]
            val (nx, ny) = points[i + 1]
            val last = i == points.size - 2
            val ex = if (last) nx else (cx + nx) / 2
            val ey = if (last) ny else (cy + ny) / 2
            add(PathCommand.QuadTo(x(cx), y(cy), x(ex), y(ey)))
            at(ex, ey)
        }
    }

    /** Quarters of ellipses to [points], the first going along the x axis first when [alongX]; one after the other turns the other way. */
    fun quadrants(alongX: Boolean, points: List<Pair<Double, Double>>) = points.forEachIndexed { i, (px, py) -> quadrant(alongX == (i % 2 == 0), px, py) }

    private fun quadrant(alongX: Boolean, px: Double, py: Double) {
        val dx = (px - atX) * ROUND
        val dy = (py - atY) * ROUND
        if (alongX) curve(atX + dx, atY, px, py - dy, px, py) else curve(atX, atY + dy, px - dx, py, px, py)
    }

    /**
     * A part of the ellipse in the box of the first four values, from where a line from its middle to ([fromX], [fromY]) meets it to where
     * that to ([toX], [toY]) does. A line goes to its start when it is [joined] to what is there.
     */
    fun arc(left: Double, top: Double, right: Double, bottom: Double, fromX: Double, fromY: Double, toX: Double, toY: Double, clockwise: Boolean, joined: Boolean) {
        val l = min(left, right)
        val t = min(top, bottom)
        val rx = abs(right - left) / 2
        val ry = abs(bottom - top) / 2
        if (rx == 0.0 || ry == 0.0) return line(toX, toY)
        val cx = l + rx
        val cy = t + ry
        fun turn(px: Double, py: Double) = Math.toDegrees(atan2((py - cy) / ry, (px - cx) / rx))
        val from = turn(fromX, fromY)
        var sweep = ((turn(toX, toY) - from) % 360 + 360) % 360
        if (sweep < 1e-6) sweep = 360.0
        ellipse(cx, cy, rx, ry, from, if (clockwise) sweep else if (sweep == 360.0) -360.0 else sweep - 360, joined)
    }

    /** A part of the ellipse around ([cx], [cy]) as files say it: from [start] on, [swing] long, both against the clock in 65536ths of a degree. */
    @Suppress("LongParameterList")
    fun angles(cx: Double, cy: Double, rx: Double, ry: Double, start: Double, swing: Double, joined: Boolean) =
        ellipse(cx, cy, rx, ry, -degrees(start), -degrees(swing), joined)

    /** An angle in 65536ths of a degree, or in degrees where it is too small for that. */
    private fun degrees(v: Double) = if (abs(v) <= 360) v else v / 65536

    /** A part of the ellipse around ([cx], [cy]), [from] degrees on, [sweep] degrees long, clockwise. */
    @Suppress("LongParameterList")
    private fun ellipse(cx: Double, cy: Double, rx: Double, ry: Double, from: Double, sweep: Double, joined: Boolean) {
        val startX = cx + rx * cos(Math.toRadians(from))
        val startY = cy + ry * sin(Math.toRadians(from))
        if (joined && commands.isNotEmpty()) line(startX, startY) else move(startX, startY)
        for (c in Arcs.curves(cx, cy, rx, ry, from, sweep)) curve(c[0], c[1], c[2], c[3], c[4], c[5])
    }

    fun close() {
        if (commands.isEmpty()) return
        add(PathCommand.Close)
        at(startX, startY)
    }

    fun noFill() {
        filled = false
    }

    fun noLine() {
        stroked = false
    }

    /** What comes next is filled and drawn apart from what is there. */
    fun end() {
        if (commands.size > 1) paths.add(GeomPath(space.fullW.toFloat(), space.fullH.toFloat(), commands, filled, stroked))
        commands = ArrayList()
        filled = true
        stroked = true
    }

    private fun begin() {
        if (commands.isEmpty()) move(atX, atY)
    }

    fun paths(): List<GeomPath> {
        end()
        return paths
    }

    private companion object {
        const val MAX_COMMANDS = 20_000

        /** How far along its sides the control points of a curve like a quarter of a circle are. */
        const val ROUND = 0.5522847
    }
}

/** Reads the paths of VML shapes. */
internal object VmlPath {
    /** The paths that [text] says in [space], with the values [formulas] and [adjust]. */
    fun read(text: String, space: OldSpace, formulas: List<String>, adjust: List<Int?>): List<GeomPath> {
        val path = OldPath(space)
        val values = ArrayList<Double>()
        fun value(word: String): Double = when {
            word.startsWith("@") -> values.getOrNull(word.drop(1).toIntOrNull() ?: -1) ?: 0.0
            word.startsWith("#") -> (adjust.getOrNull(word.drop(1).toIntOrNull() ?: -1) ?: 0).toDouble()
            else -> word.toDoubleOrNull() ?: OldFormula.NAMED[word]?.let { OldFormula.named(it, space) } ?: 0.0
        }
        for (f in formulas.take(OldFormula.MOST)) {
            val parts = f.trim().split(' ', ',').filter { it.isNotEmpty() }
            fun p(i: Int) = parts.getOrNull(i)?.let(::value) ?: 0.0
            values.add(OldFormula.result(parts.firstOrNull().orEmpty(), p(1), p(2), p(3)))
        }
        val plain = DEGREES.replace(text) { (it.groupValues[1].toDouble() * 65536).toLong().toString() }
        for (m in COMMAND.findAll(plain)) {
            val command = m.groupValues[1]
            val v = numbers(m.groupValues[2]).map(::value)
            fun each(n: Int, f: (List<Double>) -> Unit) = v.chunked(n).forEach { f(it + List(n - it.size) { 0.0 }) }
            when (command) {
                "m" -> each(2) { path.move(it[0], it[1]) }
                "l" -> each(2) { path.line(it[0], it[1]) }
                "c" -> each(6) { path.curve(it[0], it[1], it[2], it[3], it[4], it[5]) }
                "t" -> each(2) { path.move(path.atX + it[0], path.atY + it[1]) }
                "r" -> each(2) { path.line(path.atX + it[0], path.atY + it[1]) }
                "v" -> each(6) { p ->
                    val x = path.atX
                    val y = path.atY
                    path.curve(x + p[0], y + p[1], x + p[2], y + p[3], x + p[4], y + p[5])
                }
                "x" -> path.close()
                "e" -> path.end()
                "nf" -> path.noFill()
                "ns" -> path.noLine()
                "ae", "al" -> each(6) { path.angles(it[0], it[1], it[2], it[3], it[4], it[5], command == "ae") }
                "at", "ar", "wa", "wr" -> each(8) {
                    path.arc(it[0], it[1], it[2], it[3], it[4], it[5], it[6], it[7], clockwise = command[0] == 'w', joined = command == "at" || command == "wa")
                }
                "qx", "qy" -> path.quadrants(command == "qx", v.chunked(2).filter { it.size == 2 }.map { it[0] to it[1] })
                "qb" -> path.quadratics(v.chunked(2).filter { it.size == 2 }.map { it[0] to it[1] })
            }
        }
        return path.paths()
    }

    /** The numbers and names of values in [s]; a number left out before or after a comma is 0. */
    private fun numbers(s: String): List<String> {
        val out = ArrayList<String>()
        var wanted = true
        for (m in WORD.findAll(s)) {
            if (m.value == ",") {
                if (wanted) out.add("0")
                wanted = true
            } else {
                out.add(m.value)
                wanted = false
            }
        }
        if (wanted && out.isNotEmpty()) out.add("0")
        return out
    }

    private val DEGREES = Regex("(-?\\d+(?:\\.\\d+)?)fd")
    private val COMMAND = Regex("(nf|ns|ae|al|at|ar|wa|wr|qx|qy|qb|h[a-i]|[mlcxetrv])([^a-z]*)")
    private val WORD = Regex(",|[@#]\\d+|-?\\d+(?:\\.\\d+)?")
}
