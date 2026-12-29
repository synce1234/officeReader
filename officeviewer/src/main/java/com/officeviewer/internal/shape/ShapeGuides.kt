package com.officeviewer.internal.shape

import kotlin.math.PI
import kotlin.math.abs
import kotlin.math.atan2
import kotlin.math.cos
import kotlin.math.max
import kotlin.math.min
import kotlin.math.sin
import kotlin.math.sqrt
import kotlin.math.tan

/** The guides of a DrawingML shape of [w] by [h]: values with names, some of them worked out from others. Angles are in 1/60000 degrees. */
internal class ShapeGuides(private val w: Double, private val h: Double) {
    private val values = HashMap<String, Double>()

    /** Adds the guide [name] with [formula], such as "*&#47; w adj 100000" or "val 5"; the word "val" may be left out. */
    fun add(name: String, formula: String) {
        val parts = formula.trim().split(' ').filter { it.isNotEmpty() }
        if (parts.isNotEmpty()) values[name] = result(parts[0], parts).takeIf { it.isFinite() } ?: 0.0
    }

    private fun result(operation: String, parts: List<String>): Double {
        fun p(i: Int) = parts.getOrNull(i)?.let { this[it] } ?: 0.0
        return when (operation) {
            "val" -> p(1)
            "*/" -> p(1) * p(2) / p(3)
            "+-" -> p(1) + p(2) - p(3)
            "+/" -> (p(1) + p(2)) / p(3)
            "?:" -> if (p(1) > 0) p(2) else p(3)
            "abs" -> abs(p(1))
            "at2" -> atan2(p(2), p(1)) / ANGLE
            "cat2" -> p(1) * cos(atan2(p(3), p(2)))
            "sat2" -> p(1) * sin(atan2(p(3), p(2)))
            "cos" -> p(1) * cos(p(2) * ANGLE)
            "sin" -> p(1) * sin(p(2) * ANGLE)
            "tan" -> p(1) * tan(p(2) * ANGLE)
            "max" -> max(p(1), p(2))
            "min" -> min(p(1), p(2))
            "mod" -> sqrt(p(1) * p(1) + p(2) * p(2) + p(3) * p(3))
            "pin" -> if (p(2) < p(1)) p(1) else if (p(2) > p(3)) p(3) else p(2)
            "sqrt" -> sqrt(p(1))
            else -> this[operation]
        }
    }

    /** The value of [word]: a number or the name of a guide; 0 when there is none. */
    operator fun get(word: String): Double = values[word] ?: word.toDoubleOrNull() ?: usual(word)

    /** Guides that every shape has. */
    private fun usual(name: String): Double = when (name) {
        "l", "t" -> 0.0
        "r", "w" -> w
        "b", "h" -> h
        "hc" -> w / 2
        "vc" -> h / 2
        "ss" -> min(w, h)
        "ls" -> max(w, h)
        else -> {
            val m = PART.matchEntire(name)
            if (m == null) {
                0.0
            } else if (m.groupValues[2] == "cd") {
                (m.groupValues[1].toDoubleOrNull() ?: 1.0) * CIRCLE / m.groupValues[3].toInt()
            } else {
                this[m.groupValues[2].dropLast(1)] / m.groupValues[3].toInt()
            }
        }
    }

    private companion object {
        const val ANGLE = PI / 180 / 60000
        const val CIRCLE = 21600000.0

        /** A part of a side or of a circle, such as "wd2", "ssd8" or "3cd4". */
        val PART = Regex("(\\d*)(wd|hd|ssd|cd)([1-9]\\d?)")
    }
}
