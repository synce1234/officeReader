package com.officeviewer.internal.shape

import com.officeviewer.model.WordArt
import kotlin.math.PI
import kotlin.math.cos
import kotlin.math.hypot
import kotlin.math.min
import kotlin.math.sin
import kotlin.math.sqrt

/**
 * How WordArt bends its text: where in the frame a point of the straight text goes. Points are in parts of the width and
 * height, from the top left. The shapes are close to those of DrawingML, not exactly them; text of a kind that is not known here stays straight.
 */
internal fun interface TextWarp {
    /** Puts where the point ([u], [v]) of the text goes in [to]. */
    fun map(u: Float, v: Float, to: FloatArray)

    companion object {
        /** The warp of [art] in a frame of [w] by [h] for text that is [ratio] times as high as it is wide. */
        fun of(art: WordArt, w: Float, h: Float, ratio: Float): TextWarp {
            fun a(usual: Float, name: String = "adj") = (art.adjust[name] ?: usual).coerceIn(0f, 100000f) / 100000f
            fun angle(usual: Float, name: String = "adj") = (((art.adjust[name] ?: usual) / 60000f) % 360 + 360) % 360
            return when (art.warp) {
                "textStop" -> a(25000f).let { y -> between({ u -> y * flatTop(u) }, { u -> 1 - y * flatTop(u) }) }
                "textTriangle" -> a(50000f).let { y -> between({ u -> y * vee(u) }, { 1f }) }
                "textTriangleInverted" -> a(50000f).let { y -> between({ 0f }, { u -> 1 - (1 - y) * vee(u) }) }
                "textChevron" -> a(25000f).let { y -> between({ u -> y * vee(u) }, { u -> 1 - y * (1 - vee(u)) }) }
                "textChevronInverted" -> (1 - a(75000f)).let { y -> between({ u -> y * (1 - vee(u)) }, { u -> 1 - y * vee(u) }) }
                "textInflate" -> a(18750f).let { y -> between({ u -> y * (1 - hump(u)) }, { u -> 1 - y * (1 - hump(u)) }) }
                "textInflateTop" -> a(18750f).let { y -> between({ u -> y * (1 - hump(u)) }, { 1f }) }
                "textInflateBottom" -> a(81250f).let { y -> between({ 0f }, { u -> y + (1 - y) * hump(u) }) }
                "textDeflate" -> a(18750f).let { y -> between({ u -> y * hump(u) }, { u -> 1 - y * hump(u) }) }
                "textDeflateTop" -> a(50000f).let { y -> between({ u -> y * hump(u) }, { 1f }) }
                "textDeflateBottom" -> a(50000f).let { y -> between({ 0f }, { u -> 1 - (1 - y) * hump(u) }) }
                "textFadeRight" -> a(33333f).let { y -> between({ u -> y * u }, { u -> 1 - y * u }) }
                "textFadeLeft" -> a(33333f).let { y -> between({ u -> y * (1 - u) }, { u -> 1 - y * (1 - u) }) }
                "textFadeUp" -> a(33333f).let { x -> TextWarp { u, v, to -> put(to, narrowed(u, x * (1 - v)), v) } }
                "textFadeDown" -> a(33333f).let { x -> TextWarp { u, v, to -> put(to, narrowed(u, x * v), v) } }
                "textSlantUp" -> a(55556f).let { y -> between({ u -> y * (1 - u) }, { u -> 1 - y * u }) }
                "textSlantDown" -> a(44444f).let { y -> between({ u -> y * u }, { u -> 1 - y * (1 - u) }) }
                "textCascadeUp" -> a(44444f).let { y -> between({ u -> (1 - y) * (1 - u) }, { u -> 1 - (1 - y) / 4 * u }) }
                "textCascadeDown" -> a(44444f).let { y -> between({ u -> (1 - y) * u }, { u -> 1 - (1 - y) / 4 * (1 - u) }) }
                "textCanUp" -> (1 - a(85714f)).let { y -> between({ u -> y * (1 - oval(u)) }, { u -> 1 - y * oval(u) }) }
                "textCanDown" -> a(14286f).let { y -> between({ u -> y * oval(u) }, { u -> 1 - y * (1 - oval(u)) }) }
                "textCurveUp" -> a(45977f).let { y -> between({ u -> y * (1 - u * u) }, { u -> 1 - y / 2 * u * u }) }
                "textCurveDown" -> a(45977f).let { y -> between({ u -> y * (1 - (1 - u) * (1 - u)) }, { u -> 1 - y / 2 * (1 - u) * (1 - u) }) }
                "textWave1" -> a(12500f, "adj1").let { y -> waves(y) { u -> wave(u) } }
                "textWave2" -> a(12500f, "adj1").let { y -> waves(y) { u -> -wave(u) } }
                "textDoubleWave1" -> a(6250f, "adj1").let { y -> waves(y) { u -> wave(u * 2 % 1f) } }
                "textWave4" -> a(6250f, "adj1").let { y -> waves(y) { u -> -wave(u * 2 % 1f) } }
                "textArchUp" -> angle(10800000f).let { from -> along(from, circle(540 - 2 * from), w, h, ratio, null) }
                "textArchDown" -> angle(0f).let { from -> along(180 - from, -circle(180 - 2 * from), w, h, ratio, null) }
                "textCircle" -> angle(10800000f).let { from -> along(from, circle(720 - 2 * from), w, h, ratio, null) }
                "textArchUpPour" -> angle(10800000f, "adj1").let { from -> along(from, circle(540 - 2 * from), w, h, ratio, a(50000f, "adj2")) }
                "textArchDownPour" -> angle(0f, "adj1").let { from -> along(180 - from, -circle(180 - 2 * from), w, h, ratio, a(50000f, "adj2")) }
                "textCirclePour" -> angle(10800000f, "adj1").let { from -> along(from, circle(720 - 2 * from), w, h, ratio, a(50000f, "adj2")) }
                else -> between({ 0f }, { 1f })
            }
        }

        private fun put(to: FloatArray, x: Float, y: Float) {
            to[0] = x
            to[1] = y
        }

        /** Text whose top and bottom follow lines across the frame. */
        private inline fun between(crossinline top: (Float) -> Float, crossinline bottom: (Float) -> Float) = TextWarp { u, v, to ->
            val t = top(u)
            put(to, u, t + (bottom(u) - t) * v)
        }

        private inline fun waves(y: Float, crossinline wave: (Float) -> Float) = between({ u -> y + y * wave(u) }, { u -> 1 - y + y * wave(u) })

        /** 1 at the ends and 0 in the middle, along straight lines. */
        private fun vee(u: Float) = if (u < 0.5f) 1 - 2 * u else 2 * u - 1

        /** 1 at the ends and 0 in the middle third. */
        private fun flatTop(u: Float) = (1 - 3 * min(u, 1 - u)).coerceAtLeast(0f)

        /** 0 at the ends and 1 in the middle, along a curve; [oval] is steeper at the ends. */
        private fun hump(u: Float) = 4 * u * (1 - u)
        private fun oval(u: Float) = sqrt((1 - (2 * u - 1) * (2 * u - 1)).coerceAtLeast(0f))

        /** Up and then down, by a little less than 1. */
        private fun wave(u: Float) = 10 * u * (1 - u) * (2 * u - 1)

        private fun narrowed(u: Float, by: Float) = 0.5f + (u - 0.5f) * (1 - by)

        /** [degrees] as a turn of more than none and up to a whole one. */
        private fun circle(degrees: Float) = ((degrees % 360 + 360) % 360).let { if (it < 1f) 360f else it }

        /**
         * Text along the oval in the frame, from the angle [from] (clockwise from the right) for [sweep] degrees. It goes in as far
         * as [inner] of the size of the oval, or without that as far as letters of their usual form do.
         */
        @Suppress("LongParameterList")
        private fun along(from: Float, sweep: Float, w: Float, h: Float, ratio: Float, inner: Float?): TextWarp {
            if (inner != null) return TextWarp { u, v, to ->
                val a = radians(from + sweep * u)
                // Letters stand on the inside when text goes clockwise.
                val r = 1 - (1 - inner) * if (sweep > 0) v else 1 - v
                put(to, 0.5f + cos(a) * r / 2, 0.5f + sin(a) * r / 2)
            }
            // The middle of the letters is on an oval that leaves room for them in the frame.
            var high = 0f
            var line = Oval(w / 2, h / 2, from, sweep)
            repeat(4) {
                high = min(ratio * line.length, min(w, h) / 4)
                line = Oval((w - high) / 2, (h - high) / 2, from, sweep)
            }
            return TextWarp { u, v, to ->
                line.at(u, high * if (sweep > 0) 0.5f - v else v - 0.5f, to)
                put(to, 0.5f + to[0] / w, 0.5f + to[1] / h)
            }
        }

        private fun radians(degrees: Float) = degrees * PI.toFloat() / 180

        /** A part of the line around an oval with the radii [rx] and [ry] about the origin. */
        private class Oval(private val rx: Float, private val ry: Float, private val from: Float, private val sweep: Float) {
            /** How long it is up to each of the [STEPS]. */
            private val lengths = FloatArray(STEPS + 1)
            val length get() = lengths[STEPS]

            init {
                for (i in 1..STEPS) {
                    val a = angle(i - 1f)
                    val b = angle(i.toFloat())
                    lengths[i] = lengths[i - 1] + hypot(rx * (cos(b) - cos(a)), ry * (sin(b) - sin(a)))
                }
            }

            private fun angle(step: Float) = radians(from + sweep * step / STEPS)

            /** Puts the point that is [away] outwards from where [u] of the length is in [to]. */
            fun at(u: Float, away: Float, to: FloatArray) {
                val wanted = u * length
                val i = lengths.binarySearch(wanted).let { if (it < 0) -it - 2 else it }.coerceIn(0, STEPS - 1)
                val piece = lengths[i + 1] - lengths[i]
                val a = angle(i + if (piece > 0f) (wanted - lengths[i]) / piece else 0f)
                // Straight out from the line letters would spread at the ends of a flat oval.
                put(to, cos(a) * (rx + away), sin(a) * (ry + away))
            }

            private companion object {
                const val STEPS = 180
            }
        }
    }
}
