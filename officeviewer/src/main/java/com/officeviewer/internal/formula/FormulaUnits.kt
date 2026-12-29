package com.officeviewer.internal.formula

import com.officeviewer.internal.formula.FormulaError.NA
import kotlin.math.pow

/** The units of CONVERT, by the definitions of each. */
internal object FormulaUnits {
    private enum class Kind { MASS, LENGTH, TIME, PRESSURE, FORCE, ENERGY, POWER, MAGNETISM, TEMPERATURE, VOLUME, AREA, INFORMATION, SPEED }

    /** Whether prefixes such as "k" go with a unit; UNKNOWN where Microsoft does not say. */
    private enum class Prefixes { YES, NO, UNKNOWN }

    /**
     * What a unit measures, and how much. [size] is null for one that is measured itself, as which value Excel has for it is
     * not documented. A prefix counts [power] times, as in km2, and [zero] is where it starts, in °C.
     */
    private class Definition(val kind: Kind, val size: Double?, val prefixes: Prefixes, val power: Int, val zero: Double)

    private const val INCH = 0.0254
    private const val FOOT = 0.3048
    private const val MILE = 1609.344
    private const val SEA_MILE = 1852.0
    private const val LIGHT_YEAR = 9460730472580800.0
    private const val POUND = 453.59237
    private const val GRAVITY = 9.80665
    private const val POUND_FORCE = POUND / 1000 * GRAVITY
    private const val HORSEPOWER = 550 * FOOT * POUND_FORCE
    private const val GALLON = 231 * INCH * INCH * INCH
    private const val UK_GALLON = 0.00454609
    private const val ABSOLUTE_ZERO = -273.15

    private val UNITS = HashMap<String, Definition>().apply {
        fun add(kind: Kind, names: String, size: Double?, prefixes: Prefixes = Prefixes.NO, power: Int = 1, zero: Double = 0.0) {
            for (n in names.split(' ')) put(n, Definition(kind, size, prefixes, power, zero))
        }
        val yes = Prefixes.YES
        val unknown = Prefixes.UNKNOWN

        add(Kind.MASS, "g", 1.0, yes)
        add(Kind.MASS, "sg", POUND * GRAVITY / FOOT)
        add(Kind.MASS, "lbm", POUND)
        add(Kind.MASS, "u", null, yes)
        add(Kind.MASS, "ozm", POUND / 16)
        add(Kind.MASS, "grain", POUND / 7000)
        add(Kind.MASS, "cwt shweight", POUND * 100)
        add(Kind.MASS, "uk_cwt lcwt hweight", POUND * 112)
        add(Kind.MASS, "stone", POUND * 14)
        add(Kind.MASS, "ton", POUND * 2000)
        add(Kind.MASS, "uk_ton LTON brton", POUND * 2240)

        val lengths = listOf(
            "m" to 1.0, "mi" to MILE, "Nmi" to SEA_MILE, "in" to INCH, "ft" to FOOT, "yd" to 3 * FOOT, "ang" to 1e-10, "ly" to LIGHT_YEAR,
            "Picapt" to INCH / 72, "Pica" to INCH / 72,
        )
        for ((name, size) in lengths) {
            val prefixes = if (name == "m") yes else if (name == "ang" || name == "ly") unknown else Prefixes.NO
            add(Kind.LENGTH, name, size, prefixes)
            add(Kind.AREA, "${name}2 $name^2", size * size, prefixes, power = 2)
            add(Kind.VOLUME, "${name}3 $name^3", size * size * size, prefixes, power = 3)
        }
        add(Kind.LENGTH, "ell", 45 * INCH)
        add(Kind.LENGTH, "parsec pc", 149597870700.0 * 648000 / Math.PI, unknown)
        add(Kind.LENGTH, "pica", INCH / 6)
        add(Kind.LENGTH, "survey_mi", 5280 * 1200.0 / 3937)

        add(Kind.TIME, "yr", 365.25 * 86400)
        add(Kind.TIME, "day d", 86400.0)
        add(Kind.TIME, "hr", 3600.0)
        add(Kind.TIME, "mn min", 60.0)
        add(Kind.TIME, "sec s", 1.0, yes)

        add(Kind.PRESSURE, "Pa p", 1.0, yes)
        add(Kind.PRESSURE, "atm at", 101325.0, unknown)
        add(Kind.PRESSURE, "mmHg", null, unknown)
        add(Kind.PRESSURE, "psi", POUND_FORCE / (INCH * INCH))
        add(Kind.PRESSURE, "Torr", 101325.0 / 760, unknown)

        add(Kind.FORCE, "N", 1.0, yes)
        add(Kind.FORCE, "dyn dy", 1e-5, yes)
        add(Kind.FORCE, "lbf", POUND_FORCE)

        add(Kind.ENERGY, "J", 1.0, yes)
        add(Kind.ENERGY, "e", 1e-7, yes)
        add(Kind.ENERGY, "c", 4.184, yes)
        add(Kind.ENERGY, "cal", 4.1868, yes)
        add(Kind.ENERGY, "eV ev", null, yes)
        add(Kind.ENERGY, "HPh hh", HORSEPOWER * 3600)
        add(Kind.ENERGY, "Wh wh", 3600.0, yes)
        add(Kind.ENERGY, "flb", FOOT * POUND_FORCE)
        add(Kind.ENERGY, "BTU btu", 1055.05585262)

        add(Kind.POWER, "HP h", HORSEPOWER)
        add(Kind.POWER, "PS", 75 * GRAVITY)
        add(Kind.POWER, "W w", 1.0, yes)

        add(Kind.MAGNETISM, "T", 1.0, yes)
        add(Kind.MAGNETISM, "ga", 1e-4, yes)

        add(Kind.TEMPERATURE, "C cel", 1.0, unknown)
        add(Kind.TEMPERATURE, "F fah", 1 / 1.8, zero = -32 / 1.8)
        add(Kind.TEMPERATURE, "K kel", 1.0, yes, zero = ABSOLUTE_ZERO)
        add(Kind.TEMPERATURE, "Rank", 1 / 1.8, zero = ABSOLUTE_ZERO)
        add(Kind.TEMPERATURE, "Reau", 1.25)

        add(Kind.VOLUME, "tsp", GALLON / 768)
        add(Kind.VOLUME, "tspm", 5e-6)
        add(Kind.VOLUME, "tbs", GALLON / 256)
        add(Kind.VOLUME, "oz", GALLON / 128)
        add(Kind.VOLUME, "cup", GALLON / 16)
        add(Kind.VOLUME, "pt us_pt", GALLON / 8)
        add(Kind.VOLUME, "uk_pt", UK_GALLON / 8)
        add(Kind.VOLUME, "qt", GALLON / 4)
        add(Kind.VOLUME, "uk_qt", UK_GALLON / 4)
        add(Kind.VOLUME, "gal", GALLON)
        add(Kind.VOLUME, "uk_gal", UK_GALLON)
        add(Kind.VOLUME, "l L lt", 1e-3, yes)
        add(Kind.VOLUME, "barrel", GALLON * 42)
        add(Kind.VOLUME, "bushel", 2150.42 * INCH * INCH * INCH)
        add(Kind.VOLUME, "GRT regton", 100 * FOOT * FOOT * FOOT)
        add(Kind.VOLUME, "MTON", 40 * FOOT * FOOT * FOOT)

        add(Kind.AREA, "uk_acre", 43560 * FOOT * FOOT)
        add(Kind.AREA, "us_acre", 43560 * (1200.0 / 3937) * (1200.0 / 3937))
        add(Kind.AREA, "ar", 100.0, unknown)
        add(Kind.AREA, "ha", 10000.0, unknown)
        add(Kind.AREA, "Morgen", 2500.0)

        add(Kind.INFORMATION, "bit", 1.0, yes)
        add(Kind.INFORMATION, "byte", 8.0, yes)

        add(Kind.SPEED, "admkn", 6080 * FOOT / 3600)
        add(Kind.SPEED, "kn", SEA_MILE / 3600)
        add(Kind.SPEED, "m/h m/hr", 1.0 / 3600, unknown)
        add(Kind.SPEED, "m/s m/sec", 1.0, unknown)
        add(Kind.SPEED, "mph", MILE / 3600)
    }

    private val PREFIXES = mapOf(
        "Y" to 24, "Z" to 21, "E" to 18, "P" to 15, "T" to 12, "G" to 9, "M" to 6, "k" to 3, "h" to 2, "da" to 1, "e" to 1,
        "d" to -1, "c" to -2, "m" to -3, "u" to -6, "n" to -9, "p" to -12, "f" to -15, "a" to -18, "z" to -21, "y" to -24,
    )
    private val BINARY = mapOf("Yi" to 80, "Zi" to 70, "Ei" to 60, "Pi" to 50, "Ti" to 40, "Gi" to 30, "Mi" to 20, "ki" to 10)

    /** A unit, with how many of it its prefix makes. */
    private class Prefixed(val unit: Definition, val times: Double)

    private fun find(name: String): Prefixed {
        UNITS[name]?.let { return Prefixed(it, 1.0) }
        for (length in 2 downTo 1) {
            val unit = UNITS[name.drop(length)] ?: continue
            val prefix = name.take(length)
            val two = BINARY[prefix]
            if (two != null) return if (unit.kind == Kind.INFORMATION) Prefixed(unit, 2.0.pow(two)) else throw Fail(NA)
            val ten = PREFIXES[prefix] ?: continue
            if (unit.prefixes == Prefixes.UNKNOWN) throw NoValue()
            if (unit.prefixes == Prefixes.YES) return Prefixed(unit, "1e${ten * unit.power}".toDouble())
        }
        throw Fail(NA)
    }

    fun convert(x: Double, from: String, to: String): Double {
        val a = find(from)
        val b = find(to)
        if (a.unit.kind != b.unit.kind) throw Fail(NA)
        if (from == to) return x
        val p = (a.unit.size ?: throw NoValue()) * a.times
        val q = (b.unit.size ?: throw NoValue()) * b.times
        return if (a.unit.zero == b.unit.zero) x * p / q else (x * p + a.unit.zero - b.unit.zero) / q
    }
}
