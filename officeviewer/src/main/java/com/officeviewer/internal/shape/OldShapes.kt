package com.officeviewer.internal.shape

import com.officeviewer.model.GeomPath
import com.officeviewer.model.Geometry
import com.officeviewer.model.PathCommand
import com.officeviewer.model.WordArt
import kotlin.math.min

/**
 * The shapes VML and the binary files have numbers for (MSOSPT in MS-ODRAW), as shapes of DrawingML. Their adjust values are places in
 * a space of 21600 by 21600, those of DrawingML mostly parts of the shorter side.
 */
internal object OldShapes {
    private const val SPACE = 21600f

    /** The warps of the types from [FIRST_WARP] on. */
    private const val FIRST_WARP = 136
    private val WARPS = listOf(
        "Plain", "Stop", "Triangle", "TriangleInverted", "Chevron", "ChevronInverted", "RingInside", "RingOutside",
        "ArchUp", "ArchDown", "Circle", "Button", "ArchUpPour", "ArchDownPour", "CirclePour", "ButtonPour",
        "CurveUp", "CurveDown", "CascadeUp", "CascadeDown", "Wave1", "Wave2", "DoubleWave1", "Wave4",
        "Inflate", "Deflate", "InflateBottom", "DeflateBottom", "InflateTop", "DeflateTop", "DeflateInflate", "DeflateInflateDeflate",
        "FadeRight", "FadeLeft", "FadeUp", "FadeDown", "SlantUp", "SlantDown", "CanUp", "CanDown",
    ).map { "text$it" }

    /** Whether shapes of type [spt] are letters bent along lines. */
    fun isWordArt(spt: Int) = spt in 24..31 || spt in 136..175

    /** Whether [spt] is the number of a shape that is always the same. */
    fun isUsual(spt: Int) = spt in 1..202 && !isWordArt(spt)

    /** How the letters of a shape of type [spt] are bent, with the adjust values it has of its own; those of the oldest types are not. */
    fun wordArt(spt: Int, own: List<Int?>): WordArt {
        val warp = WARPS.getOrNull(spt - FIRST_WARP) ?: return WordArt("textPlain")
        val first = own.getOrNull(0)
        val second = own.getOrNull(1)
        fun angle(v: Int) = ((v / 65536f % 360 + 360) % 360) * 60000f
        fun part(v: Int) = v / SPACE * 100000f
        fun of(vararg values: Pair<String, Float?>) = WordArt(warp, values.mapNotNull { (name, v) -> v?.let { name to it } }.toMap())
        return when (spt) {
            in 144..147 -> of("adj" to first?.let(::angle))
            in 148..151 -> of("adj1" to first?.let(::angle), "adj2" to second?.let { part(it) * 2 })
            in 156..159 -> of("adj1" to first?.let(::part), "adj2" to second?.let { part(it - 10800) })
            else -> of("adj" to first?.let(::part))
        }
    }

    /** The name DrawingML has for a shape of type [spt]; "rect" for those that are not told apart. */
    fun preset(spt: Int): String = PRESETS[spt] ?: "rect"

    /** Whether the adjust values of a shape of type [spt] are read. */
    fun isAdjusted(spt: Int) = spt in ADJUST

    /** A shape of type [spt] and of [w] by [h], with the adjust values it has of its own. */
    fun geometry(spt: Int, own: List<Int?>, w: Float, h: Float): Geometry {
        val preset = preset(spt)
        val usual = ADJUST[spt] ?: return Geometry(preset)
        // Where both ways have the same usual values, those of DrawingML do.
        if (own.all { it == null } && spt !in OTHER_USUAL) return Geometry(preset)
        fun a(i: Int) = own.getOrNull(i) ?: usual.getOrElse(i) { 0 }
        fun part(v: Int) = v / SPACE * 100000f
        val short = min(w, h).takeIf { it > 0f } ?: return Geometry(preset)
        /** A length along the width or height, as a part of the shorter side. */
        fun across(v: Int) = part(v) * w / short
        fun down(v: Int) = part(v) * h / short
        fun angle(degrees: Float) = ((degrees % 360 + 360) % 360) * 60000f
        fun of(vararg values: Pair<String, Float>) = Geometry(preset, mapOf(*values))
        return when (spt) {
            2, 5, 10, 11, 16, 21, 23, 57, 84, 97, 98, 183, 185, 186 -> of("adj" to part(a(0)))
            7, 9, 184 -> of("adj" to across(a(0)))
            // Its long side is at the top, unlike that of DrawingML.
            8 -> {
                val inset = a(0).toFloat()
                val sides = listOf(PathCommand.MoveTo(0f, 0f), PathCommand.LineTo(SPACE, 0f), PathCommand.LineTo(SPACE - inset, SPACE), PathCommand.LineTo(inset, SPACE), PathCommand.Close)
                Geometry("custom", paths = listOf(GeomPath(SPACE, SPACE, sides)))
            }
            13, 93, 94 -> of("adj1" to part(21600 - 2 * a(1)), "adj2" to across(21600 - a(0)))
            15, 55 -> of("adj" to across(21600 - a(0)))
            18, 58, 59, 60, 92, 187 -> of("adj" to part(10800 - a(0)))
            19 -> of("adj1" to angle(a(0) / 65536f), "adj2" to angle(a(1) / 65536f))
            22 -> of("adj" to down(a(0)))
            34, 38 -> of("adj1" to part(a(0)))
            35, 39 -> of("adj1" to part(a(0)), "adj2" to part(a(1)))
            36, 40 -> of("adj1" to part(a(0)), "adj2" to part(a(1)), "adj3" to part(a(2)))
            in 41..52, in 178..181 -> Geometry(preset, usual.indices.associate { "adj${it + 1}" to part(a(usual.size - 1 - it)) })
            53 -> of("adj1" to part(a(1)), "adj2" to part(21600 - 2 * a(0)))
            54 -> of("adj1" to part(21600 - a(1)), "adj2" to part(21600 - 2 * a(0)))
            61, 62, 63, 106 -> of("adj1" to part(a(0) - 10800), "adj2" to part(a(1) - 10800))
            64, 188 -> of("adj1" to part(a(0)), "adj2" to part(a(1) - 10800))
            65 -> of("adj" to part(21600 - a(0)))
            66 -> of("adj1" to part(21600 - 2 * a(1)), "adj2" to across(a(0)))
            67 -> of("adj1" to part(21600 - 2 * a(1)), "adj2" to down(21600 - a(0)))
            68 -> of("adj1" to part(21600 - 2 * a(1)), "adj2" to down(a(0)))
            69 -> of("adj1" to part(21600 - 2 * a(1)), "adj2" to across(a(0)))
            70 -> of("adj1" to part(21600 - 2 * a(0)), "adj2" to down(a(1)))
            76, 182 -> of("adj1" to part(21600 - 2 * a(1)), "adj2" to part(10800 - a(0)), "adj3" to part(a(2)))
            77 -> of("adj1" to down(21600 - 2 * a(3)), "adj2" to down(10800 - a(1)), "adj3" to across(a(2)), "adj4" to part(21600 - a(0)))
            78 -> of("adj1" to down(21600 - 2 * a(3)), "adj2" to down(10800 - a(1)), "adj3" to across(21600 - a(2)), "adj4" to part(a(0)))
            79 -> of("adj1" to across(21600 - 2 * a(3)), "adj2" to across(10800 - a(1)), "adj3" to down(a(2)), "adj4" to part(21600 - a(0)))
            80 -> of("adj1" to across(21600 - 2 * a(3)), "adj2" to across(10800 - a(1)), "adj3" to down(21600 - a(2)), "adj4" to part(a(0)))
            81 -> of("adj1" to down(21600 - 2 * a(3)), "adj2" to down(10800 - a(1)), "adj3" to across(a(2)), "adj4" to part(21600 - 2 * a(0)))
            82 -> of("adj1" to across(21600 - 2 * a(3)), "adj2" to across(10800 - a(1)), "adj3" to down(a(2)), "adj4" to part(21600 - 2 * a(0)))
            83 -> of("adj1" to part(21600 - 2 * a(3)), "adj2" to part(10800 - a(1)), "adj3" to part(a(2)), "adj4" to part(21600 - 2 * a(0)))
            85, 86 -> of("adj" to down(a(0)))
            87, 88 -> of("adj1" to down(a(0)), "adj2" to part(a(1)))
            89, 90 -> of("adj1" to part(2 * a(1) - a(0) - 21600), "adj2" to part((21600 - a(0)) / 2), "adj3" to part(a(2)))
            95 -> (a(0) / 65536f).let { from -> of("adj1" to angle(from), "adj2" to angle(540 - from), "adj3" to part(10800 - a(1))) }
            96 -> of("adj" to part(a(0) - 16515))
            else -> Geometry(preset)
        }
    }

    /** Types whose usual form is not that of DrawingML. */
    private val OTHER_USUAL = (setOf(7, 8, 9, 13, 15, 22, 53, 54, 55, 57, 58, 106, 182, 184, 188) + (61..70) + (76..83) + (85..90) + (93..94))

    private val LINE_CALLOUTS = listOf(
        listOf(-8288, 24300, -1800, 4050),
        listOf(-10080, 24300, -3600, 4050, -1800, 4050),
        listOf(23400, 24400, 25200, 21600, 25200, 4050, 23400, 4050),
    )

    /** The usual adjust values of the types whose values are read. */
    private val ADJUST: Map<Int, List<Int>> = buildMap {
        fun put(vararg types: Int, values: List<Int>) = types.forEach { put(it, values) }
        put(2, 21, 185, values = listOf(3600))
        put(7, 8, 9, 11, 16, 22, 23, 183, values = listOf(5400))
        put(5, 34, 38, 184, values = listOf(10800))
        put(35, 39, values = listOf(10800, 10800))
        put(36, 40, values = listOf(10800, 10800, 10800))
        put(10, values = listOf(6326))
        put(13, 67, 93, 94, values = listOf(16200, 5400))
        put(15, 55, values = listOf(16200))
        put(18, 57, 59, 60, 84, 92, 97, 98, values = listOf(2700))
        put(19, values = listOf(-90 * 65536, 0))
        for (i in 0..11) put(41 + i, LINE_CALLOUTS[i % 3])
        put(178, 179, 180, 181, values = listOf(-1800, 24300, -1800, 4050))
        put(53, values = listOf(5400, 2700))
        put(54, values = listOf(5400, 18900))
        put(58, values = listOf(2538))
        put(61, 62, 63, 106, values = listOf(1350, 25920))
        put(64, values = listOf(2809, 10800))
        put(65, values = listOf(18900))
        put(66, 68, values = listOf(5400, 5400))
        put(69, values = listOf(4320, 5400))
        put(70, values = listOf(5400, 4320))
        put(76, values = listOf(6500, 8600, 4300))
        put(182, values = listOf(6500, 8600, 6200))
        put(77, 79, values = listOf(7200, 5400, 3600, 8100))
        put(78, 80, values = listOf(14400, 5400, 18000, 8100))
        put(81, 82, values = listOf(5400, 5500, 2700, 8100))
        put(83, values = listOf(5400, 8100, 2700, 9400))
        put(89, values = listOf(9340, 18500, 6200))
        put(90, values = listOf(9340, 18500, 7200))
        put(85, 86, 186, values = listOf(1800))
        put(87, 88, values = listOf(1800, 10800))
        put(95, values = listOf(180 * 65536, 5400))
        put(96, values = listOf(17520))
        put(187, values = listOf(8100))
        put(188, values = listOf(1400, 10800))
    }

    private val PRESETS = mapOf(
        2 to "roundRect",
        3 to "ellipse",
        4 to "diamond",
        5 to "triangle",
        6 to "rtTriangle",
        7 to "parallelogram",
        8 to "trapezoid",
        9 to "hexagon",
        10 to "octagon",
        11 to "plus",
        12 to "star5",
        13 to "rightArrow",
        14 to "rightArrow",
        15 to "homePlate",
        16 to "cube",
        17 to "wedgeRoundRectCallout",
        18 to "star16",
        19 to "arc",
        20 to "line",
        21 to "plaque",
        22 to "can",
        23 to "donut",
        32 to "straightConnector1",
        33 to "bentConnector2",
        34 to "bentConnector3",
        35 to "bentConnector4",
        36 to "bentConnector5",
        37 to "curvedConnector2",
        38 to "curvedConnector3",
        39 to "curvedConnector4",
        40 to "curvedConnector5",
        41 to "callout1",
        42 to "callout2",
        43 to "callout3",
        44 to "accentCallout1",
        45 to "accentCallout2",
        46 to "accentCallout3",
        47 to "borderCallout1",
        48 to "borderCallout2",
        49 to "borderCallout3",
        50 to "accentBorderCallout1",
        51 to "accentBorderCallout2",
        52 to "accentBorderCallout3",
        53 to "ribbon",
        54 to "ribbon2",
        55 to "chevron",
        56 to "pentagon",
        57 to "noSmoking",
        58 to "star8",
        59 to "star16",
        60 to "star32",
        61 to "wedgeRectCallout",
        62 to "wedgeRoundRectCallout",
        63 to "wedgeEllipseCallout",
        64 to "wave",
        65 to "foldedCorner",
        66 to "leftArrow",
        67 to "downArrow",
        68 to "upArrow",
        69 to "leftRightArrow",
        70 to "upDownArrow",
        71 to "irregularSeal1",
        72 to "irregularSeal2",
        73 to "lightningBolt",
        74 to "heart",
        76 to "quadArrow",
        77 to "leftArrowCallout",
        78 to "rightArrowCallout",
        79 to "upArrowCallout",
        80 to "downArrowCallout",
        81 to "leftRightArrowCallout",
        82 to "upDownArrowCallout",
        83 to "quadArrowCallout",
        84 to "bevel",
        85 to "leftBracket",
        86 to "rightBracket",
        87 to "leftBrace",
        88 to "rightBrace",
        89 to "leftUpArrow",
        90 to "bentUpArrow",
        91 to "bentArrow",
        92 to "star24",
        93 to "stripedRightArrow",
        94 to "notchedRightArrow",
        95 to "blockArc",
        96 to "smileyFace",
        97 to "verticalScroll",
        98 to "horizontalScroll",
        99 to "circularArrow",
        100 to "circularArrow",
        101 to "uturnArrow",
        102 to "curvedRightArrow",
        103 to "curvedLeftArrow",
        104 to "curvedUpArrow",
        105 to "curvedDownArrow",
        106 to "cloudCallout",
        107 to "ellipseRibbon",
        108 to "ellipseRibbon2",
        109 to "flowChartProcess",
        110 to "flowChartDecision",
        111 to "flowChartInputOutput",
        112 to "flowChartPredefinedProcess",
        113 to "flowChartInternalStorage",
        114 to "flowChartDocument",
        115 to "flowChartMultidocument",
        116 to "flowChartTerminator",
        117 to "flowChartPreparation",
        118 to "flowChartManualInput",
        119 to "flowChartManualOperation",
        120 to "flowChartConnector",
        121 to "flowChartPunchedCard",
        122 to "flowChartPunchedTape",
        123 to "flowChartSummingJunction",
        124 to "flowChartOr",
        125 to "flowChartCollate",
        126 to "flowChartSort",
        127 to "flowChartExtract",
        128 to "flowChartMerge",
        129 to "flowChartOfflineStorage",
        130 to "flowChartOnlineStorage",
        131 to "flowChartMagneticTape",
        132 to "flowChartMagneticDisk",
        133 to "flowChartMagneticDrum",
        134 to "flowChartDisplay",
        135 to "flowChartDelay",
        176 to "flowChartAlternateProcess",
        177 to "flowChartOffpageConnector",
        178 to "callout1",
        179 to "accentCallout1",
        180 to "borderCallout1",
        181 to "accentBorderCallout1",
        182 to "leftRightUpArrow",
        183 to "sun",
        184 to "moon",
        185 to "bracketPair",
        186 to "bracePair",
        187 to "star4",
        188 to "doubleWave",
        189 to "actionButtonBlank",
        190 to "actionButtonHome",
        191 to "actionButtonHelp",
        192 to "actionButtonInformation",
        193 to "actionButtonForwardNext",
        194 to "actionButtonBackPrevious",
        195 to "actionButtonEnd",
        196 to "actionButtonBeginning",
        197 to "actionButtonReturn",
        198 to "actionButtonDocument",
        199 to "actionButtonSound",
        200 to "actionButtonMovie",
    )
}
