package com.officeviewer.internal

import com.officeviewer.internal.xml.XElement
import kotlin.math.max
import kotlin.math.min

internal object Colors {
    const val BLACK = 0xFF000000.toInt()
    const val WHITE = 0xFFFFFFFF.toInt()

    fun rgb(r: Int, g: Int, b: Int, a: Int = 255): Int =
        (a.coerceIn(0, 255) shl 24) or (r.coerceIn(0, 255) shl 16) or (g.coerceIn(0, 255) shl 8) or b.coerceIn(0, 255)

    /** "RRGGBB" or "AARRGGBB" (spreadsheet ARGB). Returns null for "auto" or junk. */
    fun parseHex(s: String?): Int? {
        val v = s?.trim()?.removePrefix("#") ?: return null
        return when (v.length) {
            6 -> v.toLongOrNull(16)?.let { (0xFF000000L or it).toInt() }
            8 -> v.toLongOrNull(16)?.let {
                val c = it.toInt()
                // Spreadsheets often write alpha 00 for opaque colors.
                if (c ushr 24 == 0) c or 0xFF000000.toInt() else c
            }
            else -> null
        }
    }

    /** The default 64-entry indexed palette shared by XLS and XLSX. */
    val PALETTE: IntArray = intArrayOf(
        0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF,
        0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF,
        0x800000, 0x008000, 0x000080, 0x808000, 0x800080, 0x008080, 0xC0C0C0, 0x808080,
        0x9999FF, 0x993366, 0xFFFFCC, 0xCCFFFF, 0x660066, 0xFF8080, 0x0066CC, 0xCCCCFF,
        0x000080, 0xFF00FF, 0xFFFF00, 0x00FFFF, 0x800080, 0x800000, 0x008080, 0x0000FF,
        0x00CCFF, 0xCCFFFF, 0xCCFFCC, 0xFFFF99, 0x99CCFF, 0xFF99CC, 0xCC99FF, 0xFFCC99,
        0x3366FF, 0x33CCCC, 0x99CC00, 0xFFCC00, 0xFF9900, 0xFF6600, 0x666699, 0x969696,
        0x003366, 0x339966, 0x003300, 0x333300, 0x993300, 0x993366, 0x333399, 0x333333,
    ).map { it or 0xFF000000.toInt() }.toIntArray()

    fun indexed(i: Int, palette: IntArray = PALETTE): Int? = when {
        i in palette.indices -> palette[i]
        i == 64 -> BLACK // system foreground
        else -> null // 65 = system background, i.e. no color
    }

    fun toHsl(c: Int): FloatArray {
        val r = ((c shr 16) and 0xFF) / 255f
        val g = ((c shr 8) and 0xFF) / 255f
        val b = (c and 0xFF) / 255f
        val mx = max(r, max(g, b))
        val mn = min(r, min(g, b))
        val l = (mx + mn) / 2f
        if (mx == mn) return floatArrayOf(0f, 0f, l)
        val d = mx - mn
        val s = if (l > 0.5f) d / (2f - mx - mn) else d / (mx + mn)
        val h = when (mx) {
            r -> (g - b) / d + (if (g < b) 6f else 0f)
            g -> (b - r) / d + 2f
            else -> (r - g) / d + 4f
        } / 6f
        return floatArrayOf(h, s, l)
    }

    fun fromHsl(h: Float, s: Float, l: Float, alpha: Int): Int {
        if (s == 0f) {
            val v = (l * 255f + 0.5f).toInt()
            return rgb(v, v, v, alpha)
        }
        val q = if (l < 0.5f) l * (1 + s) else l + s - l * s
        val p = 2 * l - q
        fun hue(t0: Float): Float {
            var t = t0
            if (t < 0) t += 1f
            if (t > 1) t -= 1f
            return when {
                t < 1f / 6 -> p + (q - p) * 6 * t
                t < 1f / 2 -> q
                t < 2f / 3 -> p + (q - p) * (2f / 3 - t) * 6
                else -> p
            }
        }
        return rgb(
            (hue(h + 1f / 3) * 255 + 0.5f).toInt(),
            (hue(h) * 255 + 0.5f).toInt(),
            (hue(h - 1f / 3) * 255 + 0.5f).toInt(),
            alpha,
        )
    }

    /** Spreadsheet tint (-1..1) applied to luminance. */
    fun tint(c: Int, tint: Double): Int {
        if (tint == 0.0) return c
        val hsl = toHsl(c)
        val l = hsl[2]
        hsl[2] = if (tint < 0) (l * (1 + tint)).toFloat() else (l * (1 - tint) + tint).toFloat()
        return fromHsl(hsl[0], hsl[1], hsl[2].coerceIn(0f, 1f), c ushr 24)
    }

    fun lumModOff(c: Int, mod: Float, off: Float): Int {
        val hsl = toHsl(c)
        return fromHsl(hsl[0], hsl[1], (hsl[2] * mod + off).coerceIn(0f, 1f), c ushr 24)
    }

    fun mix(c: Int, other: Int, t: Float): Int {
        fun ch(shift: Int) = (((c shr shift) and 0xFF) * t + ((other shr shift) and 0xFF) * (1 - t)).toInt()
        return rgb(ch(16), ch(8), ch(0), c ushr 24)
    }

    fun withAlpha(c: Int, alpha: Float): Int = (c and 0xFFFFFF) or (((alpha.coerceIn(0f, 1f) * 255).toInt()) shl 24)

    val PRESET: Map<String, Int> = mapOf(
        "black" to 0x000000, "white" to 0xFFFFFF, "red" to 0xFF0000, "green" to 0x008000, "lime" to 0x00FF00,
        "blue" to 0x0000FF, "yellow" to 0xFFFF00, "cyan" to 0x00FFFF, "magenta" to 0xFF00FF, "gray" to 0x808080,
        "grey" to 0x808080, "darkGray" to 0xA9A9A9, "lightGray" to 0xD3D3D3, "orange" to 0xFFA500,
        "darkBlue" to 0x00008B, "darkRed" to 0x8B0000, "darkGreen" to 0x006400, "navy" to 0x000080,
        "purple" to 0x800080, "silver" to 0xC0C0C0, "brown" to 0xA52A2A, "pink" to 0xFFC0CB,
    ).mapValues { it.value or 0xFF000000.toInt() }
}

/** Theme colors (dk1, lt1, dk2, lt2, accent1..6, hlink, folHlink) and fonts. */
internal class Theme(
    val colors: Map<String, Int>,
    val majorFont: String?,
    val minorFont: String?,
) {
    /** Spreadsheet theme index order: lt1, dk1, lt2, dk2, accent1..6, hlink, folHlink. */
    fun spreadsheetColor(index: Int): Int? = SPREADSHEET_ORDER.getOrNull(index)?.let { colors[it] }

    companion object {
        private val SPREADSHEET_ORDER = listOf(
            "lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink",
        )
        private val DEFAULT_COLORS = mapOf(
            "dk1" to 0x000000, "lt1" to 0xFFFFFF, "dk2" to 0x44546A, "lt2" to 0xE7E6E6,
            "accent1" to 0x4472C4, "accent2" to 0xED7D31, "accent3" to 0xA5A5A5, "accent4" to 0xFFC000,
            "accent5" to 0x5B9BD5, "accent6" to 0x70AD47, "hlink" to 0x0563C1, "folHlink" to 0x954F72,
        ).mapValues { it.value or 0xFF000000.toInt() }

        val DEFAULT = Theme(DEFAULT_COLORS, "Calibri Light", "Calibri")

        fun parse(root: XElement?): Theme {
            val elements = root?.child("themeElements") ?: return DEFAULT
            val colors = HashMap(DEFAULT_COLORS)
            elements.child("clrScheme")?.children?.forEach { slot ->
                val c = slot.children.firstOrNull() ?: return@forEach
                val v = when (c.name) {
                    "srgbClr" -> Colors.parseHex(c.attr("val"))
                    "sysClr" -> Colors.parseHex(c.attr("lastClr")) ?: if (c.attr("val") == "window") Colors.WHITE else Colors.BLACK
                    else -> null
                }
                if (v != null) colors[slot.name] = v
            }
            val fonts = elements.child("fontScheme")
            return Theme(
                colors,
                fonts?.path("majorFont", "latin")?.attr("typeface") ?: DEFAULT.majorFont,
                fonts?.path("minorFont", "latin")?.attr("typeface") ?: DEFAULT.minorFont,
            )
        }
    }
}

/** Resolves DrawingML colors (srgbClr, schemeClr, ...) with their modifiers. */
internal class ColorResolver(val theme: Theme, private val clrMap: Map<String, String> = DEFAULT_MAP) {

    fun withMap(map: Map<String, String>) = ColorResolver(theme, map)

    /** Color from a container such as solidFill, or a color element itself. */
    fun resolve(container: XElement?, phClr: Int? = null): Int? {
        container ?: return null
        if (container.name in COLOR_ELEMENTS) return color(container, phClr)
        val el = container.children.firstOrNull { it.name in COLOR_ELEMENTS } ?: return null
        return color(el, phClr)
    }

    fun scheme(name: String, phClr: Int? = null): Int? {
        if (name == "phClr") return phClr
        val mapped = clrMap[name] ?: name
        return theme.colors[mapped] ?: theme.colors[name]
    }

    private fun color(el: XElement, phClr: Int?): Int? {
        var c: Int = when (el.name) {
            "srgbClr" -> Colors.parseHex(el.attr("val"))
            "schemeClr" -> scheme(el.attr("val") ?: return null, phClr)
            "sysClr" -> Colors.parseHex(el.attr("lastClr")) ?: if (el.attr("val") == "window") Colors.WHITE else Colors.BLACK
            "prstClr" -> Colors.PRESET[el.attr("val")]
            "scrgbClr" -> Colors.rgb(
                pct(el.attr("r")) * 255 / 100000, pct(el.attr("g")) * 255 / 100000, pct(el.attr("b")) * 255 / 100000,
            )
            "hslClr" -> Colors.fromHsl(
                (el.intAttr("hue") ?: 0) / 21600000f, pct(el.attr("sat")) / 100000f, pct(el.attr("lum")) / 100000f, 255,
            )
            else -> null
        } ?: return null
        var lumMod = 1f
        var lumOff = 0f
        var hasLum = false
        for (m in el.children) {
            val v = pct(m.attr("val")) / 100000f
            when (m.name) {
                "lumMod" -> { lumMod = v; hasLum = true }
                "lumOff" -> { lumOff = v; hasLum = true }
                "tint" -> c = Colors.mix(c, Colors.WHITE, v)
                "shade" -> c = Colors.mix(c, Colors.BLACK, v)
                "alpha" -> c = Colors.withAlpha(c, v)
                "satMod" -> {
                    val hsl = Colors.toHsl(c)
                    c = Colors.fromHsl(hsl[0], (hsl[1] * v).coerceIn(0f, 1f), hsl[2], c ushr 24)
                }
                "inv" -> c = (c and 0xFF000000.toInt()) or (c.inv() and 0xFFFFFF)
                "gray" -> {
                    val y = (((c shr 16) and 0xFF) * 0.3f + ((c shr 8) and 0xFF) * 0.59f + (c and 0xFF) * 0.11f).toInt()
                    c = Colors.rgb(y, y, y, c ushr 24)
                }
            }
        }
        if (hasLum) c = Colors.lumModOff(c, lumMod, lumOff)
        return c
    }

    companion object {
        val COLOR_ELEMENTS = setOf("srgbClr", "schemeClr", "sysClr", "prstClr", "scrgbClr", "hslClr")
        val DEFAULT_MAP = mapOf(
            "bg1" to "lt1", "tx1" to "dk1", "bg2" to "lt2", "tx2" to "dk2",
        )

        /** Parses "50000" or "50%" into thousandths of a percent. */
        fun pct(s: String?): Int {
            val v = s?.trim() ?: return 0
            return if (v.endsWith("%")) ((v.dropLast(1).toFloatOrNull() ?: 0f) * 1000).toInt() else v.toIntOrNull() ?: 0
        }

        fun parseClrMap(el: XElement?): Map<String, String> {
            el ?: return DEFAULT_MAP
            val keys = listOf("bg1", "tx1", "bg2", "tx2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink")
            return keys.associateWith { k -> el.attr(k) ?: DEFAULT_MAP[k] ?: k }
        }
    }
}
