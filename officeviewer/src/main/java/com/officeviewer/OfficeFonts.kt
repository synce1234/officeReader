package com.officeviewer

import androidx.compose.ui.text.font.FontFamily
import java.util.concurrent.ConcurrentHashMap

/**
 * Maps the font names used in Office files to Compose font families.
 *
 * Android does not ship the Windows fonts (Calibri, Cambria, Times New Roman...). Without
 * them, text is drawn with a system font that is squeezed or stretched horizontally so lines
 * break close to where they break on a PC. For an exact match, register the real fonts or
 * metric-compatible ones (Carlito for Calibri, Caladea for Cambria, Liberation Serif/Sans/Mono
 * for Times New Roman/Arial/Courier New):
 *
 * ```
 * OfficeFonts.register("Calibri", FontFamily(Font(R.font.carlito_regular), Font(R.font.carlito_bold, FontWeight.Bold)))
 * ```
 */
object OfficeFonts {
    /** A family to draw with and the horizontal scale that matches the original font's widths. */
    class Resolved(val family: FontFamily, val scaleX: Float)

    private val custom = ConcurrentHashMap<String, FontFamily>()

    /** Uses [family] for every run whose font is [name] (case-insensitive). */
    fun register(name: String, family: FontFamily) {
        custom[name.lowercase()] = family
    }

    fun unregister(name: String) {
        custom.remove(name.lowercase())
    }

    fun resolve(name: String?): Resolved {
        val n = name?.trim()?.lowercase().orEmpty()
        custom[n]?.let { return Resolved(it, 1f) }
        return when {
            n.isEmpty() -> Resolved(FontFamily.SansSerif, 1f)
            n.startsWith("calibri") || n.startsWith("carlito") -> Resolved(FontFamily.SansSerif, 0.90f)
            n.startsWith("aptos") -> Resolved(FontFamily.SansSerif, 0.95f)
            n.startsWith("arial narrow") -> Resolved(FontFamily.SansSerif, 0.82f)
            n.startsWith("segoe") || n.startsWith("tahoma") || n.startsWith("verdana") -> Resolved(FontFamily.SansSerif, 1.04f)
            n.startsWith("times") || n.startsWith("liberation serif") -> Resolved(FontFamily.Serif, 0.87f)
            n.startsWith("cambria") || n.startsWith("caladea") -> Resolved(FontFamily.Serif, 0.93f)
            n.startsWith("georgia") || n.startsWith("garamond") || n.startsWith("book antiqua") ||
                n.startsWith("palatino") || n.startsWith("constantia") ||
                (n.contains("serif") && !n.contains("sans")) -> Resolved(FontFamily.Serif, 0.92f)
            n.startsWith("courier") || n.startsWith("consolas") || n.contains("mono") ||
                n.startsWith("lucida console") -> Resolved(FontFamily.Monospace, 1f)
            else -> Resolved(FontFamily.SansSerif, 1f)
        }
    }

    /** Single line height of [name] as a multiple of the font size, as Word computes it. */
    fun lineFactor(name: String?): Float {
        val n = name?.trim()?.lowercase().orEmpty()
        return when {
            n.startsWith("calibri") || n.startsWith("carlito") -> 1.2207f
            n.startsWith("cambria") -> 1.1724f
            n.startsWith("aptos") -> 1.2f
            n.startsWith("segoe") -> 1.3301f
            n.startsWith("tahoma") -> 1.2070f
            n.startsWith("verdana") -> 1.2153f
            n.startsWith("georgia") -> 1.1362f
            n.startsWith("courier") -> 1.1328f
            n.startsWith("consolas") -> 1.1714f
            else -> 1.1499f // Times New Roman, Arial
        }
    }
}
