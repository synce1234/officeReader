package com.officeviewer.internal.chart

import com.officeviewer.internal.ColorResolver
import com.officeviewer.internal.Colors
import com.officeviewer.internal.xml.XElement
import com.officeviewer.model.Chart
import com.officeviewer.model.ChartTitle

/** Reads the shape and text formatting that both kinds of chart part write the same way. */
internal abstract class ChartFormats(protected val colors: ColorResolver, private val defaultTitlePt: Float) {
    /** Size of text the chart area's c:txPr sets for the whole chart. */
    protected var baseSizePt: Float? = null

    /** Color of text the chart gives none. */
    protected open val plainTextColor: Int get() = Chart.TEXT_GRAY

    /** Size set by an element's c:txPr, in points. */
    protected fun textSize(e: XElement): Float? =
        e.child("txPr")?.descendants("defRPr")?.firstOrNull()?.floatAttr("sz")?.let { it / 100f }

    protected fun textColor(e: XElement?): Int? =
        e?.child("txPr")?.descendants("defRPr")?.firstOrNull()?.child("solidFill")?.let { colors.resolve(it) }

    protected fun titleSize(): Float = baseSizePt?.let { it * 1.2f } ?: defaultTitlePt

    protected fun titleOf(e: XElement, text: String): ChartTitle {
        val rPr = e.descendants("defRPr").firstOrNull() ?: e.descendants("rPr").firstOrNull()
        val color = rPr?.child("solidFill")?.let { colors.resolve(it) } ?: plainTextColor
        return ChartTitle(
            text = text,
            sizePt = rPr?.floatAttr("sz")?.let { it / 100f } ?: titleSize(),
            bold = rPr?.attr("b")?.let { it == "1" || it == "true" } ?: false,
            color = color,
        )
    }

    /** Fill color of an spPr: its solidFill, null for noFill, else [default]. */
    protected fun fillOf(spPr: XElement?, default: Int?): Int? {
        spPr ?: return default
        if (spPr.child("noFill") != null) return null
        spPr.child("solidFill")?.let { return colors.resolve(it) ?: default }
        spPr.child("gradFill")?.descendants("gs")?.firstOrNull()?.let { return colors.resolve(it) ?: default }
        return default
    }

    /** Line color of an spPr's a:ln; null for noFill. */
    protected fun lineOf(spPr: XElement?, default: Int?): Int? {
        val ln = spPr?.child("ln") ?: return default
        if (ln.child("noFill") != null) return null
        return ln.child("solidFill")?.let { colors.resolve(it) } ?: default
    }

    /** Excel's automatic series colors: accents 1-6, then the same accents darker, lighter, and so on. */
    protected fun defaultColor(i: Int): Int {
        val base = colors.scheme("accent${i % 6 + 1}") ?: Colors.BLACK
        return when ((i / 6) % 4) {
            0 -> base
            1 -> Colors.lumModOff(base, 0.6f, 0f)
            2 -> Colors.lumModOff(base, 0.8f, 0.2f)
            else -> Colors.lumModOff(base, 0.8f, 0f)
        }
    }
}
