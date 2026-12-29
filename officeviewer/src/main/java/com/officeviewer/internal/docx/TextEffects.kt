package com.officeviewer.internal.docx

import com.officeviewer.internal.ColorResolver
import com.officeviewer.internal.Colors
import com.officeviewer.internal.Theme
import com.officeviewer.internal.pptx.PptxParser
import com.officeviewer.internal.xml.XElement
import com.officeviewer.model.Fill
import com.officeviewer.model.LineStyle
import com.officeviewer.model.RunProps
import com.officeviewer.model.TextEffect
import kotlin.math.roundToInt

/** How Word 2010 and later say that letters are filled and outlined: `w14:textFill` and `w14:textOutline`. */
internal object TextEffects {
    /** [r] filled as [e] says. */
    fun filled(r: RunProps, e: XElement, theme: Theme): RunProps {
        val look = r.effect ?: TextEffect()
        val how = e.children.firstOrNull() ?: return r.copy(color = Colors.BLACK, effect = look.copy(fill = null, hollow = false).orNull())
        return when (how.name) {
            "noFill" -> r.copy(effect = look.copy(fill = null, hollow = true))
            "solidFill" -> r.copy(color = color(how, theme) ?: r.color, effect = look.copy(fill = null, hollow = false).orNull())
            "gradFill" -> when (val f = PptxParser.gradient(how) { color(it, theme) }) {
                is Fill.Gradient -> gradient(r, f)
                is Fill.Solid -> r.copy(color = f.color, effect = look.copy(fill = null, hollow = false).orNull())
                else -> r
            }
            else -> r
        }
    }

    /** [r] with [fill], and the color in the middle of it where only one can be shown. */
    fun gradient(r: RunProps, fill: Fill.Gradient): RunProps =
        r.copy(color = fill.stops[fill.stops.size / 2].second, effect = (r.effect ?: TextEffect()).copy(fill = fill, hollow = false))

    /** [r] outlined as [e] says. */
    fun outlined(r: RunProps, e: XElement, theme: Theme): RunProps {
        val color = color(e.child("solidFill"), theme) ?: e.child("gradFill")?.child("gsLst")?.child("gs")?.let { color(it, theme) }
        val dash = e.child("prstDash")?.attr("val")
        val line = color?.let { LineStyle(e.floatAttr("w") ?: 0f, it, dashed = dash != null && dash != "solid") }
        return r.copy(effect = (r.effect ?: TextEffect()).copy(outline = line).orNull())
    }

    /** The color in [e]. Its alpha says how much is seen through it, unlike that of DrawingML. */
    private fun color(e: XElement?, theme: Theme): Int? {
        val c = ColorResolver(theme).resolve(e) ?: return null
        val said = e!!.children.any { it.child("alpha") != null }
        return if (said) (c and 0xFFFFFF) or ((255 - (c ushr 24)) shl 24) else c
    }

    /** What says the look of [r] that a color alone does not; empty when there is nothing. */
    fun write(r: RunProps): String {
        val effect = r.effect ?: TextEffect()
        val c = r.color
        val outline = effect.outline?.let { l ->
            """<w14:textOutline w14:w="${l.widthEmu.roundToInt().coerceIn(0, 20116800)}" w14:cap="flat" w14:cmpd="sng" w14:algn="ctr"><w14:solidFill>${color(l.color)}</w14:solidFill><w14:prstDash w14:val="${if (l.dashed) "dash" else "solid"}"/><w14:round/></w14:textOutline>"""
        }.orEmpty()
        val fill = effect.fill
        val inside = when {
            effect.hollow -> "<w14:noFill/>"
            fill != null -> {
                val stops = fill.stops.joinToString("") { (at, c) -> """<w14:gs w14:pos="${(at * 100000).roundToInt().coerceIn(0, 100000)}">${color(c)}</w14:gs>""" }
                val how = if (fill.radial) {
                    """<w14:path w14:path="circle"><w14:fillToRect w14:l="50000" w14:t="50000" w14:r="50000" w14:b="50000"/></w14:path>"""
                } else {
                    """<w14:lin w14:ang="${(((fill.angle % 360 + 360) % 360) * 60000).roundToInt().coerceAtMost(21599999)}" w14:scaled="0"/>"""
                }
                "<w14:gradFill><w14:gsLst>$stops</w14:gsLst>$how</w14:gradFill>"
            }
            c != null && c ushr 24 != 0xFF -> "<w14:solidFill>${color(c)}</w14:solidFill>"
            else -> null
        }
        return outline + inside?.let { "<w14:textFill>$it</w14:textFill>" }.orEmpty()
    }

    private fun color(c: Int): String {
        val hex = "%06X".format(c and 0xFFFFFF)
        val alpha = c ushr 24
        return if (alpha == 0xFF) """<w14:srgbClr w14:val="$hex"/>""" else """<w14:srgbClr w14:val="$hex"><w14:alpha w14:val="${100000 - alpha * 100000 / 255}"/></w14:srgbClr>"""
    }
}
