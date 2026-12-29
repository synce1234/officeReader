package com.officeviewer.internal.export

import com.officeviewer.internal.export.PackageWriter.Companion.hex
import com.officeviewer.internal.shape.PresetShapes
import com.officeviewer.model.Fill
import com.officeviewer.model.GeomPath
import com.officeviewer.model.Geometry
import com.officeviewer.model.LineStyle
import com.officeviewer.model.PathCommand
import com.officeviewer.model.PictureElement
import com.officeviewer.model.ShapeElement
import com.officeviewer.model.Transform
import kotlin.math.max
import kotlin.math.roundToInt
import kotlin.math.roundToLong

/** How shapes and pictures look, as PowerPoint and Word files say it alike. Pictures go to the folder [media] of [pkg]. */
internal class DrawingXml(private val pkg: PackageWriter, private val media: String) {
    /** The properties of shape [e] in [part]. */
    fun shape(e: ShapeElement, part: String) = transform(e.xf) + geometry(e.geometry) + (e.fill?.let { fill(it, part) } ?: "<a:noFill/>") + line(e.line)

    /** The properties of the frame of picture [e]. */
    fun picture(e: PictureElement) = transform(e.xf) + geometry(e.geometry) + line(e.line)

    /** What of the picture at [rel] is shown in [e]. */
    fun blip(e: PictureElement, rel: String): String {
        fun side(name: String, share: Float) = if (share == 0f) "" else """ $name="${(share * 100000).roundToInt()}""""
        val crop = side("l", e.cropLeft) + side("t", e.cropTop) + side("r", e.cropRight) + side("b", e.cropBottom)
        return """<a:blip r:embed="$rel"/>${if (crop.isEmpty()) "" else "<a:srcRect$crop/>"}<a:stretch><a:fillRect/></a:stretch>"""
    }

    fun transform(t: Transform): String {
        val rot = if (t.rotation != 0f) """ rot="${(t.rotation * 60000).roundToInt()}"""" else ""
        val flips = (if (t.flipH) """ flipH="1"""" else "") + if (t.flipV) """ flipV="1"""" else ""
        return """<a:xfrm$rot$flips><a:off x="${t.x.roundToLong()}" y="${t.y.roundToLong()}"/><a:ext cx="${t.w.roundToLong().coerceAtLeast(0)}" cy="${t.h.roundToLong().coerceAtLeast(0)}"/></a:xfrm>"""
    }

    fun geometry(g: Geometry): String {
        if (g.paths.isNotEmpty()) return """<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst>${g.paths.joinToString("") { path(it) }}</a:pathLst></a:custGeom>"""
        val adjust = g.adjust.entries.joinToString("") { (name, v) -> """<a:gd name="$name" fmla="val ${v.roundToInt()}"/>""" }
        return """<a:prstGeom prst="${g.preset}"><a:avLst>$adjust</a:avLst></a:prstGeom>"""
    }

    private fun path(p: GeomPath): String {
        // Numbers are whole ones there: small spaces with others are made larger.
        val size = max(p.w, p.h)
        val scale = if (size <= 0f || size >= FINE || p.commands.all(::isWhole) && isWhole(p.w, p.h)) 1f else FINE / size
        fun whole(v: Float) = (v * scale).roundToInt()
        fun pt(x: Float, y: Float) = """<a:pt x="${whole(x)}" y="${whole(y)}"/>"""
        val commands = p.commands.joinToString("") { c ->
            when (c) {
                is PathCommand.MoveTo -> "<a:moveTo>${pt(c.x, c.y)}</a:moveTo>"
                is PathCommand.LineTo -> "<a:lnTo>${pt(c.x, c.y)}</a:lnTo>"
                is PathCommand.CubicTo -> "<a:cubicBezTo>${pt(c.x1, c.y1)}${pt(c.x2, c.y2)}${pt(c.x3, c.y3)}</a:cubicBezTo>"
                is PathCommand.QuadTo -> "<a:quadBezTo>${pt(c.x1, c.y1)}${pt(c.x2, c.y2)}</a:quadBezTo>"
                is PathCommand.ArcTo -> """<a:arcTo wR="${whole(c.wR)}" hR="${whole(c.hR)}" stAng="${(c.startAngle * 60000).roundToInt()}" swAng="${(c.sweepAngle * 60000).roundToInt()}"/>"""
                PathCommand.Close -> "<a:close/>"
            }
        }
        val how = (if (p.filled) PresetShapes.mode(p.shade)?.let { """ fill="$it"""" }.orEmpty() else """ fill="none"""") + if (p.stroked) "" else """ stroke="0""""
        return """<a:path w="${whole(p.w)}" h="${whole(p.h)}"$how>$commands</a:path>"""
    }

    private fun isWhole(c: PathCommand): Boolean = when (c) {
        is PathCommand.MoveTo -> isWhole(c.x, c.y)
        is PathCommand.LineTo -> isWhole(c.x, c.y)
        is PathCommand.CubicTo -> isWhole(c.x1, c.y1, c.x2, c.y2, c.x3, c.y3)
        is PathCommand.QuadTo -> isWhole(c.x1, c.y1, c.x2, c.y2)
        is PathCommand.ArcTo -> isWhole(c.wR, c.hR)
        PathCommand.Close -> true
    }

    private fun isWhole(vararg v: Float) = v.all { it % 1f == 0f }

    fun fill(f: Fill, part: String): String = when (f) {
        is Fill.Solid -> "<a:solidFill>${color(f.color)}</a:solidFill>"
        is Fill.Gradient -> {
            val stops = f.stops.joinToString("") { (at, c) -> """<a:gs pos="${(at * 100000).roundToInt().coerceIn(0, 100000)}">${color(c)}</a:gs>""" }
            val how = if (f.radial) {
                """<a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>"""
            } else {
                """<a:lin ang="${(((f.angle % 360 + 360) % 360) * 60000).roundToInt().coerceAtMost(21599999)}" scaled="0"/>"""
            }
            """<a:gradFill rotWithShape="1"><a:gsLst>$stops</a:gsLst>$how</a:gradFill>"""
        }
        is Fill.Picture -> pkg.image(part, media, f.image)
            ?.let { """<a:blipFill><a:blip r:embed="$it"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>""" } ?: "<a:noFill/>"
    }

    fun line(l: LineStyle?): String {
        l ?: return "<a:ln><a:noFill/></a:ln>"
        return """<a:ln w="${l.widthEmu.roundToInt().coerceIn(0, 20116800)}"><a:solidFill>${color(l.color)}</a:solidFill>""" +
            (if (l.dashed) """<a:prstDash val="dash"/>""" else "") +
            (if (l.headArrow) """<a:headEnd type="triangle"/>""" else "") +
            (if (l.tailArrow) """<a:tailEnd type="triangle"/>""" else "") + "</a:ln>"
    }

    fun color(c: Int): String {
        val alpha = c ushr 24
        return if (alpha == 0xFF) """<a:srgbClr val="${hex(c)}"/>""" else """<a:srgbClr val="${hex(c)}"><a:alpha val="${alpha * 100000 / 255}"/></a:srgbClr>"""
    }

    private companion object {
        /** How large the space of a path is at least. */
        const val FINE = 100_000f
    }
}
