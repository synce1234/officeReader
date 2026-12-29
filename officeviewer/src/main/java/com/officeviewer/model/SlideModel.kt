package com.officeviewer.model

import com.officeviewer.internal.chart.ChartCopy
import com.officeviewer.internal.diagram.DiagramCopy
import kotlin.math.cos
import kotlin.math.sin

/** A presentation (PPTX or PPT). Geometry is in EMU (914400 per inch, 12700 per point). */
class Presentation(
    override val format: OfficeFormat,
    val widthEmu: Float,
    val heightEmu: Float,
    val slides: List<Slide>,
) : OfficeDocument

class Slide(
    val background: Fill?,
    val elements: List<SlideElement>,
    /** The speaker's notes, or null when the slide has none. */
    val notes: TextBody? = null,
) {
    /** SmartArt among the elements; only there when a converted copy is being made. */
    internal var diagrams: List<SlideDiagram> = emptyList()
}

data class Transform(
    val x: Float,
    val y: Float,
    val w: Float,
    val h: Float,
    val rotation: Float = 0f,
    val flipH: Boolean = false,
    val flipV: Boolean = false,
) {
    /** Where this box ends up when the [group] it is in is mirrored and turned about its own middle. */
    internal fun turnedWith(group: Transform): Transform {
        val gx = group.x + group.w / 2
        val gy = group.y + group.h / 2
        var dx = x + w / 2 - gx
        var dy = y + h / 2 - gy
        var turn = rotation
        if (group.flipH) {
            dx = -dx
            turn = -turn
        }
        if (group.flipV) {
            dy = -dy
            turn = -turn
        }
        val a = Math.toRadians(group.rotation.toDouble())
        val cx = gx + (dx * cos(a) - dy * sin(a)).toFloat()
        val cy = gy + (dx * sin(a) + dy * cos(a)).toFloat()
        return Transform(cx - w / 2, cy - h / 2, w, h, turn + group.rotation, flipH != group.flipH, flipV != group.flipV)
    }
}

sealed interface SlideElement {
    val xf: Transform
}

/** This element of a group that is itself turned or mirrored, as [group] says. */
internal fun SlideElement.turnedWith(group: Transform): SlideElement =
    if (group.rotation == 0f && !group.flipH && !group.flipV) this else at(xf.turnedWith(group))

/** This shape or picture at [place]; what has a place of its own stays. */
internal fun SlideElement.at(place: Transform): SlideElement = when (this) {
    is ShapeElement -> ShapeElement(place, geometry, fill, line, text)
    is PictureElement -> PictureElement(place, image, cropLeft, cropTop, cropRight, cropBottom, line, geometry)
    is TableElement, is ChartElement -> this
}

class ShapeElement(
    override val xf: Transform,
    val geometry: Geometry,
    val fill: Fill?,
    val line: LineStyle?,
    val text: TextBody?,
) : SlideElement {
    /** Where the shape comes from in the source file, for editing; null for formats that cannot be edited. */
    internal var source: SlideSource? = null

    /** The text is the slide's title. Set by readers of formats that are converted to be edited. */
    internal var isTitle: Boolean = false
}

class PictureElement(
    override val xf: Transform,
    val image: ImageData,
    /** Crop fractions (0..1) of the source image removed from each side. */
    val cropLeft: Float = 0f,
    val cropTop: Float = 0f,
    val cropRight: Float = 0f,
    val cropBottom: Float = 0f,
    val line: LineStyle? = null,
    val geometry: Geometry = Geometry(),
) : SlideElement {
    /** Where the picture comes from in the source file, for editing. */
    internal var source: SlideSource? = null
}

/** A chart in a graphic frame. */
class ChartElement(
    override val xf: Transform,
    val chart: Chart,
) : SlideElement {
    /** Where the chart's frame comes from in the source file, for editing. */
    internal var source: SlideSource? = null

    /** The picture kept with a chart embedded as an object, in place of it where the chart cannot be written. */
    internal var preview: PictureElement? = null

    /** Makes the chart for a converted copy; only there when one is being made. */
    internal var copy: (() -> ChartCopy?)? = null
}

/** A SmartArt diagram laid out from Office's precomputed drawing part (EMU coordinates). */
class Diagram(
    val widthEmu: Float,
    val heightEmu: Float,
    val elements: List<SlideElement>,
) {
    /** What a converted copy of the document needs to hold it; only there when one is being made. */
    internal var copy: DiagramCopy? = null

    fun images(): List<ImageData> = elements.mapNotNull { el ->
        when (el) {
            is PictureElement -> el.image
            is ShapeElement -> (el.fill as? Fill.Picture)?.image
            else -> null
        }
    }.distinct()
}

/** A SmartArt on a slide of an old file: where it is, the [elements] of the slide it is shown by, and what a copy needs of it. */
internal class SlideDiagram(val xf: Transform, val elements: List<SlideElement>, val copy: DiagramCopy)

class TableElement(
    override val xf: Transform,
    val columnWidthsEmu: List<Float>,
    val rows: List<SlideTableRow>,
) : SlideElement {
    /** Where the table comes from in the source file, for editing; rows and cells follow its `a:tr` and `a:tc`. */
    internal var source: SlideSource? = null
}

/** Which part of a presentation drew a slide element. */
internal enum class SlideOrigin { SLIDE, LAYOUT, MASTER, SMARTART }

/**
 * Where a slide element comes from. [path] holds, for an element of the slide's own shape tree, the
 * index of each element on the way down from `p:cSld/p:spTree` (groups included), counted as the
 * reader sees them, with markup-compatibility choices resolved. For a shape of a SmartArt on the
 * slide it is the path of the SmartArt's graphic frame. It is null for anything else.
 */
internal class SlideSource(val origin: SlideOrigin, val path: List<Int>?) {
    /** Whether the element's text can be edited. */
    val editable: Boolean get() = origin == SlideOrigin.SLIDE && path != null

    /**
     * The index in the slide's shape tree of the top-level item (shape, picture, frame or whole
     * group) the element belongs to, which can be moved and resized; null when it cannot.
     */
    val item: Int? get() = path?.firstOrNull()?.takeIf { origin == SlideOrigin.SLIDE || origin == SlideOrigin.SMARTART }
}

/** Where a slide element comes from, for the elements that record it. */
internal val SlideElement.source: SlideSource?
    get() = when (this) {
        is ShapeElement -> source
        is PictureElement -> source
        is TableElement -> source
        is ChartElement -> source
    }

class SlideTableRow(val heightEmu: Float, val cells: List<SlideTableCell>)

class SlideTableCell(
    val text: TextBody,
    val fill: Fill?,
    val borders: Borders,
    val gridSpan: Int = 1,
    val rowSpan: Int = 1,
    /** True for cells covered by a horizontal or vertical merge. */
    val merged: Boolean = false,
)

sealed interface Fill {
    data class Solid(val color: Int) : Fill
    /** Stops are (position 0..1, color). Angle in degrees, clockwise from left-to-right. */
    data class Gradient(val stops: List<Pair<Float, Int>>, val angle: Float, val radial: Boolean) : Fill
    class Picture(val image: ImageData) : Fill
}

data class LineStyle(
    val widthEmu: Float,
    val color: Int,
    val dashed: Boolean = false,
    val headArrow: Boolean = false,
    val tailArrow: Boolean = false,
)

/**
 * Shape outline. [preset] is a DrawingML preset name such as "rect", "ellipse" or "roundRect";
 * [adjust] holds its adjust values (in 1/100000). [paths] is used for custom geometry.
 */
data class Geometry(
    val preset: String = "rect",
    val adjust: Map<String, Float> = emptyMap(),
    val paths: List<GeomPath> = emptyList(),
)

class GeomPath(
    val w: Float,
    val h: Float,
    val commands: List<PathCommand>,
    val filled: Boolean = true,
    val stroked: Boolean = true,
    /** How much lighter its fill is than that of the shape, up to 1; below 0 it is darker. */
    val shade: Float = 0f,
)

sealed interface PathCommand {
    data class MoveTo(val x: Float, val y: Float) : PathCommand
    data class LineTo(val x: Float, val y: Float) : PathCommand
    data class CubicTo(
        val x1: Float, val y1: Float, val x2: Float, val y2: Float, val x3: Float, val y3: Float,
    ) : PathCommand
    data class QuadTo(val x1: Float, val y1: Float, val x2: Float, val y2: Float) : PathCommand
    /** Angles in degrees, as DrawingML arcTo. */
    data class ArcTo(val wR: Float, val hR: Float, val startAngle: Float, val sweepAngle: Float) : PathCommand
    object Close : PathCommand
}

class TextBody(
    val paragraphs: List<TextParagraph>,
    val insetLeft: Float = 91440f,
    val insetTop: Float = 45720f,
    val insetRight: Float = 91440f,
    val insetBottom: Float = 45720f,
    val anchor: VAlign = VAlign.TOP,
    val wrap: Boolean = true,
    /** Shrink-on-overflow scale from normAutofit (1 = none). */
    val fontScale: Float = 1f,
    val lineSpaceReduction: Float = 0f,
)

/** Spacing given either as a percent of the line (1.0 = 100%) or in points. */
data class Spacing(val percent: Float? = null, val points: Float? = null)

class TextParagraph(
    val runs: List<TextRun>,
    val align: HAlign = HAlign.LEFT,
    val marginLeftEmu: Float = 0f,
    val indentEmu: Float = 0f,
    val spaceBefore: Spacing? = null,
    val spaceAfter: Spacing? = null,
    val lineSpacing: Spacing? = null,
    val bullet: Bullet? = null,
    /** Font size used for an empty paragraph's height. */
    val endSizePt: Float = 18f,
)

data class Bullet(val text: String, val color: Int?, val sizePct: Float = 1f, val font: String? = null)

data class TextRun(
    val text: String,
    val sizePt: Float = 18f,
    val bold: Boolean = false,
    val italic: Boolean = false,
    val underline: Boolean = false,
    val strike: Boolean = false,
    val color: Int = 0xFF000000.toInt(),
    val font: String? = null,
    /** Superscript > 0, subscript < 0, as a fraction of the font size. */
    val baseline: Float = 0f,
    val highlight: Int? = null,
    /** Where the text goes when tapped, for text with a hyperlink. */
    val link: LinkTarget? = null,
)
