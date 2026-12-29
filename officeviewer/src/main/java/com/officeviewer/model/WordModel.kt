package com.officeviewer.model

import com.officeviewer.internal.chart.ChartCopy

/** A word-processing document (DOCX or DOC). */
class WordDocument(
    override val format: OfficeFormat,
    val page: PageSetup,
    val blocks: List<WordBlock>,
    val header: List<WordBlock> = emptyList(),
    val footer: List<WordBlock> = emptyList(),
    val defaultTabPt: Float = 36f,
    /** Footnotes in the order the text refers to them; each goes at the foot of the page that refers to it. */
    val footnotes: List<WordNote> = emptyList(),
    /** Endnotes in the order the text refers to them; they follow the last page of text. */
    val endnotes: List<WordNote> = emptyList(),
    /** Comments in the order the text refers to them. */
    val comments: List<WordComment> = emptyList(),
    /** Tracked changes of the text, in order, that were neither accepted nor rejected yet. */
    val changes: List<WordChange> = emptyList(),
) : OfficeDocument {
    /** For writing the document in another format: the levels of each list paragraphs are in (see [WordParagraph.list]). */
    internal var lists: Map<Int, List<WordListLevel>> = emptyMap()
}

/** One level of a list. In [text], "%1" to "%9" stand for the numbers of the levels; [format] is a name DOCX has for it. */
internal class WordListLevel(
    val start: Int,
    val format: String,
    val text: String,
    /** What follows the label: tab, space or nothing. */
    val suffix: String,
    val indentLeftPt: Float,
    val firstLinePt: Float,
)

/** A paragraph's place in [WordDocument.lists]: at [level] of [list], by the file's [use]th reference to a list. */
internal class WordListRef(val list: Int, val use: Int, val level: Int)

/** The text of one footnote or endnote. Its first paragraph starts with the note's mark. */
class WordNote(val blocks: List<WordBlock>)

/** One comment attached to text in a Word document. */
class WordComment(
    val author: String,
    val date: String? = null,
    val text: String,
    /** Whether its thread is marked as resolved. */
    val resolved: Boolean = false,
    /** What the file calls the comment by; null when the format has no such name. */
    val id: String? = null,
)

enum class ChangeKind { INSERTED, DELETED, FORMATTED }

/** What a change of formatting is about. */
enum class FormatAspect {
    BOLD, ITALIC, UNDERLINE, STRIKE, ALL_CAPS, HIDDEN, SUPERSCRIPT, SUBSCRIPT,
    /** Its [FormatDetail.number] is the size in points. */
    SIZE,
    /** Its [FormatDetail.color] is the colour, null for the automatic one. */
    COLOR, HIGHLIGHT,
    /** Its [FormatDetail.name] is the font. */
    FONT,
    /** Its [FormatDetail.number] is the heading's level, 0 for plain text. */
    HEADING,
    /** Its [FormatDetail.name] is the paragraph style. */
    STYLE,
    BULLETS, NUMBERS,
    /** Its [FormatDetail.number] is the level, from 1. */
    LIST_LEVEL,
    ALIGN_LEFT, ALIGN_CENTER, ALIGN_RIGHT, JUSTIFY, INDENT, SPACING,
    /** The properties of a table, its rows or its cells. */
    TABLE,
    /** Something the viewer does not show. */
    OTHER,
}

/** One thing that is different since a change of formatting: [on] tells whether it was turned on or off. */
data class FormatDetail(
    val aspect: FormatAspect,
    val on: Boolean = true,
    val number: Float? = null,
    val name: String? = null,
    /** ARGB. */
    val color: Int? = null,
)

/** What of a table was added or deleted as a whole. */
enum class TablePart { TABLE, ROWS, COLUMNS, CELLS }

/** A tracked change: text added, deleted or given another look, until someone accepts or rejects it. */
data class WordChange(
    val kind: ChangeKind,
    val author: String,
    /** As in the file: ISO 8601, in the author's local time. */
    val date: String?,
    val text: String,
    /** The change is of the line end that closes a paragraph, shown as "¶". */
    val isLineEnd: Boolean = false,
    /** For [ChangeKind.FORMATTED]: how [text] looks now that it did not before. */
    val formats: List<FormatDetail> = emptyList(),
    /** For rows, columns or cells added to a table or deleted from it: which of them, and how many; [text] is what they hold. */
    val tablePart: TablePart? = null,
    val count: Int = 0,
    /** In an editing session, names the change and the paragraph ([WordParagraph.source]) it is in. */
    internal val id: Int? = null,
    internal val paragraph: Int? = null,
    /** The ids of the other pieces the file keeps the change in. */
    internal val more: List<Int> = emptyList(),
)

/** Page size and margins in points. Defaults are US Letter with 1 inch margins. */
data class PageSetup(
    val widthPt: Float = 612f,
    val heightPt: Float = 792f,
    val marginTopPt: Float = 72f,
    val marginBottomPt: Float = 72f,
    val marginLeftPt: Float = 72f,
    val marginRightPt: Float = 72f,
    val headerDistancePt: Float = 36f,
    val footerDistancePt: Float = 36f,
) {
    val contentWidthPt: Float get() = (widthPt - marginLeftPt - marginRightPt).coerceAtLeast(36f)
    val contentHeightPt: Float get() = (heightPt - marginTopPt - marginBottomPt).coerceAtLeast(36f)
}

sealed interface WordBlock

class WordParagraph(
    val inlines: List<WordInline>,
    val props: ParagraphProps,
    /** Label drawn in the hanging indent, e.g. "1." or "•". */
    val listLabel: String? = null,
    val listLabelRun: RunProps? = null,
    /** Names of the bookmarks that start in this paragraph; hyperlinks can jump to them. */
    val bookmarks: List<String> = emptyList(),
    /** In an editing session, identifies the paragraph of the file this was read from; null when it cannot be edited. */
    val source: Int? = null,
) : WordBlock {
    /** The level of a heading, 0 for other text. Set, like [list], by readers of formats that are converted to be edited. */
    internal var heading: Int = 0
    internal var list: WordListRef? = null
}

class WordTable(
    val rows: List<WordTableRow>,
    /** Width of each grid column in points. */
    val gridColumnsPt: List<Float>,
    val alignment: HAlign = HAlign.LEFT,
    val indentPt: Float = 0f,
) : WordBlock

class WordTableRow(
    val cells: List<WordTableCell>,
    val heightPt: Float? = null,
    val exactHeight: Boolean = false,
)

enum class VMerge { NONE, RESTART, CONTINUE }

class WordTableCell(
    val blocks: List<WordBlock>,
    val gridSpan: Int = 1,
    val vMerge: VMerge = VMerge.NONE,
    val shading: Int? = null,
    val borders: Borders = Borders(),
    val vAlign: VAlign = VAlign.TOP,
    val marginLeftPt: Float = 5.4f,
    val marginRightPt: Float = 5.4f,
    /** The tracked changes that added or deleted the cell with its row or column, or changed the look of its table. */
    val changes: List<WordChange> = emptyList(),
)

sealed interface WordInline {
    class Text(val text: String, val props: RunProps) : WordInline
    class Image(val image: ImageData, val widthPt: Float, val heightPt: Float, val look: PictureLook = PictureLook.PLAIN) : WordInline {
        internal var placement: WordPlacement? = null
    }
    /** A chart in the text flow, sized like a picture. */
    class ChartObject(val chart: Chart, val widthPt: Float, val heightPt: Float) : WordInline {
        /** The picture kept with a chart embedded as an object, in place of it where the chart cannot be written. */
        internal var preview: Image? = null

        /** Makes the chart for a converted copy; only there when one is being made. */
        internal var copy: (() -> ChartCopy?)? = null
        internal var placement: WordPlacement? = null
    }
    /** A SmartArt diagram in the text flow, sized like a picture. */
    class DiagramObject(val diagram: Diagram, val widthPt: Float, val heightPt: Float) : WordInline {
        /** The picture kept with it in an old file, in place of it where it cannot be written. */
        internal var preview: Image? = null
        internal var placement: WordPlacement? = null
    }
    /** Shapes and text boxes in the text flow, sized like a picture. */
    class DrawingObject(val drawing: WordDrawing, val widthPt: Float, val heightPt: Float) : WordInline {
        internal var placement: WordPlacement? = null
    }

    /** Page number fields, resolved when the page is laid out. */
    class Field(val type: FieldType, val props: RunProps) : WordInline

    /**
     * Where the text refers to a note: its mark ("1", "iv", or a mark the author typed). [footnote] is
     * the index in [WordDocument.footnotes], so the note can be laid out on the same page; it is null for
     * an endnote.
     */
    class NoteRef(val text: String, val props: RunProps, val footnote: Int?) : WordInline

    /**
     * A picture, or a [chart] when [image] is null, placed at a fixed position, not in the text flow. [hRelative] is page, margin
     * or column; [vRelative] is page, margin or paragraph. [hAlign]/[vAlign] (left, center,
     * right / top, center, bottom) win over the offsets when set.
     */
    class Floating(
        val image: ImageData?,
        val widthPt: Float,
        val heightPt: Float,
        val xPt: Float,
        val yPt: Float,
        val hRelative: String,
        val vRelative: String,
        val hAlign: String?,
        val vAlign: String?,
        val behindText: Boolean,
        val chart: Chart? = null,
        val diagram: Diagram? = null,
        /** How text goes around it; null when it does not, but runs over or under it. */
        val wrap: TextWrap? = null,
        /** Shapes and text boxes, when there is nothing of the others. */
        val drawing: WordDrawing? = null,
        /** What has a higher one is drawn over what has a lower one. */
        val order: Long = 0,
        /** How [image] is shown. The size and the place are those before it is turned. */
        val look: PictureLook = PictureLook.PLAIN,
        /** In a cell of a table, its place is counted from the cell; otherwise from the page, as outside of tables. */
        val inCell: Boolean = true,
    ) : WordInline {
        /** What floats, as it would be in the text flow, with its placement; only there when read from an old file. */
        internal var content: WordInline? = null
    }
}

/** Shapes drawn in a document and the text in them, those further on over those before. Places are in points from the top left of the drawing. */
class WordDrawing(val layers: List<WordShapes>)

/**
 * Some shapes of a drawing, with their top left at ([xPt], [yPt]), and the text of the last of them: [blocks], in [box].
 * The text of [shapes] themselves is always empty.
 */
class WordShapes(val xPt: Float, val yPt: Float, val shapes: Diagram, val box: WordTextBox? = null, val blocks: List<WordBlock> = emptyList()) {
    /** The boxes that text runs through from the first to the next, and which of them this is; only the first has [blocks]. */
    internal var link: WordLink? = null
}

/** Text boxes that [blocks] fill one after the other. */
internal class WordChain(val blocks: List<WordBlock>, val boxes: List<WordTextBox>)

internal class WordLink(val chain: WordChain, val index: Int)

/** Room for text, turned [rotation] degrees clockwise about its middle. Its size and insets are those before that. */
data class WordTextBox(
    val xPt: Float,
    val yPt: Float,
    val widthPt: Float,
    val heightPt: Float,
    val rotation: Float = 0f,
    val insetLeftPt: Float = 7.2f,
    val insetTopPt: Float = 3.6f,
    val insetRightPt: Float = 7.2f,
    val insetBottomPt: Float = 3.6f,
    val anchor: VAlign = VAlign.TOP,
    /** How the text is stretched to fill the room; null for text that keeps its form. */
    val art: WordArt? = null,
)

/** Text drawn as WordArt: [warp] is the DrawingML name of how it is bent, such as "textArchUp", with the values that adjust it. */
data class WordArt(val warp: String, val adjust: Map<String, Float> = emptyMap())

/** The drawings in the paragraph's text and tied to it. */
internal fun WordParagraph.drawings(): List<WordDrawing> =
    inlines.mapNotNull { (it as? WordInline.Floating)?.drawing ?: (it as? WordInline.DrawingObject)?.drawing }

/** These blocks, each paragraph followed by what is in its text boxes. Text in cells of tables stays there. */
internal fun List<WordBlock>.withTextBoxes(): List<WordBlock> {
    if (none { b -> b is WordParagraph && b.drawings().isNotEmpty() }) return this
    return flatMap { b -> if (b !is WordParagraph) listOf(b) else listOf(b) + b.drawings().flatMap { d -> d.layers.flatMap { it.blocks.withTextBoxes() } } }
}

/** A corner of an outline, in parts of the width and height of the frame; it may be outside of that. */
data class WrapPoint(val x: Float, val y: Float) {
    internal companion object {
        /** What files measure an outline in: this many to the width and to the height. */
        const val UNITS = 21600

        private const val MOST = 200
        private const val FARTHEST = 10f

        /** The outline through [count] points in [UNITS]; null when that encloses nothing. Of very many it takes some. */
        fun outline(count: Int, point: (Int) -> Pair<Int, Int>): List<WrapPoint>? {
            if (count < 3) return null
            val step = (count + MOST - 1) / MOST
            val out = (0 until count step step).map { i ->
                val (x, y) = point(i)
                WrapPoint((x.toFloat() / UNITS).coerceIn(-FARTHEST, FARTHEST), (y.toFloat() / UNITS).coerceIn(-FARTHEST, FARTHEST))
            }
            val flat = out.maxOf { it.x } - out.minOf { it.x } < 0.001f || out.maxOf { it.y } - out.minOf { it.y } < 0.001f
            // Files may say the first corner again to close it.
            return if (flat) null else if (out.size > 3 && out.last() == out.first()) out.dropLast(1) else out
        }
    }
}

/** How text goes around an object, and how far it stays away from it on each side. */
data class TextWrap(
    val kind: Kind,
    val sides: Sides = Sides.BOTH,
    val leftPt: Float = 0f,
    val topPt: Float = 0f,
    val rightPt: Float = 0f,
    val bottomPt: Float = 0f,
    /** For [Kind.TIGHT] and [Kind.THROUGH]: the corners of what text goes around; null for the frame. */
    val outline: List<WrapPoint>? = null,
) {
    /** [TIGHT] and [THROUGH] follow the outline; only [THROUGH] has text in openings of it too. */
    enum class Kind { SQUARE, TOP_AND_BOTTOM, TIGHT, THROUGH }

    /** The sides that text is on; [LARGEST] is the one with more room. */
    enum class Sides { BOTH, LEFT, RIGHT, LARGEST }

    companion object {
        /** By the name that DOCX files have for them. */
        internal fun sides(name: String?): Sides = when (name) {
            "left" -> Sides.LEFT
            "right" -> Sides.RIGHT
            "largest" -> Sides.LARGEST
            else -> Sides.BOTH
        }
    }
}

/**
 * Where a copy of an old file puts something that is not in a line there. The rest as in [WordInline.Floating].
 */
internal class WordPlacement(
    val xPt: Float,
    val yPt: Float,
    val hRelative: String,
    val vRelative: String,
    val hAlign: String?,
    val vAlign: String?,
    val behindText: Boolean,
    val wrap: Wrap,
    /** The sides text is on, as DOCX files say it: bothSides, left, right or largest. */
    val wrapText: String,
    /** How far text stays away on the left, top, right and bottom, in EMU. */
    val distances: List<Int>,
    /** What has a higher one is drawn over what has a lower one. */
    val order: Int,
    val outline: List<WrapPoint>? = null,
    /** See [WordInline.Floating.inCell]. */
    val inCell: Boolean = true,
) {
    enum class Wrap { NONE, TOP_AND_BOTTOM, SQUARE, TIGHT, THROUGH }

    fun textWrap(): TextWrap? {
        val kind = when (wrap) {
            Wrap.NONE -> return null
            Wrap.TOP_AND_BOTTOM -> TextWrap.Kind.TOP_AND_BOTTOM
            Wrap.SQUARE -> TextWrap.Kind.SQUARE
            Wrap.TIGHT -> TextWrap.Kind.TIGHT
            Wrap.THROUGH -> TextWrap.Kind.THROUGH
        }
        val (left, top, right, bottom) = distances.map { it / 12700f }
        return TextWrap(kind, TextWrap.sides(wrapText), left, top, right, bottom, outline)
    }
}

enum class FieldType { PAGE, NUM_PAGES }

enum class TabAlign { LEFT, CENTER, RIGHT, DECIMAL }

/** A tab stop measured from the paragraph's left indent origin (the content left edge). */
data class TabStop(val positionPt: Float, val align: TabAlign, val leader: Char? = null)

enum class LineRule { AUTO, EXACT, AT_LEAST }

data class ParagraphProps(
    val alignment: HAlign = HAlign.LEFT,
    val indentLeftPt: Float = 0f,
    val indentRightPt: Float = 0f,
    /** Positive: first-line indent. Negative: hanging indent. */
    val firstLinePt: Float = 0f,
    val spaceBeforePt: Float = 0f,
    val spaceAfterPt: Float = 0f,
    /** For [LineRule.AUTO], a multiple of single spacing; otherwise points. */
    val lineSpacing: Float = 1f,
    val lineRule: LineRule = LineRule.AUTO,
    val shading: Int? = null,
    val pageBreakBefore: Boolean = false,
    val tabs: List<TabStop> = emptyList(),
    /** Run properties of the paragraph mark; sets the height of empty paragraphs. */
    val markRun: RunProps = RunProps(),
)

enum class VertAlign { BASELINE, SUPERSCRIPT, SUBSCRIPT }

data class RunProps(
    val fontFamily: String? = null,
    val sizePt: Float = 11f,
    val bold: Boolean = false,
    val italic: Boolean = false,
    val underline: Boolean = false,
    val strike: Boolean = false,
    val color: Int? = null,
    val highlight: Int? = null,
    val vertAlign: VertAlign = VertAlign.BASELINE,
    val allCaps: Boolean = false,
    val hidden: Boolean = false,
    /** Where the text goes when tapped, for text inside a hyperlink. */
    val link: LinkTarget? = null,
    /** Indices into [WordDocument.comments] attached to this text. */
    val comments: List<Int> = emptyList(),
    /** The tracked change this text is part of. Text of a [ChangeKind.DELETED] one is gone once that is accepted. */
    val change: WordChange? = null,
    /** The tracked changes that gave this text its look: that of its paragraph, and its own. */
    val formatChanges: List<WordChange> = emptyList(),
    /** What more there is to the look of the letters than a color. */
    val effect: TextEffect? = null,
)

/** Letters filled with [fill], or with nothing when they are [hollow], and with a line around them. */
data class TextEffect(val fill: Fill.Gradient? = null, val outline: LineStyle? = null, val hollow: Boolean = false) {
    internal fun orNull(): TextEffect? = takeIf { fill != null || outline != null || hollow }
}
