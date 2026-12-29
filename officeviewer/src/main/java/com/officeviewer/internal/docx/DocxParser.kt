package com.officeviewer.internal.docx

import com.officeviewer.internal.Hyperlinks
import com.officeviewer.model.LinkTarget
import com.officeviewer.OfficeReadException
import com.officeviewer.internal.ColorResolver
import com.officeviewer.internal.Colors
import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.Theme
import com.officeviewer.internal.chart.ChartParts
import com.officeviewer.internal.pptx.PptxParser
import com.officeviewer.internal.edit.WordList
import com.officeviewer.internal.edit.WordStructure
import com.officeviewer.internal.xml.Xml
import com.officeviewer.internal.xml.XElement
import com.officeviewer.model.BorderLine
import com.officeviewer.model.Borders
import com.officeviewer.model.Chart
import com.officeviewer.model.Diagram
import com.officeviewer.model.FieldType
import com.officeviewer.model.HAlign
import com.officeviewer.model.ImageData
import com.officeviewer.model.LineRule
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.PageSetup
import com.officeviewer.model.ParagraphProps
import com.officeviewer.model.PictureElement
import com.officeviewer.model.PictureLook
import com.officeviewer.model.RunProps
import com.officeviewer.model.TabAlign
import com.officeviewer.model.TabStop
import com.officeviewer.model.TablePart
import com.officeviewer.model.TextWrap
import com.officeviewer.model.VAlign
import com.officeviewer.model.VMerge
import com.officeviewer.model.VertAlign
import com.officeviewer.model.ChangeKind
import com.officeviewer.model.FormatAspect
import com.officeviewer.model.FormatDetail
import com.officeviewer.model.WordBlock
import com.officeviewer.model.WordChange
import com.officeviewer.model.WordComment
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordDrawing
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordNote
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.WordShapes
import com.officeviewer.model.WordTable
import com.officeviewer.model.WordTableCell
import com.officeviewer.model.WordTableRow
import com.officeviewer.model.WrapPoint

/** Parses WordprocessingML (DOCX). */
internal class DocxParser(
    private val pkg: OpcPackage,
    private val main: String,
    /** Pictures by part; an edit session shares them between reads, so they stay decoded. */
    private val imageCache: MutableMap<String, ImageData?> = HashMap(),
    /** Charts and diagrams likewise, so what holds them can be told not to have changed. */
    private val drawingCache: MutableMap<String, Any?> = HashMap(),
) {
    private val theme = Theme.parse(pkg.xml(pkg.relByType(main, "/theme")))
    private val styles = Styles(pkg.xml(pkg.relByType(main, "/styles")))
    private val numbering = Numbering(pkg.xml(pkg.relByType(main, "/numbering")))
    /** The text boxes of each part that say something of others. */
    private val linked = LinkedHashMap<String, MutableList<Pair<BoxLink, WordShapes>>>()
    private val shapeTypes = HashMap<String, Map<String, XElement>>()
    private val settings = pkg.xml(pkg.relByType(main, "/settings"))

    /** Word version the file was laid out for: 12 = 2007, 14 = 2010, 15 = 2013 and later. */
    private val compatibilityMode: Int = settings?.child("compat")?.children("compatSetting")
        ?.firstOrNull { it.attr("name") == "compatibilityMode" }?.intAttr("val") ?: 12

    /** Whether the file asks for changes to be tracked. */
    val tracksChanges: Boolean get() = settings?.child("trackRevisions")?.boolVal() == true

    private val changes = ArrayList<WordChange>()

    /** Reads the document; [edited], when given, stands for the main part's XML. A parser reads once. */
    fun parse(edited: XElement? = null): WordDocument {
        val doc = edited ?: pkg.xml(main) ?: throw OfficeReadException("Missing $main")
        val body = doc.child("body") ?: throw OfficeReadException("Document has no body")
        val sectPr = body.child("sectPr") ?: body.descendants("sectPr").lastOrNull()
        val page = parsePage(sectPr)
        val defaultTab = settings?.child("defaultTabStop")?.intAttr("val")
            ?.let { it / 20f }?.takeIf { it > 0 } ?: 36f
        footnotes.numbering(settings?.child("footnotePr"), sectPr?.child("footnotePr"))
        endnotes.numbering(settings?.child("endnotePr"), sectPr?.child("endnotePr"))
        val blocks = Reader(main, trackComments = true).blocks(body.children, null)
        val header = headerFooter(sectPr, "headerReference")
        val footer = headerFooter(sectPr, "footerReference")
        linked.values.forEach(DocxShapes::link)
        return WordDocument(
            format = OfficeFormat.DOCX,
            page = page,
            blocks = blocks,
            header = header,
            footer = footer,
            defaultTabPt = defaultTab,
            footnotes = footnotes.notes,
            endnotes = endnotes.notes,
            comments = comments.list,
            changes = changes,
        )
    }

    // ---------------------------------------------------------------- footnotes and endnotes

    /** Footnotes or endnotes: their part, how they are numbered, and those read so far in reference order. */
    private inner class Notes(relType: String, val endnote: Boolean) {
        val part: String? = pkg.relByType(main, relType)
        /** Notes in the part by id; separators and continuation notices are never referred to. */
        val byId: Map<String, XElement> by lazy {
            pkg.xml(part)?.children?.filter { it.attr("id") != null }?.associateBy { it.attr("id")!! } ?: emptyMap()
        }
        val notes = ArrayList<WordNote>()
        var format = if (endnote) "lowerRoman" else "decimal"
        var next = 1

        /** Number format and start: document settings first, then the section's own. */
        fun numbering(vararg prs: XElement?) {
            for (pr in prs) {
                pr ?: continue
                pr.child("numFmt")?.attr("val")?.let { format = it }
                pr.child("numStart")?.intAttr("val")?.let { next = it }
            }
        }

        fun label(n: Int): String = when (format) {
            "chicago" -> CHICAGO[(n - 1).mod(CHICAGO.size)].toString().repeat((n - 1) / CHICAGO.size + 1)
            else -> Numbering.format(n, format)
        }

        val tag = if (endnote) "Edn" else "Ftn"
    }

    private val footnotes = Notes("/footnotes", endnote = false)
    private val endnotes = Notes("/endnotes", endnote = true)

    /** Comments from comments.xml, indexed in the order the body refers to them. */
    private inner class Comments {
        private val byId: Map<String, XElement> by lazy {
            pkg.xml(pkg.relByType(main, "/comments"))?.children("comment")
                ?.mapNotNull { c -> c.attr("id")?.let { it to c } }?.toMap() ?: emptyMap()
        }
        val list = ArrayList<WordComment>()
        private val indexById = HashMap<String, Int>()
        val active = LinkedHashSet<Int>()
        val anchored = HashSet<Int>()

        fun register(id: String?): Int? {
            if (id == null) return null
            indexById[id]?.let { return it }
            val el = byId[id] ?: return null
            val author = (el.attr("author")?.takeIf { it.isNotBlank() } ?: el.attr("initials").orEmpty()).trim()
            val date = el.attr("date")?.takeIf { it.isNotBlank() }
            val idx = list.size
            list.add(WordComment(author, date, extractText(el), isResolved(el), id))
            indexById[id] = idx
            return idx
        }

        fun start(id: String?) { register(id)?.let { active.add(it) } }
        fun end(id: String?) { indexById[id]?.let { active.remove(it) } }

        /** commentsExtended.xml by paragraph id: the comment replied to, if any, and whether it is done. */
        private val extended: Map<String, Pair<String?, Boolean>> by lazy {
            pkg.xml(pkg.relByType(main, "/commentsExtended"))?.children("commentEx")?.mapNotNull { e ->
                val id = e.attr("paraId") ?: return@mapNotNull null
                id.uppercase() to (e.attr("paraIdParent")?.uppercase() to e.attr("done").isTrue())
            }?.toMap() ?: emptyMap()
        }

        /** Replies are as resolved as the comment that starts their thread. */
        private fun isResolved(comment: XElement): Boolean {
            var id = comment.children("p").lastOrNull()?.attr("paraId")?.uppercase() ?: return false
            repeat(extended.size) { id = extended[id]?.first ?: return extended[id]?.second == true }
            return false
        }

        private fun extractText(comment: XElement): String {
            val paras = ArrayList<String>()
            fun collectInlines(els: List<XElement>, sb: StringBuilder) {
                for (e in els) {
                    when (e.name) {
                        "r" -> for (c in e.children) when (c.name) {
                            "t" -> sb.append(c.text)
                            "tab", "ptab" -> sb.append('\t')
                            "br", "cr" -> sb.append('\n')
                            "noBreakHyphen" -> sb.append('‑')
                            "sym" -> c.attr("char")?.toIntOrNull(16)?.let { sb.append(symbolChar(it)) }
                        }
                        "hyperlink", "ins", "moveTo", "smartTag", "customXml", "fldSimple" -> collectInlines(e.children, sb)
                        "sdt" -> e.child("sdtContent")?.let { collectInlines(it.children, sb) }
                    }
                }
            }
            for (e in comment.children) {
                if (e.name == "p") {
                    val sb = StringBuilder()
                    collectInlines(e.children, sb)
                    paras.add(sb.toString())
                }
            }
            return paras.joinToString("\n").trim()
        }
    }

    private val comments = Comments()

    /** Run properties of a note mark: superscript, as Word's built-in reference style, when the file does not say. */
    private fun markProps(props: RunProps, rPr: XElement?): RunProps {
        if (props.vertAlign != VertAlign.BASELINE || rPr?.child("vertAlign") != null) return props
        val styled = rPr?.child("rStyle")?.attr("val")?.let { styles.chain(it).isNotEmpty() } ?: false
        return if (styled) props else props.copy(vertAlign = VertAlign.SUPERSCRIPT)
    }


    private fun headerFooter(sectPr: XElement?, refName: String): List<WordBlock> {
        val refs = sectPr?.children(refName) ?: return emptyList()
        val ref = refs.firstOrNull { it.attr("type") == "default" } ?: refs.firstOrNull() ?: return emptyList()
        val part = pkg.relTarget(main, ref.relAttr("id")) ?: return emptyList()
        val root = pkg.xml(part) ?: return emptyList()
        return Reader(part).blocks(root.children, null)
    }

    private fun parsePage(sectPr: XElement?): PageSetup {
        val sz = sectPr?.child("pgSz")
        val mar = sectPr?.child("pgMar")
        fun tw(e: XElement?, a: String, def: Float) = e?.intAttr(a)?.let { it / 20f } ?: def
        var w = tw(sz, "w", 612f)
        var h = tw(sz, "h", 792f)
        if (sz?.attr("orient") == "landscape" && w < h) { val t = w; w = h; h = t }
        return PageSetup(
            widthPt = w,
            heightPt = h,
            marginTopPt = kotlin.math.abs(tw(mar, "top", 72f)),
            marginBottomPt = kotlin.math.abs(tw(mar, "bottom", 72f)),
            marginLeftPt = tw(mar, "left", 72f),
            marginRightPt = tw(mar, "right", 72f),
            headerDistancePt = tw(mar, "header", 36f),
            footerDistancePt = tw(mar, "footer", 36f),
        )
    }

    // ---------------------------------------------------------------- properties

    private class ParaState(
        val props: ParagraphProps,
        val numId: Int? = null,
        val ilvl: Int? = null,
        val contextual: Boolean = false,
    )

    /**
     * Table-style formatting for one cell's content. [styleRPrs]/[stylePPrs] come from the table
     * style itself and sit between the document defaults and the paragraph style;
     * [rPrs]/[pPrs] are the conditional parts (header row, bands...) and win over the paragraph style.
     */
    private class TableCtx(
        val rPrs: List<XElement>,
        val pPrs: List<XElement>,
        val styleRPrs: List<XElement> = emptyList(),
        val stylePPrs: List<XElement> = emptyList(),
    )

    private fun applyRPr(base: RunProps, rPr: XElement?): RunProps {
        rPr ?: return base
        var r = base
        for (e in rPr.children) {
            r = when (e.name) {
                "rFonts" -> {
                    val f = e.attr("ascii") ?: e.attr("hAnsi")
                        ?: themeFont(e.attr("asciiTheme") ?: e.attr("hAnsiTheme"))
                    if (f != null) r.copy(fontFamily = f) else r
                }
                "b" -> r.copy(bold = e.boolVal())
                "i" -> r.copy(italic = e.boolVal())
                "u" -> r.copy(underline = e.attr("val").let { it != null && it != "none" })
                "strike", "dstrike" -> r.copy(strike = e.boolVal())
                "caps" -> r.copy(allCaps = e.boolVal())
                "vanish" -> r.copy(hidden = e.boolVal())
                "sz" -> e.intAttr("val")?.let { r.copy(sizePt = it / 2f) } ?: r
                "color" -> r.copy(color = wordColor(e))
                "textFill" -> TextEffects.filled(r, e, theme)
                "textOutline" -> TextEffects.outlined(r, e, theme)
                "highlight" -> r.copy(highlight = HIGHLIGHT[e.attr("val")])
                "shd" -> shading(e)?.let { r.copy(highlight = it) } ?: r
                "vertAlign" -> r.copy(
                    vertAlign = when (e.attr("val")) {
                        "superscript" -> VertAlign.SUPERSCRIPT
                        "subscript" -> VertAlign.SUBSCRIPT
                        else -> VertAlign.BASELINE
                    },
                )
                else -> r
            }
        }
        return r
    }

    /** While editing: how text without properties of its own looks in each paragraph read, by its id. */
    private val paragraphRuns = HashMap<Int, RunProps>()

    /** While editing: the style and list of each paragraph read. [styledList] when it is in the list by its style. */
    class Place(val style: String?, val numId: Int?, val level: Int, val styledList: Boolean)

    private val places = HashMap<Int, Place>()

    fun place(id: Int): Place? = places[id]

    fun structure(id: Int): WordStructure? {
        val place = places[id] ?: return null
        val list = place.numId?.takeIf { it != 0 }?.let { numbering.level(it, place.level) }
        return WordStructure(
            heading = headingOf(place.style),
            list = list?.let { if (it.numFmt == "bullet") WordList.BULLET else WordList.NUMBER },
            level = if (list == null) 0 else place.level,
        )
    }

    fun hasListLevel(numId: Int, level: Int): Boolean = numbering.level(numId, level) != null

    /** Id of the paragraph style named [name] in English, as Word keeps it in every language. */
    fun styleNamed(name: String): String? = styles.named(name)

    /** The style of a new paragraph after one with style [id], when that is another; "" for the default one. */
    fun nextStyle(id: String?): String? {
        val next = styles.next(id) ?: return null
        return if (next == id) null else if (next == styles.defaultPara) "" else next
    }

    /** How a run with properties [rPr] looks in paragraph [id]; by its styles alone unless [direct]. */
    fun runLook(id: Int, rPr: XElement?, direct: Boolean): RunProps {
        var props = paragraphRuns[id] ?: baseRun()
        for (s in styles.chain(rPr?.child("rStyle")?.attr("val"))) props = applyRPr(props, s.el.child("rPr"))
        return if (direct) applyRPr(props, rPr) else props
    }

    private fun themeFont(name: String?): String? = when {
        name == null -> null
        name.startsWith("major") -> theme.majorFont
        else -> theme.minorFont
    }

    private fun wordColor(e: XElement): Int? {
        val themeName = e.attr("themeColor")
        if (themeName != null) {
            val key = when (themeName) {
                "text1", "dark1" -> "dk1"
                "background1", "light1" -> "lt1"
                "text2", "dark2" -> "dk2"
                "background2", "light2" -> "lt2"
                "hyperlink" -> "hlink"
                "followedHyperlink" -> "folHlink"
                else -> themeName
            }
            var c = theme.colors[key]
            if (c != null) {
                e.attr("themeShade")?.toIntOrNull(16)?.let { c = Colors.mix(c!!, Colors.BLACK, it / 255f) }
                e.attr("themeTint")?.toIntOrNull(16)?.let { c = Colors.mix(c!!, Colors.WHITE, it / 255f) }
                return c
            }
        }
        val v = e.attr("val")
        return if (v == null || v == "auto") null else Colors.parseHex(v)
    }

    private fun shading(e: XElement?): Int? {
        e ?: return null
        val fill = e.attr("fill")
        if (fill != null && fill != "auto") return Colors.parseHex(fill)
        if (e.attr("val") == "solid") {
            return e.attr("color")?.takeIf { it != "auto" }?.let { Colors.parseHex(it) } ?: Colors.BLACK
        }
        return null
    }

    private fun applyPPr(base: ParaState, pPr: XElement?): ParaState {
        pPr ?: return base
        var p = base.props
        var numId = base.numId
        var ilvl = base.ilvl
        var contextual = base.contextual
        for (e in pPr.children) {
            when (e.name) {
                "jc" -> p = p.copy(
                    alignment = when (e.attr("val")) {
                        "center" -> HAlign.CENTER
                        "right", "end" -> HAlign.RIGHT
                        "both", "distribute", "lowKashida", "mediumKashida", "highKashida" -> HAlign.JUSTIFY
                        else -> HAlign.LEFT
                    },
                )
                "ind" -> {
                    (e.intAttr("left") ?: e.intAttr("start"))?.let { p = p.copy(indentLeftPt = it / 20f) }
                    (e.intAttr("right") ?: e.intAttr("end"))?.let { p = p.copy(indentRightPt = it / 20f) }
                    val hanging = e.intAttr("hanging")
                    if (hanging != null) {
                        p = p.copy(firstLinePt = -hanging / 20f)
                    } else {
                        e.intAttr("firstLine")?.let { p = p.copy(firstLinePt = it / 20f) }
                    }
                }
                "spacing" -> {
                    if (e.attr("beforeAutospacing").isTrue()) {
                        p = p.copy(spaceBeforePt = 14f)
                    } else {
                        e.intAttr("before")?.let { p = p.copy(spaceBeforePt = it / 20f) }
                    }
                    if (e.attr("afterAutospacing").isTrue()) {
                        p = p.copy(spaceAfterPt = 14f)
                    } else {
                        e.intAttr("after")?.let { p = p.copy(spaceAfterPt = it / 20f) }
                    }
                    e.intAttr("line")?.let { line ->
                        p = when (e.attr("lineRule")) {
                            "exact" -> p.copy(lineRule = LineRule.EXACT, lineSpacing = kotlin.math.abs(line) / 20f)
                            "atLeast" -> p.copy(lineRule = LineRule.AT_LEAST, lineSpacing = line / 20f)
                            else -> p.copy(lineRule = LineRule.AUTO, lineSpacing = line / 240f)
                        }
                    }
                }
                "shd" -> p = p.copy(shading = shading(e))
                "pageBreakBefore" -> p = p.copy(pageBreakBefore = e.boolVal())
                "contextualSpacing" -> contextual = e.boolVal()
                "numPr" -> {
                    e.child("numId")?.intAttr("val")?.let { numId = it }
                    e.child("ilvl")?.intAttr("val")?.let { ilvl = it }
                }
                "tabs" -> {
                    val tabs = p.tabs.toMutableList()
                    for (t in e.children("tab")) {
                        val pos = (t.intAttr("pos") ?: continue) / 20f
                        tabs.removeAll { kotlin.math.abs(it.positionPt - pos) < 0.5f }
                        val v = t.attr("val")
                        if (v == "clear") continue
                        val align = when (v) {
                            "center" -> TabAlign.CENTER
                            "right", "end" -> TabAlign.RIGHT
                            "decimal" -> TabAlign.DECIMAL
                            else -> TabAlign.LEFT
                        }
                        val leader = when (t.attr("leader")) {
                            "dot" -> '.'
                            "hyphen" -> '-'
                            "underscore" -> '_'
                            "middleDot" -> '·'
                            else -> null
                        }
                        tabs.add(TabStop(pos, align, leader))
                    }
                    p = p.copy(tabs = tabs.sortedBy { it.positionPt })
                }
            }
        }
        return ParaState(p, numId, ilvl, contextual)
    }

    private fun String?.isTrue() = this == "1" || this == "true" || this == "on"

    private fun baseRun(): RunProps = applyRPr(RunProps(fontFamily = "Times New Roman", sizePt = 10f), styles.docRPr)

    // ---------------------------------------------------------------- reader

    /** What differs between how text looked and how it does [now]. */
    private fun runDetails(was: RunProps, now: RunProps): List<FormatDetail> {
        val out = ArrayList<FormatDetail>()
        fun toggle(aspect: FormatAspect, a: Boolean, b: Boolean) {
            if (a != b) out.add(FormatDetail(aspect, on = b))
        }
        toggle(FormatAspect.BOLD, was.bold, now.bold)
        toggle(FormatAspect.ITALIC, was.italic, now.italic)
        toggle(FormatAspect.UNDERLINE, was.underline, now.underline)
        toggle(FormatAspect.STRIKE, was.strike, now.strike)
        if (was.fontFamily != now.fontFamily) out.add(FormatDetail(FormatAspect.FONT, name = now.fontFamily))
        if (was.sizePt != now.sizePt) out.add(FormatDetail(FormatAspect.SIZE, number = now.sizePt))
        if (was.color != now.color) out.add(FormatDetail(FormatAspect.COLOR, on = now.color != null, color = now.color))
        if (was.highlight != now.highlight) out.add(FormatDetail(FormatAspect.HIGHLIGHT, on = now.highlight != null, color = now.highlight))
        toggle(FormatAspect.ALL_CAPS, was.allCaps, now.allCaps)
        toggle(FormatAspect.HIDDEN, was.hidden, now.hidden)
        if (was.vertAlign != now.vertAlign) {
            val shown = if (now.vertAlign == VertAlign.BASELINE) was.vertAlign else now.vertAlign
            val aspect = if (shown == VertAlign.SUPERSCRIPT) FormatAspect.SUPERSCRIPT else FormatAspect.SUBSCRIPT
            out.add(FormatDetail(aspect, on = now.vertAlign != VertAlign.BASELINE))
        }
        return out.ifEmpty { listOf(FormatDetail(FormatAspect.OTHER)) }
    }

    /** What the style, the list and the properties of a paragraph come to. */
    private class ParagraphLook(
        val style: String?,
        /** Its text without properties of its own. */
        val run: RunProps,
        val state: ParaState,
        val numId: Int?,
        val level: Int,
        val list: Numbering.Level?,
        val styledList: Boolean,
    )

    private fun headingOf(style: String?): Int? {
        val name = styles.name(style)
        return when {
            style == null || name == null || style == styles.defaultPara || name == LIST_PARAGRAPH -> 0
            else -> HEADING.matchEntire(name)?.let { it.groupValues[1].toInt() }
        }
    }

    /** What differs between how a paragraph looked and how it does [now]. */
    private fun paragraphDetails(was: ParagraphLook, now: ParagraphLook): List<FormatDetail> {
        val out = ArrayList<FormatDetail>()
        val heading = headingOf(now.style)
        val restyled = was.style != now.style && (heading == null || heading != headingOf(was.style))
        if (restyled) {
            out.add(if (heading != null) FormatDetail(FormatAspect.HEADING, number = heading.toFloat()) else FormatDetail(FormatAspect.STYLE, name = styles.title(now.style)))
        }
        // A list that comes and goes with the style is part of it.
        val relisted = (was.list != null || now.list != null) && !(restyled && (was.list == null || was.styledList) && (now.list == null || now.styledList))
        if (relisted) {
            fun kind(l: Numbering.Level) = if (l.numFmt == "bullet") FormatAspect.BULLETS else FormatAspect.NUMBERS
            when {
                now.list == null -> out.add(FormatDetail(kind(was.list!!), on = false))
                was.list == null || kind(was.list) != kind(now.list) -> out.add(FormatDetail(kind(now.list)))
                was.level != now.level -> out.add(FormatDetail(FormatAspect.LIST_LEVEL, number = now.level + 1f))
                was.numId != now.numId -> out.add(FormatDetail(kind(now.list)))
            }
        }
        if (!restyled) {
            val a = was.state.props
            val b = now.state.props
            if (a.alignment != b.alignment) {
                out.add(
                    FormatDetail(
                        when (b.alignment) {
                            HAlign.LEFT -> FormatAspect.ALIGN_LEFT
                            HAlign.CENTER -> FormatAspect.ALIGN_CENTER
                            HAlign.RIGHT -> FormatAspect.ALIGN_RIGHT
                            HAlign.JUSTIFY -> FormatAspect.JUSTIFY
                        },
                    ),
                )
            }
            val indented = a.indentLeftPt != b.indentLeftPt || a.indentRightPt != b.indentRightPt || a.firstLinePt != b.firstLinePt
            if (indented && out.none { it.aspect == FormatAspect.BULLETS || it.aspect == FormatAspect.NUMBERS || it.aspect == FormatAspect.LIST_LEVEL }) {
                out.add(FormatDetail(FormatAspect.INDENT))
            }
            if (a.spaceBeforePt != b.spaceBeforePt || a.spaceAfterPt != b.spaceAfterPt || a.lineSpacing != b.lineSpacing || a.lineRule != b.lineRule) {
                out.add(FormatDetail(FormatAspect.SPACING))
            }
        }
        return out.ifEmpty { listOf(FormatDetail(FormatAspect.OTHER)) }
    }

    /** Reads block content of one part (body, header, footer); images resolve against [part]. */
    private inner class Reader(
        private val part: String,
        /** Inside a note: its mark, for w:footnoteRef/w:endnoteRef, and the bookmark of the text that refers to it. */
        private val noteMark: String? = null,
        private val noteBack: String? = null,
        private val trackComments: Boolean = false,
        private val trackChanges: Boolean = trackComments,
    ) {
        /** Reads a text box here: Word has changes in those of the body, but no comments. */
        private fun inBox() = Reader(part, trackChanges = trackChanges)

        private val fieldStack = ArrayList<FieldState>()
        private var pendingBreak = false
        /** The paragraph being read, as an editing session names it. */
        private var paragraphId = -1

        private fun change(e: XElement, lineEnd: Boolean = false): WordChange {
            val kind = if (e.name in DocxRevisions.INSERTED) ChangeKind.INSERTED else ChangeKind.DELETED
            val text = if (lineEnd) "" else textIn(e.children, withDeleted = kind == ChangeKind.DELETED)
            return made(e, kind, text, lineEnd).also { if (trackChanges && e !in folded) changes.add(it) }
        }

        private fun made(e: XElement, kind: ChangeKind, text: String, lineEnd: Boolean = false, formats: List<FormatDetail> = emptyList()) = WordChange(
            kind, e.attr("author").orEmpty(), e.attr("date")?.takeIf { it.isNotBlank() }, text, lineEnd, formats,
            id = e.editId.takeIf { it >= 0 }, paragraph = paragraphId.takeIf { it >= 0 },
        )

        private fun textIn(elements: List<XElement>, withDeleted: Boolean): String {
            val sb = StringBuilder()
            fun collect(x: XElement) {
                when (x.name) {
                    "t", "delText" -> sb.append(x.text)
                    "tab" -> sb.append('\t')
                    "br", "cr" -> sb.append('\n')
                    "drawing", "pict", "object", "footnoteReference", "endnoteReference" -> sb.append(DELETED_OBJECT)
                    "rPr", "pPr" -> Unit
                    else -> if (withDeleted || x.name !in DocxRevisions.DELETED) x.children.forEach { collect(it) }
                }
            }
            elements.forEach { collect(it) }
            return sb.toString()
        }

        /** A change of formatting, which a file keeps in each run it is in: those side by side are read as one. */
        private inner class Formatting(val change: WordChange) {
            val text = StringBuilder(change.text)
            val more = ArrayList<Int>()
            private val at = changes.size

            init {
                if (trackChanges) changes.add(change)
                formattings.add(this)
            }

            fun joins(other: WordChange) = change.author == other.author && change.date == other.date && change.formats == other.formats

            fun finished(): WordChange = change.copy(text = text.toString(), more = more).also { if (trackChanges) changes[at] = it }
        }

        /** The formatting changes of the paragraph being read, and the one that goes on if the next run has it too. */
        private val formattings = ArrayList<Formatting>()
        private var lastFormatting: Formatting? = null

        /** [base] as text with properties [rPr] looks, its character style included. */
        private fun styled(base: RunProps, rPr: XElement?): RunProps {
            var props = base
            rPr?.child("rStyle")?.attr("val")?.let { id ->
                for (s in styles.chain(id)) props = applyRPr(props, s.el.child("rPr"))
            }
            return applyRPr(props, rPr)
        }

        /** [props], the look of run [r], with the change that gave it, if any; [base] is that of the paragraph. */
        private fun formatted(r: XElement, base: RunProps, props: RunProps): RunProps {
            val e = r.child("rPr")?.child("rPrChange")
            if (e == null) {
                if (r.children.any { it.name != "rPr" && it.name != "lastRenderedPageBreak" }) lastFormatting = null
                return props
            }
            val text = if (suppressed()) "" else textIn(r.children, withDeleted = true)
            val change = made(e, ChangeKind.FORMATTED, "", formats = runDetails(styled(base, e.child("rPr")), props))
            val formatting = lastFormatting?.takeIf { it.joins(change) }?.also { it.more.addAll(listOfNotNull(change.id)) }
                ?: Formatting(change).also { lastFormatting = it }
            formatting.text.append(text)
            return props.copy(formatChanges = props.formatChanges + formatting.change)
        }

        /** Puts the changes of formatting as they ended up in [parts]. */
        private fun finishFormattings(parts: List<MutableList<WordInline>>) {
            if (formattings.isEmpty()) return
            val done = java.util.IdentityHashMap<WordChange, WordChange>()
            for (f in formattings) done[f.change] = f.finished()
            formattings.clear()
            lastFormatting = null
            fun RunProps.finished() = if (formatChanges.isEmpty()) this else copy(formatChanges = formatChanges.map { done[it] ?: it })
            for (part in parts) for ((i, x) in part.withIndex()) when (x) {
                is WordInline.Text -> part[i] = WordInline.Text(x.text, x.props.finished())
                is WordInline.Field -> part[i] = WordInline.Field(x.type, x.props.finished())
                is WordInline.NoteRef -> part[i] = WordInline.NoteRef(x.text, x.props.finished(), x.footnote)
                else -> Unit
            }
        }

        /** Bookmarks started in the paragraph being read. */
        private var bookmarks = ArrayList<String>()

        private fun linked(props: RunProps, link: LinkTarget?) = if (link == null) props else props.copy(link = link)

        /** Where a w:hyperlink goes: an address from the part's relationships, a bookmark, or both. */
        private fun hyperlinkTarget(e: XElement): LinkTarget? {
            val url = e.relAttr("id")?.let { pkg.rels(part)[it]?.target }
            return Hyperlinks.target(url, e.attr("anchor"))
        }

        private inner class FieldState {
            val instr = StringBuilder()
            var inResult = false
            var emitted = false
            /** For a HYPERLINK field, where its result text goes; known once the result starts. */
            var link: LinkTarget? = null
            val type: FieldType?
                get() = when (instr.trim().split(' ').firstOrNull()?.uppercase()) {
                    "PAGE" -> FieldType.PAGE
                    "NUMPAGES", "SECTIONPAGES" -> FieldType.NUM_PAGES
                    else -> null
                }
        }

        /** True while inside a field's code, or inside the result of a field we emitted ourselves. */
        private fun suppressed() = fieldStack.any { !it.inResult || it.emitted }

        fun blocks(elements: List<XElement>, tbl: TableCtx?): List<WordBlock> {
            val out = ArrayList<WordBlock>()
            val info = ArrayList<Pair<String?, Boolean>>()
            fun addAll(list: List<WordBlock>) {
                out.addAll(list)
                repeat(list.size) { info.add(null to false) }
            }
            for (e in elements) {
                when (e.name) {
                    "p" -> {
                        val (blocks, styleInfo) = paragraph(e, tbl)
                        for (b in blocks) {
                            out.add(b)
                            info.add(if (b is WordParagraph) styleInfo else (null to false))
                        }
                    }
                    "tbl" -> addAll(listOf(table(e)))
                    "sdt" -> e.child("sdtContent")?.let { addAll(blocks(it.children, tbl)) }
                    "customXml", "ins", "moveTo" -> addAll(blocks(e.children, tbl))
                    "commentRangeStart" -> if (trackComments) comments.start(e.attr("id"))
                    "commentRangeEnd" -> if (trackComments) comments.end(e.attr("id"))
                }
            }
            // contextualSpacing: no space between paragraphs of the same style.
            for (i in 0 until out.size - 1) {
                val a = out[i] as? WordParagraph ?: continue
                val b = out[i + 1] as? WordParagraph ?: continue
                val (sa, ca) = info[i]
                val (sb, cb) = info[i + 1]
                if (sa == null || sa != sb) continue
                if (ca) out[i] = WordParagraph(a.inlines, a.props.copy(spaceAfterPt = 0f), a.listLabel, a.listLabelRun, a.bookmarks, a.source)
                if (cb) out[i + 1] = WordParagraph(b.inlines, b.props.copy(spaceBeforePt = 0f), b.listLabel, b.listLabelRun, b.bookmarks, b.source)
            }
            return out
        }

        /** How a paragraph with properties [pPr] looks. */
        private fun paragraphLook(pPr: XElement?, tbl: TableCtx?): ParagraphLook {
            val styleId = pPr?.child("pStyle")?.attr("val") ?: styles.defaultPara
            val chain = styles.chain(styleId)

            var run = baseRun()
            var state = applyPPr(ParaState(ParagraphProps()), styles.docPPr)
            tbl?.stylePPrs?.forEach { state = applyPPr(state, it) }
            tbl?.styleRPrs?.forEach { run = applyRPr(run, it) }
            for (s in chain) {
                state = applyPPr(state, s.el.child("pPr"))
                run = applyRPr(run, s.el.child("rPr"))
            }
            tbl?.pPrs?.forEach { state = applyPPr(state, it) }
            tbl?.rPrs?.forEach { run = applyRPr(run, it) }

            // Numbering: level indents sit between the style and direct formatting.
            val directNum = pPr?.child("numPr")
            val styledNum = state.numId
            val numId = directNum?.child("numId")?.intAttr("val") ?: state.numId
            val ilvl = directNum?.child("ilvl")?.intAttr("val") ?: state.ilvl ?: 0
            val level = if (numId != null && numId != 0) numbering.level(numId, ilvl) else null
            if (level != null) state = applyPPr(state, level.pPr)
            state = applyPPr(state, pPr)
            return ParagraphLook(styleId, run, state, numId, ilvl, level, (styledNum ?: 0) != 0)
        }

        /** Returns the paragraph (split at page breaks) plus any text-box content after it. */
        private fun paragraph(p: XElement, tbl: TableCtx?): Pair<List<WordBlock>, Pair<String?, Boolean>> {
            val breakBefore = pendingBreak
            pendingBreak = false
            val pPr = p.child("pPr")
            val look = paragraphLook(pPr, tbl)
            val styleId = look.style
            val state = look.state
            val run = look.run
            val numId = look.numId
            val ilvl = look.level
            val level = look.list
            val markRun = applyRPr(run, pPr?.child("rPr"))

            var label: String? = null
            var labelRun: RunProps? = null
            if (level != null && numId != null) {
                val text = numbering.nextLabel(numId, ilvl)
                if (text != null) {
                    label = text + when (level.suff) {
                        "space" -> " "
                        "nothing" -> ""
                        else -> "\t"
                    }
                    labelRun = applyRPr(markRun.copy(underline = false), level.rPr)
                }
            }

            val parts = ArrayList<MutableList<WordInline>>()
            parts.add(ArrayList())
            val extraBlocks = ArrayList<WordBlock>()
            // Text boxes inside the paragraph read paragraphs of their own, with their own bookmarks.
            val outerBookmarks = bookmarks
            bookmarks = ArrayList()
            if (p.editId >= 0) {
                paragraphRuns[p.editId] = run
                places[p.editId] = Place(styleId, numId, ilvl, styledList = look.styledList)
            }
            paragraphId = p.editId
            val changed = pPr?.child("pPrChange")?.let { e ->
                val text = textIn(p.children, withDeleted = false)
                Formatting(made(e, ChangeKind.FORMATTED, text, formats = paragraphDetails(paragraphLook(e.child("pPr"), tbl), look)))
            }
            inlines(p.children, if (changed == null) run else run.copy(formatChanges = listOf(changed.change)), parts, extraBlocks)
            pPr?.child("rPr")?.child("rPrChange")?.let { e ->
                // How the line end looks hardly shows: it goes with the text before it, or with the paragraph.
                val change = made(e, ChangeKind.FORMATTED, "", lineEnd = true, formats = runDetails(applyRPr(run, e.child("rPr")), markRun))
                val with = lastFormatting?.takeIf { it.joins(change) } ?: changed?.takeIf { it.change.author == change.author }
                if (with != null) with.more.addAll(listOfNotNull(change.id)) else Formatting(change)
            }
            finishFormattings(parts)
            // A line end that someone added and another deleted has both changes, and shows the last. Those of whole rows show by the row.
            pPr?.child("rPr")?.children?.filter { it.name in DocxRevisions.INSERTED || it.name in DocxRevisions.DELETED }
                ?.map { it to change(it, lineEnd = true) }?.lastOrNull()?.takeIf { it.first !in folded }?.let { (_, it) -> text(parts, "¶", markRun.copy(change = it)) }
            val marks = bookmarks
            bookmarks = outerBookmarks

            val result = ArrayList<WordBlock>()
            parts.forEachIndexed { i, inl ->
                var props = state.props.copy(markRun = markRun)
                if (i == 0 && breakBefore) props = props.copy(pageBreakBefore = true)
                if (i > 0) props = props.copy(pageBreakBefore = true, spaceBeforePt = 0f)
                if (i < parts.size - 1) props = props.copy(spaceAfterPt = 0f)
                result.add(
                    WordParagraph(
                        mergeText(inl), props, if (i == 0) label else null, if (i == 0) labelRun else null,
                        if (i == 0) marks else emptyList(),
                        source = p.editId.takeIf { it >= 0 },
                    ),
                )
            }
            result.addAll(extraBlocks)
            // A section break that starts a new page acts like a page break after this paragraph.
            if (pPr?.child("sectPr")?.let { it.child("type")?.attr("val") != "continuous" } == true) {
                pendingBreak = true
            }
            return result to (styleId to state.contextual)
        }

        private fun inlines(
            elements: List<XElement>,
            paraRun: RunProps,
            parts: MutableList<MutableList<WordInline>>,
            extra: MutableList<WordBlock>,
        ) {
            for (e in elements) {
                when (e.name) {
                    "r" -> run(e, paraRun, parts, extra)
                    "hyperlink" -> inlines(e.children, linked(paraRun, hyperlinkTarget(e)), parts, extra)
                    "bookmarkStart" -> e.attr("name")?.takeIf { it.isNotEmpty() }?.let { bookmarks.add(it) }
                    "commentRangeStart" -> if (trackComments) comments.start(e.attr("id"))
                    "commentRangeEnd" -> if (trackComments) comments.end(e.attr("id"))
                    "smartTag", "customXml", "bdo", "dir" ->
                        inlines(e.children, paraRun, parts, extra)
                    "ins", "moveTo" -> inlines(e.children, paraRun.copy(change = change(e)), parts, extra)
                    "del", "moveFrom" -> deleted(e.children, paraRun.copy(change = change(e)), parts)
                    "sdt" -> e.child("sdtContent")?.let { inlines(it.children, paraRun, parts, extra) }
                    "fldSimple" -> {
                        val type = when (e.attr("instr")?.trim()?.split(' ')?.firstOrNull()?.uppercase()) {
                            "PAGE" -> FieldType.PAGE
                            "NUMPAGES", "SECTIONPAGES" -> FieldType.NUM_PAGES
                            else -> null
                        }
                        if (type != null) {
                            val rPr = e.descendants("rPr").firstOrNull()
                            for (r in e.children("r")) formatted(r, paraRun, styled(paraRun, r.child("rPr")))
                            parts.last().add(WordInline.Field(type, applyRPr(paraRun, rPr)))
                        } else {
                            val link = Hyperlinks.fieldLink(e.attr("instr").orEmpty())
                            inlines(e.children, linked(paraRun, link), parts, extra)
                        }
                    }
                    "oMathPara", "oMath" -> {
                        val text = e.descendants("t").joinToString("") { it.text }
                        if (text.isNotEmpty()) {
                            parts.last().add(WordInline.Text(text, paraRun.copy(italic = true, fontFamily = "Cambria Math")))
                        }
                    }
                }
            }
        }

        private fun run(
            r: XElement,
            paraRun: RunProps,
            parts: MutableList<MutableList<WordInline>>,
            extra: MutableList<WordBlock>,
        ) {
            val rPr = r.child("rPr")
            val props = formatted(r, paraRun, styled(paraRun, rPr))

            for (c in r.children) {
                when (c.name) {
                    "fldChar" -> {
                        when (c.attr("fldCharType")) {
                            "begin" -> fieldStack.add(FieldState())
                            "separate" -> fieldStack.lastOrNull()?.let { f ->
                                f.inResult = true
                                f.link = Hyperlinks.fieldLink(f.instr.toString())
                                val type = f.type
                                if (type != null && fieldStack.dropLast(1).none { !it.inResult || it.emitted }) {
                                    parts.last().add(WordInline.Field(type, props))
                                    f.emitted = true
                                }
                            }
                            "end" -> fieldStack.removeLastOrNull()?.let { f ->
                                val type = f.type
                                if (!f.inResult && type != null && !suppressed()) {
                                    parts.last().add(WordInline.Field(type, props))
                                }
                            }
                        }
                        continue
                    }
                    "instrText" -> {
                        fieldStack.lastOrNull()?.let { if (!it.inResult) it.instr.append(c.text) }
                        continue
                    }
                }
                if (suppressed() || props.hidden) continue
                val base = linked(props, fieldStack.lastOrNull { it.link != null }?.link)
                val props = if (trackComments && comments.active.isNotEmpty()) base.copy(comments = comments.active.toList()) else base
                when (c.name) {
                    "t" -> text(parts, c.text, props)
                    "tab", "ptab" -> text(parts, "\t", props)
                    "br" -> if (c.attr("type") == "page") parts.add(ArrayList()) else text(parts, "\n", props)
                    "cr" -> text(parts, "\n", props)
                    "noBreakHyphen" -> text(parts, "‑", props)
                    "sym" -> c.attr("char")?.toIntOrNull(16)?.let { text(parts, symbolChar(it).toString(), props) }
                    "drawing" -> drawing(c, parts.last(), extra)
                    "pict", "object" -> vml(c, parts.last(), extra)
                    "footnoteReference" -> noteRef(c, footnotes, markProps(props, rPr), parts.last())
                    "endnoteReference" -> noteRef(c, endnotes, markProps(props, rPr), parts.last())
                    "footnoteRef", "endnoteRef" -> if (!noteMark.isNullOrEmpty()) {
                        val back = noteBack?.let { LinkTarget.Bookmark(it) }
                        text(parts, noteMark, linked(markProps(props, rPr), back))
                    }
                    "commentReference" -> if (trackComments) {
                        val idx = comments.register(c.attr("id"))
                        if (idx != null && idx !in comments.anchored) {
                            comments.anchored.add(idx)
                            parts.last().add(WordInline.Text("\u00A0", base.copy(comments = listOf(idx))))
                        }
                    }
                }
            }
        }

        /** The text of a tracked deletion. What else it holds is only hinted at, and takes no number. */
        private fun deleted(elements: List<XElement>, paraRun: RunProps, parts: MutableList<MutableList<WordInline>>) {
            for (e in elements) {
                when (e.name) {
                    "commentRangeStart" -> if (trackComments) comments.start(e.attr("id"))
                    "commentRangeEnd" -> if (trackComments) comments.end(e.attr("id"))
                    "hyperlink", "smartTag", "customXml", "bdo", "dir", "ins", "del", "moveTo", "moveFrom" -> deleted(e.children, paraRun, parts)
                    "sdt" -> e.child("sdtContent")?.let { deleted(it.children, paraRun, parts) }
                    "r" -> {
                        var props = formatted(e, paraRun, styled(paraRun, e.child("rPr")))
                        if (suppressed() || props.hidden) continue
                        if (trackComments && comments.active.isNotEmpty()) props = props.copy(comments = comments.active.toList())
                        for (c in e.children) when (c.name) {
                            "delText", "t" -> text(parts, c.text, props)
                            "tab", "ptab" -> text(parts, "\t", props)
                            "br", "cr" -> text(parts, if (c.attr("type") == "page") " " else "\n", props)
                            "noBreakHyphen" -> text(parts, "‑", props)
                            "drawing", "pict", "object", "footnoteReference", "endnoteReference" -> text(parts, DELETED_OBJECT.toString(), props)
                        }
                    }
                }
            }
        }

        /**
         * A reference to a note: reads the note, numbered in reference order, and links mark and note both ways.
         * With customMarkFollows the author typed the mark in the runs that follow, and no number is used.
         */
        private fun noteRef(c: XElement, kind: Notes, props: RunProps, out: MutableList<WordInline>) {
            val el = kind.byId[c.attr("id") ?: return] ?: return
            val part = kind.part ?: return
            val custom = c.attr("customMarkFollows").isTrue()
            val mark = if (custom) "" else kind.label(kind.next++)
            val index = kind.notes.size
            val target = "_Note${kind.tag}$index"
            val back = "_NoteRef${kind.tag}$index"
            bookmarks.add(back)
            val blocks = Reader(part, mark, back).blocks(el.children, null)
            kind.notes.add(WordNote(withBookmark(blocks, target)))
            val link = LinkTarget.Bookmark(target)
            out.add(WordInline.NoteRef(mark, props.copy(link = link), if (kind.endnote) null else index))
        }

        private fun text(parts: MutableList<MutableList<WordInline>>, s: String, props: RunProps) {
            if (s.isNotEmpty()) {
                if (props.comments.isNotEmpty()) comments.anchored.addAll(props.comments)
                parts.last().add(WordInline.Text(s, props))
            }
        }

        private fun mergeText(list: List<WordInline>): List<WordInline> {
            val out = ArrayList<WordInline>(list.size)
            for (i in list) {
                val last = out.lastOrNull()
                if (i is WordInline.Text && last is WordInline.Text && last.props == i.props) {
                    out[out.size - 1] = WordInline.Text(last.text + i.text, i.props)
                } else {
                    out.add(i)
                }
            }
            return out
        }

        private fun image(id: String?): ImageData? {
            val target = pkg.relTarget(part, id) ?: return null
            return imageCache.getOrPut(target) {
                pkg.bytes(target)?.let { ImageData(it, target.substringAfterLast('.', "").lowercase()) }
            }
        }

        /** A chart part; one that cannot be read is left out rather than failing the document. */
        private fun chart(id: String): Chart? {
            val target = pkg.relTarget(part, id) ?: return null
            return drawingCache.getOrPut(target) {
                ChartParts.read(pkg, target, ColorResolver(theme))
            } as Chart?
        }

        private fun diagram(relIds: XElement, w: Float, h: Float): Diagram? =
            drawingCache.getOrPut("$part#${relIds.relAttr("dm")}#$w#$h") {
                PptxParser.parseDiagram(pkg, part, relIds, theme, w * EMU_PER_PT, h * EMU_PER_PT)
            } as Diagram?

        private fun drawing(d: XElement, out: MutableList<WordInline>, extra: MutableList<WordBlock>) {
            val container = d.child("inline") ?: d.child("anchor") ?: return
            val ext = container.child("extent")
            val w = (ext?.floatAttr("cx") ?: 0f) / EMU_PER_PT
            val h = (ext?.floatAttr("cy") ?: 0f) / EMU_PER_PT

            // A shape, a group of them or a canvas.
            container.path("graphic", "graphicData")?.children?.firstOrNull { it.name in WORD_SHAPES }?.let { shape ->
                if (container.child("docPr")?.attr("hidden").isTrue()) return
                val drawing = shapes(shape, "$w#$h", extra) { DocxShapes.read(pkg, part, shape, theme, w * EMU_PER_PT, h * EMU_PER_PT) } ?: return
                out.add(if (container.name == "anchor") floating(container, w, h, drawing = drawing) else WordInline.DrawingObject(drawing, w, h))
                return
            }
            // A chart (c:chart), a SmartArt diagram (dgm:relIds), else a picture.
            val gd = container.descendants("graphicData").firstOrNull()
            val saved = image(d.child(Xml.CHART_FALLBACK)?.descendants("blip")?.firstOrNull()?.relAttr("embed"))
            // Office's own picture of a chart is better than only the name of its kind.
            val chart = gd?.child("chart")?.relAttr("id")?.let { chart(it) }?.takeUnless { saved != null && ChartParts.isUnsupported(it) }
            val diagram = if (chart == null) {
                gd?.child("relIds")?.let { diagram(it, w, h) }
            } else {
                null
            }
            val img = if (chart != null || diagram != null) {
                null
            } else {
                val blip = container.descendants("blip").firstOrNull()
                blip?.let { image(it.relAttr("embed")) } ?: saved ?: return
            }
            if (w <= 0f || h <= 0f) return
            val look = if (img == null || img === saved) PictureLook.PLAIN else look(container, w, h)

            if (container.name == "anchor") {
                out.add(floating(container, w, h, img, chart, diagram, look = look))
            } else if (img != null) {
                out.add(WordInline.Image(img, w, h, look))
            } else if (chart != null) {
                out.add(WordInline.ChartObject(chart, w, h))
            } else if (diagram != null) {
                out.add(WordInline.DiagramObject(diagram, w, h))
            }
        }

        /** How the picture in [container], of [w] by [h] points, is shown. */
        private fun look(container: XElement, w: Float, h: Float): PictureLook {
            val pic = container.descendants("pic").firstOrNull() ?: return PictureLook.PLAIN
            val crop = pic.child("blipFill")?.child("srcRect")
            val xfrm = pic.path("spPr", "xfrm")
            fun side(name: String) = (crop?.floatAttr(name) ?: 0f) / 100000f
            val look = PictureLook(
                side("l"), side("t"), side("r"), side("b"),
                (xfrm?.floatAttr("rot") ?: 0f) / 60000f, xfrm?.attr("flipH").isTrue(), xfrm?.attr("flipV").isTrue(),
            )
            if (look.rotation % 360f == 0f) return look
            // Files say how much more room a turned picture takes; those for Word 2007 count from the picture before it is turned.
            val room = if (compatibilityMode < 14) look else look.withRoom(w, h)
            val more = container.children.firstOrNull { it.name.startsWith("wrap") }?.child("effectExtent") ?: container.child("effectExtent")
            fun extra(side: String) = ((more?.floatAttr(side) ?: 0f) / EMU_PER_PT).coerceIn(-MAX_EXTENT_PT, MAX_EXTENT_PT)
            val whole = room.copy(
                roomLeftPt = room.roomLeftPt + extra("l"), roomTopPt = room.roomTopPt + extra("t"),
                roomRightPt = room.roomRightPt + extra("r"), roomBottomPt = room.roomBottomPt + extra("b"),
            )
            return if (whole.roomWidth(w) > 0f && whole.roomHeight(h) > 0f) whole else room
        }

        private fun outline(polygon: XElement): List<WrapPoint>? {
            val points = polygon.children.filter { it.name == "start" || it.name == "lineTo" }
            return WrapPoint.outline(points.size) { i -> (points[i].intAttr("x") ?: 0) to (points[i].intAttr("y") ?: 0) }
        }

        private fun textWrap(anchor: XElement): TextWrap? {
            val e = anchor.children.firstOrNull { it.name.startsWith("wrap") && it.name != "wrapNone" } ?: return null
            // The distances said with the way of wrapping go before those of the object.
            fun distance(name: String) = ((e.floatAttr(name) ?: anchor.floatAttr(name) ?: 0f) / EMU_PER_PT).coerceIn(0f, MAX_DISTANCE_PT)
            return TextWrap(
                when (e.name) {
                    "wrapTopAndBottom" -> TextWrap.Kind.TOP_AND_BOTTOM
                    "wrapTight" -> TextWrap.Kind.TIGHT
                    "wrapThrough" -> TextWrap.Kind.THROUGH
                    else -> TextWrap.Kind.SQUARE
                },
                TextWrap.sides(e.attr("wrapText")),
                distance("distL"), distance("distT"), distance("distR"), distance("distB"),
                e.child("wrapPolygon")?.let(::outline),
            )
        }

        private fun floating(
            anchor: XElement,
            w: Float,
            h: Float,
            image: ImageData? = null,
            chart: Chart? = null,
            diagram: Diagram? = null,
            drawing: WordDrawing? = null,
            look: PictureLook = PictureLook.PLAIN,
        ): WordInline.Floating {
            val ph = anchor.child("positionH")
            val pv = anchor.child("positionV")
            // Word 2013 and later take no notice of an object that is not to be in its cell, nor does any of one placed by its line.
            val inCell = anchor.attr("layoutInCell").let { it == null || it.isTrue() } || compatibilityMode > 14 ||
                ph?.attr("relativeFrom") == "character" || pv?.attr("relativeFrom") == "line"
            return WordInline.Floating(
                image = image,
                widthPt = w,
                heightPt = h,
                xPt = (ph?.child("posOffset")?.text?.trim()?.toFloatOrNull() ?: 0f) / EMU_PER_PT,
                yPt = (pv?.child("posOffset")?.text?.trim()?.toFloatOrNull() ?: 0f) / EMU_PER_PT,
                hRelative = ph?.attr("relativeFrom") ?: "column",
                vRelative = pv?.attr("relativeFrom") ?: "paragraph",
                hAlign = ph?.child("align")?.text?.trim(),
                vAlign = pv?.child("align")?.text?.trim(),
                behindText = anchor.attr("behindDoc") == "1",
                chart = chart,
                diagram = diagram,
                wrap = look.turn(textWrap(anchor), w, h),
                drawing = drawing,
                order = anchor.attr("relativeHeight")?.trim()?.toLongOrNull() ?: 0,
                look = look,
                inCell = inCell,
            )
        }

        /**
         * What [read] gets from [e], with the text of its text boxes; null when that is nothing. Text of shapes that are not
         * shown goes to [extra], after the paragraph. Shapes read before are the same objects, told by [e] and [size].
         */
        @Suppress("UNCHECKED_CAST")
        private fun shapes(e: XElement, size: String, extra: MutableList<WordBlock>, read: () -> List<DrawnShape>): WordDrawing? {
            val texts = DocxShapes.texts(e)
            val key = StringBuilder(part).append("#shapes#").append(size).also { e.describe(it, DocxShapes.TEXT) }.toString()
            val layers = drawingCache.getOrPut(key) { runCatching { DocxShapes.layers(read()) }.getOrDefault(emptyList()) } as List<DocxShapes.Layer>
            fun blocks(i: Int) = inBox().blocks(texts[i].children, null)
            val shown = layers.mapNotNullTo(HashSet()) { it.text }
            for (i in texts.indices) if (i !in shown) extra.addAll(blocks(i))
            if (layers.isEmpty()) return null
            val drawing = DocxShapes.drawing(layers) { i, color -> blocks(i).let { if (color == null) it else colored(it, color) } }
            layers.forEachIndexed { i, l -> l.link?.let { linked.getOrPut(part) { ArrayList() }.add(it to drawing.layers[i]) } }
            return drawing
        }

        /** [blocks] with text of [color] where they do not say. */
        private fun colored(blocks: List<WordBlock>, color: Int): List<WordBlock> {
            fun of(p: RunProps) = if (p.color == null) p.copy(color = color) else p
            return blocks.map { b ->
                when (b) {
                    is WordParagraph -> WordParagraph(
                        b.inlines.map { i ->
                            when (i) {
                                is WordInline.Text -> WordInline.Text(i.text, of(i.props))
                                is WordInline.Field -> WordInline.Field(i.type, of(i.props))
                                else -> i
                            }
                        },
                        b.props, b.listLabel, b.listLabelRun?.let(::of), b.bookmarks, b.source,
                    )
                    is WordTable -> WordTable(
                        b.rows.map { r ->
                            WordTableRow(
                                r.cells.map { with(it) { WordTableCell(colored(this.blocks, color), gridSpan, vMerge, shading, borders, vAlign, marginLeftPt, marginRightPt, changes) } },
                                r.heightPt, r.exactHeight,
                            )
                        },
                        b.gridColumnsPt, b.alignment, b.indentPt,
                    )
                }
            }
        }

        /** The type of VML shapes with [id], which is anywhere in the part. */
        private fun shapeType(id: String): XElement? = shapeTypes.getOrPut(part) {
            val out = HashMap<String, XElement>()
            fun walk(e: XElement) {
                if (e.name == "shapetype") e.attr("id")?.let { if (it !in out) out[it] = e } else e.children.forEach(::walk)
            }
            pkg.xml(part)?.let(::walk)
            out
        }[id]

        private fun vml(e: XElement, out: MutableList<WordInline>, extra: MutableList<WordBlock>) {
            for (shape in e.children) {
                if (shape.name !in VmlShapes.SHAPES) continue
                val style = parseCssStyle(shape.attr("style"))
                // Read even when the shapes are known, for where they are.
                val drawn = runCatching { VmlShapes(::shapeType, ::image).read(shape) }.getOrNull()
                val drawing = shapes(shape, "", extra) { drawn?.shapes.orEmpty() }
                if (drawing == null || drawn == null) continue
                // A picture alone stays one.
                val alone = drawn.shapes.singleOrNull()?.takeIf { it.text == null }?.element as? PictureElement
                val look = alone?.let { PictureLook.of(it).withRoom(drawn.w, drawn.h) } ?: PictureLook.PLAIN
                val picture = alone?.image?.let { image(shape.child("imagedata")?.let { i -> i.relAttr("id") ?: i.attr("id") }) }
                if (style["position"] != "absolute") {
                    out.add(if (picture != null) WordInline.Image(picture, drawn.w, drawn.h, look) else WordInline.DrawingObject(drawing, drawn.w, drawn.h))
                    continue
                }
                fun relative(axis: String, line: String) = when (val r = style["mso-position-$axis-relative"]) {
                    null, "text", "char", "line" -> line
                    else -> r.split('-').mapIndexed { i, s -> if (i == 0) s else s.replaceFirstChar { it.uppercase() } }.joinToString("").removeSuffix("Area")
                }
                fun align(axis: String, names: Set<String>) = style["mso-position-$axis"]?.takeIf { it in names }
                val order = style["z-index"]?.toLongOrNull() ?: 0
                out.add(
                    WordInline.Floating(
                        picture, drawn.w, drawn.h, drawn.x, drawn.y,
                        hRelative = relative("horizontal", "column"),
                        vRelative = relative("vertical", "paragraph"),
                        hAlign = align("horizontal", setOf("left", "center", "right")),
                        vAlign = align("vertical", setOf("top", "center", "bottom")),
                        behindText = order < 0,
                        wrap = look.turn(vmlWrap(shape, style), drawn.w, drawn.h),
                        drawing = drawing.takeIf { picture == null },
                        order = order,
                        look = look,
                        inCell = shape.attr("allowincell") !in setOf("f", "false") || compatibilityMode > 14,
                    ),
                )
            }
            // What is not a shape, such as a control, may have text too.
            for (other in e.children) if (other.name !in VmlShapes.SHAPES) DocxShapes.texts(other).forEach { extra.addAll(inBox().blocks(it.children, null)) }
        }

        private fun vmlWrap(shape: XElement, style: Map<String, String>): TextWrap? {
            val e = shape.child("wrap") ?: return null
            val kind = when (e.attr("type")) {
                "square" -> TextWrap.Kind.SQUARE
                "tight" -> TextWrap.Kind.TIGHT
                "through" -> TextWrap.Kind.THROUGH
                "topAndBottom" -> TextWrap.Kind.TOP_AND_BOTTOM
                else -> return null
            }
            fun distance(side: String, usual: Float) = (style["mso-wrap-distance-$side"]?.let { cssLength(it) } ?: usual).coerceIn(0f, MAX_DISTANCE_PT)
            val corners = shape.attr("wrapcoords").orEmpty().split(' ', ',').mapNotNull { it.trim().toIntOrNull() }
            return TextWrap(
                kind, TextWrap.sides(e.attr("side")), distance("left", 9f), distance("top", 0f), distance("right", 9f), distance("bottom", 0f),
                WrapPoint.outline(corners.size / 2) { corners[it * 2] to corners[it * 2 + 1] },
            )
        }

        // ------------------------------------------------------------ tables

        private fun readBorders(el: XElement?, into: MutableMap<String, BorderLine?>) {
            el ?: return
            for (b in el.children) {
                val key = when (b.name) {
                    "start" -> "left"
                    "end" -> "right"
                    else -> b.name
                }
                into[key] = border(b)
            }
        }

        /** Changes of text that are part of a change of the row or column it is in. */
        private val folded: MutableSet<XElement> = java.util.Collections.newSetFromMap(java.util.IdentityHashMap())

        private fun cellsOf(tr: XElement): List<XElement> = tr.children.flatMap { c ->
            when (c.name) {
                "tc" -> listOf(c)
                "sdt" -> c.child("sdtContent")?.children("tc") ?: emptyList()
                else -> emptyList()
            }
        }

        /** The changes of a table: by the table, row or cell each is [of], and by the first one, where it is [listed]. */
        private inner class TableChanges(t: XElement, rows: List<XElement>) {
            private val of = java.util.IdentityHashMap<XElement, ArrayList<WordChange>>()
            private val listed = java.util.IdentityHashMap<XElement, ArrayList<WordChange>>()

            fun of(e: XElement): List<WordChange> = of[e].orEmpty()

            /** Lists the changes that start with [e]. */
            fun reach(e: XElement) {
                if (trackChanges) listed[e]?.let { changes.addAll(it) }
            }

            private fun sameHand(a: XElement, b: XElement) = a.attr("author") == b.attr("author") && a.attr("date") == b.attr("date")

            init {
                val formats = ArrayList<XElement>()
                fun changesIn(pr: XElement?) = pr?.children?.filterTo(formats) { it.name in DocxTable.PROPERTY_CHANGES && it.name != "tblGridChange" }
                changesIn(t.child("tblPr"))
                for (tr in rows) {
                    changesIn(tr.child("tblPrEx"))
                    changesIn(tr.child("trPr"))
                    for (tc in cellsOf(tr)) changesIn(tc.child("tcPr"))
                }
                formats.groupBy { it.attr("author") }.values.forEachIndexed { i, marks ->
                    // The change of the grid does not say who made it.
                    val all = if (i > 0) marks else marks + listOfNotNull(t.child("tblGrid")?.child("tblGridChange"))
                    val change = made(marks[0], ChangeKind.FORMATTED, "", formats = listOf(FormatDetail(FormatAspect.TABLE)))
                    put(change, all, listOf(t))
                }
                for (name in listOf("ins", "del")) {
                    val groups = ArrayList<ArrayList<Pair<XElement, XElement>>>()
                    var goesOn = false
                    for (tr in rows) {
                        val mark = tr.child("trPr")?.child(name)
                        if (mark != null) {
                            if (goesOn && sameHand(groups.last()[0].second, mark)) groups.last().add(tr to mark) else groups.add(arrayListOf(tr to mark))
                        }
                        goesOn = mark != null
                    }
                    for (g in groups) added(name == "ins", g, if (g.size == rows.size) TablePart.TABLE else TablePart.ROWS, g.size)
                }
                class Placed(val tc: XElement, val start: Int, val end: Int)
                val cells = rows.flatMap { tr ->
                    var at = tr.child("trPr")?.child("gridBefore")?.intAttr("val")?.coerceAtLeast(0) ?: 0
                    cellsOf(tr).map { tc -> Placed(tc, at, at + (tc.child("tcPr")?.child("gridSpan")?.intAttr("val")?.coerceAtLeast(1) ?: 1)).also { at = it.end } }
                }
                for (name in listOf("cellIns", "cellDel")) {
                    val marked = cells.mapNotNull { c -> c.tc.child("tcPr")?.child(name)?.let { c to it } }
                    for (hand in marked.groupBy { it.second.attr("author") to it.second.attr("date") }.values) {
                        for ((from, to) in DocxTable.overlapping(hand.map { it.first.start to it.first.end })) {
                            val g = hand.filter { it.first.start >= from && it.first.end <= to }.map { it.first.tc to it.second }
                            val whole = cells.count { it.start >= from && it.end <= to } == g.size
                            added(name == "cellIns", g, if (whole) TablePart.COLUMNS else TablePart.CELLS, if (whole) to - from else g.size)
                        }
                    }
                }
            }

            /** Puts rows or cells, with the mark of each, together as one change, with what its author did to the text in them. */
            private fun added(inserted: Boolean, marked: List<Pair<XElement, XElement>>, part: TablePart, count: Int) {
                val names = if (inserted) DocxRevisions.INSERTED + "cellIns" else DocxRevisions.DELETED + "cellDel"
                val author = marked[0].second.attr("author")
                val inner = ArrayList<XElement>()
                fun visit(e: XElement) {
                    if (e.name in names && e.attr("author") == author) inner.add(e)
                    for (c in e.children) visit(c)
                }
                // A column that a row goes through is a change of its own.
                for ((e, _) in marked) for (c in if (e.name == "tr") cellsOf(e) else listOf(e)) for (x in c.children) if (x.name != "tcPr") visit(x)
                val text = marked.flatMap { (e, _) -> if (e.name == "tr") cellsOf(e) else listOf(e) }
                    .map { textIn(it.children, withDeleted = !inserted) }.filter { it.isNotBlank() }.joinToString(" | ")
                val change = made(marked[0].second, if (inserted) ChangeKind.INSERTED else ChangeKind.DELETED, text).copy(tablePart = part, count = count)
                val outer = marked[0].second in folded
                put(change, marked.map { it.second } + inner, marked.map { it.first }, list = !outer)
                folded.addAll(inner)
            }

            private fun put(change: WordChange, marks: List<XElement>, places: List<XElement>, list: Boolean = true) {
                val first = places[0].descendants("p").firstOrNull { it.editId >= 0 }?.editId
                val whole = change.copy(paragraph = first, more = marks.drop(1).mapNotNull { m -> m.editId.takeIf { it >= 0 } })
                for (e in places) of.getOrPut(e) { ArrayList() }.add(whole)
                if (list) listed.getOrPut(places[0]) { ArrayList() }.add(whole)
            }
        }

        private fun table(t: XElement): WordTable {
            val tblPr = t.child("tblPr")
            val styleId = tblPr?.child("tblStyle")?.attr("val") ?: styles.defaultTable
            val chain = styles.chain(styleId)

            val tb = HashMap<String, BorderLine?>()
            var cellMarL = 5.4f
            var cellMarR = 5.4f
            fun margins(m: XElement?) {
                m ?: return
                (m.child("left") ?: m.child("start"))?.intAttr("w")?.let { cellMarL = it / 20f }
                (m.child("right") ?: m.child("end"))?.intAttr("w")?.let { cellMarR = it / 20f }
            }
            for (s in chain) {
                readBorders(s.el.path("tblPr", "tblBorders"), tb)
                margins(s.el.path("tblPr", "tblCellMar"))
            }
            readBorders(tblPr?.child("tblBorders"), tb)
            margins(tblPr?.child("tblCellMar"))

            val look = tblPr?.child("tblLook")
            fun lookFlag(name: String, bit: Int, default: Boolean): Boolean {
                look ?: return default
                look.attr(name)?.let { return it == "1" || it == "true" }
                val v = look.attr("val")?.toIntOrNull(16) ?: return default
                return v and bit != 0
            }
            val firstRow = lookFlag("firstRow", 0x20, true)
            val lastRow = lookFlag("lastRow", 0x40, false)
            val firstCol = lookFlag("firstColumn", 0x80, true)
            val lastCol = lookFlag("lastColumn", 0x100, false)
            val hBand = !lookFlag("noHBand", 0x200, false)
            val vBand = !lookFlag("noVBand", 0x400, true)

            val conditional = HashMap<String, XElement>()
            for (s in chain) for (c in s.el.children("tblStylePr")) c.attr("type")?.let { conditional[it] = c }

            val rowEls = t.children.flatMap { c ->
                when (c.name) {
                    "tr" -> listOf(c)
                    "sdt" -> c.child("sdtContent")?.children("tr") ?: emptyList()
                    else -> emptyList()
                }
            }
            var grid = t.child("tblGrid")?.children("gridCol")?.map { (it.intAttr("w") ?: 0) / 20f } ?: emptyList()
            if (grid.isEmpty() || grid.all { it == 0f }) {
                grid = rowEls.firstOrNull()?.children("tc")
                    ?.map { (it.path("tcPr", "tcW")?.intAttr("w") ?: 1440) / 20f }
                    ?: listOf(100f)
            }

            val rows = ArrayList<WordTableRow>()
            val nRows = rowEls.size
            val marks = TableChanges(t, rowEls)
            marks.reach(t)
            rowEls.forEachIndexed { ri, tr ->
                marks.reach(tr)
                val trPr = tr.child("trPr")
                val isHeaderRow = ri == 0 && firstRow
                val isLastRow = ri == nRows - 1 && lastRow && nRows > 1
                val bandIndex = ri - (if (firstRow) 1 else 0)
                val cells = ArrayList<WordTableCell>()
                trPr?.child("gridBefore")?.intAttr("val")?.takeIf { it > 0 }?.let {
                    cells.add(WordTableCell(emptyList(), gridSpan = it))
                }
                val tcs = cellsOf(tr)
                var gridCol = cells.sumOf { it.gridSpan }
                tcs.forEachIndexed { ci, tc ->
                    marks.reach(tc)
                    val tcPr = tc.child("tcPr")
                    val span = tcPr?.child("gridSpan")?.intAttr("val")?.coerceAtLeast(1) ?: 1
                    val types = ArrayList<String>()
                    types.add("wholeTable")
                    if (vBand) types.add(if (ci % 2 == 0) "band1Vert" else "band2Vert")
                    if (hBand && !isHeaderRow && !isLastRow && bandIndex >= 0) {
                        types.add(if (bandIndex % 2 == 0) "band1Horz" else "band2Horz")
                    }
                    if (firstCol && ci == 0) types.add("firstCol")
                    if (lastCol && ci == tcs.size - 1) types.add("lastCol")
                    if (isHeaderRow) types.add("firstRow")
                    if (isLastRow) types.add("lastRow")
                    val conds = types.mapNotNull { conditional[it] }

                    var shade: Int? = null
                    val cb = HashMap<String, BorderLine?>()
                    for (c in conds) {
                        c.path("tcPr", "shd")?.let { shade = shading(it) }
                        readBorders(c.path("tcPr", "tcBorders"), cb)
                    }
                    tcPr?.child("shd")?.let { shade = shading(it) }
                    readBorders(tcPr?.child("tcBorders"), cb)

                    val lastGrid = gridCol + span >= grid.size
                    fun pick(side: String, outer: String, inner: String, isOuter: Boolean): BorderLine? =
                        if (cb.containsKey(side)) cb[side] else tb[if (isOuter) outer else inner]
                    val borders = Borders(
                        top = pick("top", "top", "insideH", ri == 0),
                        bottom = pick("bottom", "bottom", "insideH", ri == nRows - 1),
                        left = pick("left", "left", "insideV", gridCol == 0),
                        right = pick("right", "right", "insideV", lastGrid),
                    )
                    val vMerge = tcPr?.child("vMerge")?.let {
                        if (it.attr("val") == "restart") VMerge.RESTART else VMerge.CONTINUE
                    } ?: VMerge.NONE
                    val vAlign = when (tcPr?.child("vAlign")?.attr("val")) {
                        "center" -> VAlign.CENTER
                        "bottom" -> VAlign.BOTTOM
                        else -> VAlign.TOP
                    }
                    var ml = cellMarL
                    var mr = cellMarR
                    tcPr?.child("tcMar")?.let { m ->
                        (m.child("left") ?: m.child("start"))?.intAttr("w")?.let { ml = it / 20f }
                        (m.child("right") ?: m.child("end"))?.intAttr("w")?.let { mr = it / 20f }
                    }
                    val ctx = TableCtx(
                        rPrs = conds.mapNotNull { it.child("rPr") },
                        pPrs = conds.mapNotNull { it.child("pPr") },
                        styleRPrs = chain.mapNotNull { it.el.child("rPr") },
                        stylePPrs = chain.mapNotNull { it.el.child("pPr") },
                    )
                    cells.add(
                        WordTableCell(
                            blocks = blocks(tc.children, ctx),
                            gridSpan = span,
                            vMerge = vMerge,
                            shading = shade,
                            borders = borders,
                            vAlign = vAlign,
                            marginLeftPt = ml,
                            marginRightPt = mr,
                            changes = marks.of(t) + marks.of(tr) + marks.of(tc),
                        ),
                    )
                    gridCol += span
                }
                val trH = trPr?.child("trHeight")
                rows.add(
                    WordTableRow(
                        cells,
                        heightPt = trH?.intAttr("val")?.let { it / 20f },
                        exactHeight = trH?.attr("hRule") == "exact",
                    ),
                )
            }
            val jc = when (tblPr?.child("jc")?.attr("val")) {
                "center" -> HAlign.CENTER
                "right", "end" -> HAlign.RIGHT
                else -> HAlign.LEFT
            }
            var indent = 0f
            for (s in chain) s.el.path("tblPr", "tblInd")?.intAttr("w")?.let { indent = it / 20f }
            tblPr?.child("tblInd")?.intAttr("w")?.let { indent = it / 20f }
            // Before Word 2013 (compatibilityMode < 15) the indent is measured to the text of
            // the first cell, so the border sits one cell margin left of the text margin.
            if (compatibilityMode < 15) {
                indent -= rows.firstOrNull()?.cells?.firstOrNull()?.marginLeftPt ?: cellMarL
            }
            return WordTable(rows, grid, jc, indent)
        }
    }

    private fun border(b: XElement): BorderLine? {
        val v = b.attr("val") ?: return null
        if (v == "nil" || v == "none") return null
        val w = (b.intAttr("sz") ?: 4) / 8f
        val color = b.attr("color")?.takeIf { it != "auto" }?.let { Colors.parseHex(it) } ?: Colors.BLACK
        val factor = if (v == "double") 3f else 1f
        return BorderLine(w * factor, color, dashed = v.contains("dash") || v.contains("dot"))
    }

    companion object {
        /** Stands for a picture, or a note's mark, in deleted text. */
        private const val DELETED_OBJECT = '▣'

        const val EMU_PER_PT = 12700f

        /** What a drawing holds when it is shapes: one, a group or a canvas. */
        private val WORD_SHAPES = setOf("wsp", "wgp", "wpc")

        /** The most Word allows between an object and the text around it. */
        const val MAX_DISTANCE_PT = 22 * 72f
        /** Farthest that the room of a picture goes beyond it. */
        private const val MAX_EXTENT_PT = 1584f
        const val LIST_PARAGRAPH = "list paragraph"
        private val HEADING = Regex("heading ([1-9])")

        /** [blocks] with bookmark [name] on their first paragraph, so links can jump there. */
        fun withBookmark(blocks: List<WordBlock>, name: String): List<WordBlock> {
            val i = blocks.indexOfFirst { it is WordParagraph }
            if (i < 0) return blocks
            val p = blocks[i] as WordParagraph
            return blocks.toMutableList().also {
                it[i] = WordParagraph(p.inlines, p.props, p.listLabel, p.listLabelRun, p.bookmarks + name, p.source)
            }
        }

        /** Word's "chicago" note marks; past the fourth note they double, then triple. */
        private val CHICAGO = charArrayOf('*', '†', '‡', '§')

        val HIGHLIGHT: Map<String?, Int> = mapOf(
            "yellow" to 0xFFFF00, "green" to 0x00FF00, "cyan" to 0x00FFFF, "magenta" to 0xFF00FF,
            "blue" to 0x0000FF, "red" to 0xFF0000, "darkBlue" to 0x000080, "darkCyan" to 0x008080,
            "darkGreen" to 0x008000, "darkMagenta" to 0x800080, "darkRed" to 0x800000,
            "darkYellow" to 0x808000, "darkGray" to 0x808080, "lightGray" to 0xC0C0C0,
            "black" to 0x000000, "white" to 0xFFFFFF,
        ).mapValues { it.value or 0xFF000000.toInt() }

        /** Maps Symbol/Wingdings private-use code points to visible Unicode. */
        fun symbolChar(code: Int): Char {
            if (code !in 0xF000..0xF0FF) return code.toChar()
            return when (code - 0xF000) {
                0xB7, 0x6C, 0x9F -> '•'
                0xA7, 0x6E -> '▪'
                0xD8 -> '➢'
                0xFC -> '✓'
                0xFB -> '✗'
                0x76 -> '❖'
                0x71 -> '❑'
                0xA8 -> '◦'
                0xE0 -> '→'
                0x2D -> '−'
                else -> '•'
            }
        }

        fun parseCssStyle(s: String?): Map<String, String> =
            s?.split(';')?.mapNotNull {
                val i = it.indexOf(':')
                if (i < 0) null else it.substring(0, i).trim().lowercase() to it.substring(i + 1).trim()
            }?.toMap() ?: emptyMap()

        /** CSS length to points. */
        fun cssLength(v: String): Float? {
            val numPart = v.takeWhile { it.isDigit() || it == '.' || it == '-' }
            val num = numPart.toFloatOrNull() ?: return null
            return when (v.drop(numPart.length).trim()) {
                "in" -> num * 72f
                "cm" -> num * 72f / 2.54f
                "mm" -> num * 72f / 25.4f
                "px" -> num * 0.75f
                else -> num
            }
        }
    }
}
