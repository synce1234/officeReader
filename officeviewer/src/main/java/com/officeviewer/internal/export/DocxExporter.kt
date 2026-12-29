package com.officeviewer.internal.export

import com.officeviewer.internal.diagram.DiagramMargins
import com.officeviewer.internal.docx.DocxParser
import com.officeviewer.internal.docx.DocxShapes
import com.officeviewer.internal.docx.TextEffects
import com.officeviewer.internal.edit.NewImage.Companion.EMU_PER_PT
import com.officeviewer.internal.edit.OpcMedia
import com.officeviewer.internal.export.PackageWriter.Companion.esc
import com.officeviewer.internal.export.PackageWriter.Companion.hex
import com.officeviewer.internal.vba.VbaProject
import com.officeviewer.model.BorderLine
import com.officeviewer.model.FieldType
import com.officeviewer.model.HAlign
import com.officeviewer.model.LineRule
import com.officeviewer.model.LinkTarget
import com.officeviewer.model.ParagraphProps
import com.officeviewer.model.PictureElement
import com.officeviewer.model.PictureLook
import com.officeviewer.model.RunProps
import com.officeviewer.model.ShapeElement
import com.officeviewer.model.SlideElement
import com.officeviewer.model.TabAlign
import com.officeviewer.model.Transform
import com.officeviewer.model.VAlign
import com.officeviewer.model.VMerge
import com.officeviewer.model.VertAlign
import com.officeviewer.model.WordArt
import com.officeviewer.model.WordBlock
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordListRef
import com.officeviewer.model.WordNote
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.WordPlacement
import com.officeviewer.model.WordTable
import com.officeviewer.model.WordTextBox
import com.officeviewer.model.WrapPoint
import com.officeviewer.model.at
import java.io.File
import kotlin.math.roundToInt
import kotlin.math.roundToLong

/**
 * Writes a [WordDocument] as a new DOCX package: text and its formatting, headings, lists, tables,
 * pictures, headers and footers, notes, comments, links and page setup, and
 * charts with the workbook of their data. SmartArt is left out.
 *
 * The model holds formatting already worked out, so the commonest look becomes the document's default,
 * the look of the first heading of each level its style, and paragraphs and text name only what differs.
 */
internal class DocxExporter private constructor(private val doc: WordDocument, private val pkg: PackageWriter, private val macros: VbaProject?) {

    private class Look(val para: ParagraphProps, val run: RunProps)

    private val shown = DrawingXml(pkg, "word/media")
    private val body = paragraphs(doc.blocks).toList()
    private val normal: Look = commonLook()
    private val headings: Map<Int, Look> = (1..9).mapNotNull { n ->
        body.firstOrNull { it.heading == n }?.let { p ->
            val run = p.inlines.firstNotNullOfOrNull { (it as? WordInline.Text)?.props } ?: p.props.markRun
            n to Look(
                p.props.copy(shading = null, pageBreakBefore = false, tabs = emptyList(), indentLeftPt = 0f, indentRightPt = 0f, firstLinePt = 0f),
                RunProps(run.fontFamily, run.sizePt, run.bold, run.italic, color = run.color, allCaps = run.allCaps),
            )
        }
    }.toMap()

    /** Lists in use: each list and way of referring to it, with the number the file gives it. */
    private val nums = LinkedHashMap<Pair<Int, Int>, Int>()
    private val abstracts = LinkedHashMap<Int, Int>()

    /** The comments that start before, and end after, a piece of the body's text. */
    private val commentStarts = HashMap<WordInline, MutableList<Int>>()
    private val commentEnds = HashMap<WordInline, MutableList<Int>>()

    private var nextId = 1

    private fun write() {
        placeComments()
        pkg.rel("", "officeDocument", MAIN)
        pkg.part(MAIN, if (macros == null) "$TYPE.document.main+xml" else MACRO_TYPE) { w ->
            w.write("<w:document $NS><w:body>")
            blocks(doc.blocks, MAIN, w::write)
            if (doc.blocks.lastOrNull() !is WordParagraph) w.write("<w:p/>")
            w.write(section())
            w.write("</w:body></w:document>")
        }
        headerFooter("hdr", "header", doc.header)
        headerFooter("ftr", "footer", doc.footer)
        notes("footnote", doc.footnotes)
        notes("endnote", doc.endnotes)
        comments()
        macros?.let { pkg.macros(MAIN, it) }
        pkg.rel(MAIN, "styles", "word/styles.xml")
        pkg.part("word/styles.xml", "$TYPE.styles+xml", styles())
        pkg.rel(MAIN, "settings", "word/settings.xml")
        pkg.part("word/settings.xml", "$TYPE.settings+xml", settings())
        if (nums.isNotEmpty()) {
            pkg.rel(MAIN, "numbering", "word/numbering.xml")
            pkg.part("word/numbering.xml", "$TYPE.numbering+xml", numbering())
        }
        pkg.finish()
    }

    // ------------------------------------------------------------------ parts

    private fun section(): String {
        val p = doc.page
        val refs = (if (doc.header.isEmpty()) "" else """<w:headerReference w:type="default" r:id="${pkg.rel(MAIN, "header", "word/header1.xml")}"/>""") +
            if (doc.footer.isEmpty()) "" else """<w:footerReference w:type="default" r:id="${pkg.rel(MAIN, "footer", "word/footer1.xml")}"/>"""
        val orient = if (p.widthPt > p.heightPt) """ w:orient="landscape"""" else ""
        return """<w:sectPr>$refs<w:pgSz w:w="${tw(p.widthPt)}" w:h="${tw(p.heightPt)}"$orient/>""" +
            """<w:pgMar w:top="${tw(p.marginTopPt)}" w:right="${tw(p.marginRightPt)}" w:bottom="${tw(p.marginBottomPt)}" """ +
            """w:left="${tw(p.marginLeftPt)}" w:header="${tw(p.headerDistancePt)}" w:footer="${tw(p.footerDistancePt)}" w:gutter="0"/></w:sectPr>"""
    }

    private fun headerFooter(root: String, name: String, content: List<WordBlock>) {
        if (content.isEmpty()) return
        val part = "word/${name}1.xml"
        pkg.part(part, "$TYPE.$name+xml") { w ->
            w.write("<w:$root $NS>")
            blocks(content, part, w::write)
            if (content.last() !is WordParagraph) w.write("<w:p/>")
            w.write("</w:$root>")
        }
    }

    private fun notes(kind: String, notes: List<WordNote>) {
        if (notes.isEmpty()) return
        val part = "word/${kind}s.xml"
        pkg.rel(MAIN, "${kind}s", part)
        pkg.part(part, "$TYPE.${kind}s+xml") { w ->
            w.write("<w:${kind}s $NS>")
            for ((id, mark) in listOf(-1 to "separator", 0 to "continuationSeparator")) {
                w.write("""<w:$kind w:type="$mark" w:id="$id"><w:p><w:r><w:$mark/></w:r></w:p></w:$kind>""")
            }
            notes.forEachIndexed { i, note ->
                w.write("""<w:$kind w:id="${i + 1}">""")
                blocks(note.blocks, part, w::write)
                if (note.blocks.lastOrNull() !is WordParagraph) w.write("<w:p/>")
                w.write("</w:$kind>")
            }
            w.write("</w:${kind}s>")
        }
    }

    private fun comments() {
        val used = commentStarts.values.flatten().toSortedSet()
        if (used.isEmpty()) return
        pkg.rel(MAIN, "comments", "word/comments.xml")
        pkg.part("word/comments.xml", "$TYPE.comments+xml") { w ->
            w.write("<w:comments $NS>")
            for (i in used) {
                val c = doc.comments[i]
                val date = c.date?.takeIf { DATE.matches(it) }?.let { """ w:date="$it"""" }.orEmpty()
                val initials = c.author.split(' ').mapNotNull { it.firstOrNull() }.joinToString("").take(9)
                w.write("""<w:comment w:id="$i" w:author="${esc(c.author)}"$date w:initials="${esc(initials)}">""")
                for (line in c.text.split('\n')) w.write("<w:p><w:r>${content(line)}</w:r></w:p>")
                w.write("</w:comment>")
            }
            w.write("</w:comments>")
        }
    }

    private fun settings(): String {
        fun separators(kind: String, notes: List<WordNote>) =
            if (notes.isEmpty()) "" else """<w:${kind}Pr><w:$kind w:id="-1"/><w:$kind w:id="0"/></w:${kind}Pr>"""
        return """<w:settings $NS><w:defaultTabStop w:val="${tw(doc.defaultTabPt)}"/>""" +
            separators("footnote", doc.footnotes) + separators("endnote", doc.endnotes) +
            """<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>"""
    }

    // ------------------------------------------------------------------ styles and lists

    private fun commonLook(): Look {
        val plain = body.filter { it.heading == 0 }
        fun <K> commonest(of: List<Pair<K, Int>>): K? =
            of.groupingBy { it.first }.fold(0) { n, e -> n + e.second }.maxByOrNull { it.value }?.key
        val run = commonest(plain.flatMap { p -> p.inlines.filterIsInstance<WordInline.Text>().map { (it.props.fontFamily to it.props.sizePt) to it.text.length } })
            ?: plain.firstOrNull()?.props?.markRun?.let { it.fontFamily to it.sizePt }
            ?: (null to 11f)
        val outside = doc.blocks.filterIsInstance<WordParagraph>().filter { it.heading == 0 && it.list == null }
        val para = commonest(
            outside.map { p -> with(p.props) { ParagraphProps(spaceBeforePt = spaceBeforePt, spaceAfterPt = spaceAfterPt, lineSpacing = lineSpacing, lineRule = lineRule) } to 1 },
        ) ?: ParagraphProps()
        return Look(para, RunProps(run.first ?: DEFAULT_FONT, run.second))
    }

    private fun styles(): String {
        val plain = RunProps(sizePt = -1f)
        return buildString {
            append("<w:styles $NS><w:docDefaults><w:rPrDefault><w:rPr>${runProps(normal.run, plain)}</w:rPr></w:rPrDefault>")
            append("<w:pPrDefault><w:pPr>${paraProps(normal.para, ParagraphProps(lineSpacing = -1f))}</w:pPr></w:pPrDefault></w:docDefaults>")
            append("""<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>""")
            append("""<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/></w:style>""")
            append("""<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/>""")
            append("""<w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>""")
            for ((n, look) in headings) {
                append("""<w:style w:type="paragraph" w:styleId="Heading$n"><w:name w:val="heading $n"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/>""")
                append("<w:pPr><w:keepNext/>${paraProps(look.para, normal.para)}<w:outlineLvl w:val=\"${n - 1}\"/></w:pPr>")
                append("<w:rPr>${runProps(look.run, normal.run)}</w:rPr></w:style>")
            }
            append("</w:styles>")
        }
    }

    private fun numberOf(ref: WordListRef): Int? {
        if (doc.lists[ref.list]?.getOrNull(ref.level) == null) return null
        abstracts.getOrPut(ref.list) { abstracts.size }
        return nums.getOrPut(ref.list to ref.use) { nums.size + 1 }
    }

    private fun numbering(): String = buildString {
        append("<w:numbering $NS>")
        for ((list, id) in abstracts) {
            val levels = doc.lists.getValue(list)
            append("""<w:abstractNum w:abstractNumId="$id"><w:multiLevelType w:val="${if (levels.size == 1) "singleLevel" else "multilevel"}"/>""")
            levels.forEachIndexed { i, l ->
                append("""<w:lvl w:ilvl="$i"><w:start w:val="${l.start.coerceAtLeast(0)}"/><w:numFmt w:val="${l.format}"/>""")
                if (l.suffix != "tab") append("""<w:suff w:val="${l.suffix}"/>""")
                append("""<w:lvlText w:val="${esc(l.text)}"/><w:lvlJc w:val="left"/><w:pPr>${indent(l.indentLeftPt, 0f, l.firstLinePt)}</w:pPr></w:lvl>""")
            }
            append("</w:abstractNum>")
        }
        for ((key, num) in nums) append("""<w:num w:numId="$num"><w:abstractNumId w:val="${abstracts[key.first]}"/></w:num>""")
        append("</w:numbering>")
    }

    // ------------------------------------------------------------------ properties

    /** What of [p] differs from [base], in the order the schema wants, up to the list the paragraph is in. */
    private fun paraProps(p: ParagraphProps, base: ParagraphProps, numbering: String = ""): String = buildString {
        if (p.pageBreakBefore != base.pageBreakBefore) append(flag("pageBreakBefore", p.pageBreakBefore))
        append(numbering)
        if (p.shading != base.shading) append(shading(p.shading))
        val cleared = base.tabs - p.tabs.toSet()
        val added = p.tabs - base.tabs.toSet()
        if (cleared.isNotEmpty() || added.isNotEmpty()) {
            append("<w:tabs>")
            for ((pos, xml) in (
                cleared.map { it.positionPt to """<w:tab w:val="clear" w:pos="${tw(it.positionPt)}"/>""" } +
                    added.map { t ->
                        val kind = when (t.align) {
                            TabAlign.LEFT -> "left"
                            TabAlign.CENTER -> "center"
                            TabAlign.RIGHT -> "right"
                            TabAlign.DECIMAL -> "decimal"
                        }
                        val leader = when (t.leader) {
                            '.' -> """ w:leader="dot""""
                            '-' -> """ w:leader="hyphen""""
                            '_' -> """ w:leader="underscore""""
                            '·' -> """ w:leader="middleDot""""
                            else -> ""
                        }
                        t.positionPt to """<w:tab w:val="$kind"$leader w:pos="${tw(t.positionPt)}"/>"""
                    }
                ).sortedBy { it.first }) append(xml)
            append("</w:tabs>")
        }
        val spacing = buildString {
            if (p.spaceBeforePt != base.spaceBeforePt) append(""" w:before="${tw(p.spaceBeforePt).coerceAtLeast(0)}"""")
            if (p.spaceAfterPt != base.spaceAfterPt) append(""" w:after="${tw(p.spaceAfterPt).coerceAtLeast(0)}"""")
            if (p.lineSpacing != base.lineSpacing || p.lineRule != base.lineRule) {
                val (rule, line) = when (p.lineRule) {
                    LineRule.AUTO -> "auto" to (p.lineSpacing * 240).roundToInt()
                    LineRule.EXACT -> "exact" to tw(p.lineSpacing)
                    LineRule.AT_LEAST -> "atLeast" to tw(p.lineSpacing)
                }
                append(""" w:line="$line" w:lineRule="$rule"""")
            }
        }
        if (spacing.isNotEmpty()) append("<w:spacing$spacing/>")
        // A list's own indents come between the style and the paragraph, so in a list they are always said.
        if (numbering.isNotEmpty() || p.indentLeftPt != base.indentLeftPt || p.indentRightPt != base.indentRightPt || p.firstLinePt != base.firstLinePt) {
            append(indent(p.indentLeftPt, p.indentRightPt, p.firstLinePt))
        }
        if (p.alignment != base.alignment) {
            val jc = when (p.alignment) {
                HAlign.LEFT -> "left"
                HAlign.CENTER -> "center"
                HAlign.RIGHT -> "right"
                HAlign.JUSTIFY -> "both"
            }
            append("""<w:jc w:val="$jc"/>""")
        }
    }

    private fun indent(left: Float, right: Float, first: Float): String {
        val line = if (first < 0) """w:hanging="${tw(-first)}"""" else """w:firstLine="${tw(first)}""""
        return """<w:ind w:left="${tw(left)}" w:right="${tw(right)}" $line/>"""
    }

    /** What of [r] differs from [base], in the order the schema wants. */
    private fun runProps(r: RunProps, base: RunProps, sayPosition: Boolean = false): String = buildString {
        val font = r.fontFamily ?: DEFAULT_FONT
        if (font != base.fontFamily) esc(font).let { append("""<w:rFonts w:ascii="$it" w:hAnsi="$it" w:eastAsia="$it" w:cs="$it"/>""") }
        if (r.bold != base.bold) append(flag("b", r.bold)).append(flag("bCs", r.bold))
        if (r.italic != base.italic) append(flag("i", r.italic)).append(flag("iCs", r.italic))
        if (r.allCaps != base.allCaps) append(flag("caps", r.allCaps))
        if (r.strike != base.strike) append(flag("strike", r.strike))
        if (r.hidden != base.hidden) append(flag("vanish", r.hidden))
        if (r.color != base.color) append("""<w:color w:val="${r.color?.let { hex(it) } ?: "auto"}"/>""")
        if (r.sizePt != base.sizePt) (r.sizePt * 2).roundToInt().coerceIn(2, 3276).let { append("""<w:sz w:val="$it"/><w:szCs w:val="$it"/>""") }
        val highlight = r.highlight?.let { HIGHLIGHTS[it] }
        if (highlight != null) append("""<w:highlight w:val="$highlight"/>""")
        if (r.underline != base.underline) append("""<w:u w:val="${if (r.underline) "single" else "none"}"/>""")
        if (r.highlight != null && highlight == null) append(shading(r.highlight))
        if (sayPosition || r.vertAlign != base.vertAlign) append("""<w:vertAlign w:val="${r.vertAlign.name.lowercase()}"/>""")
        if (r.effect != base.effect || r.color != base.color) append(TextEffects.write(r))
    }

    private fun flag(name: String, on: Boolean) = if (on) "<w:$name/>" else """<w:$name w:val="0"/>"""

    private fun shading(color: Int?) = """<w:shd w:val="clear" w:color="auto" w:fill="${color?.let { hex(it) } ?: "auto"}"/>"""

    // ------------------------------------------------------------------ content

    private fun blocks(blocks: List<WordBlock>, part: String, out: (String) -> Unit) {
        blocks.forEachIndexed { i, b ->
            when (b) {
                is WordParagraph -> out(paragraph(b, part))
                is WordTable -> {
                    // Word joins tables that touch.
                    if (blocks.getOrNull(i - 1) is WordTable) out("<w:p/>")
                    table(b, part, out)
                }
            }
        }
    }

    private fun paragraph(p: WordParagraph, part: String): String = buildString {
        val base = headings[p.heading] ?: normal
        val num = p.list?.let { ref -> numberOf(ref)?.let { """<w:numPr><w:ilvl w:val="${ref.level}"/><w:numId w:val="$it"/></w:numPr>""" } }
        append("<w:p>")
        val style = if (p.heading in headings) """<w:pStyle w:val="Heading${p.heading}"/>""" else ""
        val mark = runProps(p.props.markRun, base.run).let { if (it.isEmpty()) "" else "<w:rPr>$it</w:rPr>" }
        val pPr = style + paraProps(p.props, base.para, num.orEmpty()) + mark
        if (pPr.isNotEmpty()) append("<w:pPr>$pPr</w:pPr>")
        val marks = p.bookmarks.filterNot { it.startsWith(NOTE_BOOKMARK) }.map { it to nextId++ }
        for ((name, id) in marks) append("""<w:bookmarkStart w:id="$id" w:name="${esc(name)}"/>""")
        for ((_, id) in marks) append("""<w:bookmarkEnd w:id="$id"/>""")
        // A label of a list that is not known is kept as text.
        if (num == null && !p.listLabel.isNullOrBlank()) append(run(p.listLabelRun ?: p.props.markRun, base.run, content(p.listLabel)))
        var open: LinkTarget? = null
        for (inline in p.inlines) {
            val link = when (inline) {
                is WordInline.Text -> inline.props.link
                is WordInline.Field -> inline.props.link
                else -> null
            }?.takeUnless { it is LinkTarget.Bookmark && it.name.startsWith(NOTE_BOOKMARK) }
            if (link != open) {
                if (open != null) append("</w:hyperlink>")
                val start = link?.let { hyperlink(it, part) }
                start?.let { append(it) }
                open = link.takeIf { start != null }
            }
            append(inline(inline, base.run, part))
        }
        if (open != null) append("</w:hyperlink>")
        append("</w:p>")
    }

    private fun hyperlink(link: LinkTarget, part: String): String? = when (link) {
        is LinkTarget.Url -> pkg.link(part, link.url)?.let { """<w:hyperlink r:id="$it" w:history="1">""" }
        is LinkTarget.Bookmark -> """<w:hyperlink w:anchor="${esc(link.name)}" w:history="1">"""
        else -> null
    }

    private fun inline(i: WordInline, base: RunProps, part: String): String = when (i) {
        is WordInline.Text -> text(i, base)
        is WordInline.Field -> {
            val code = if (i.type == FieldType.PAGE) "PAGE" else "NUMPAGES"
            """<w:fldSimple w:instr=" $code ">${run(i.props, base, "<w:t>1</w:t>")}</w:fldSimple>"""
        }
        is WordInline.NoteRef -> {
            val target = (i.props.link as? LinkTarget.Bookmark)?.name.orEmpty()
            val kind = if (i.footnote != null) "footnote" else "endnote"
            val index = i.footnote ?: target.takeLastWhile { it.isDigit() }.toIntOrNull()
            val count = if (i.footnote != null) doc.footnotes.size else doc.endnotes.size
            // Notes can only be referred to from the body.
            if (index == null || index >= count || part != MAIN) "" else {
                val custom = if (i.text.isEmpty()) """ w:customMarkFollows="1"""" else ""
                run(i.props, base, """<w:${kind}Reference$custom w:id="${index + 1}"/>""", sayPosition = true)
            }
        }
        is WordInline.Image -> picture(i, part, i.placement)
        is WordInline.Floating -> i.content?.let { inline(it, base, part) }.orEmpty()
        is WordInline.DrawingObject -> shapes(i, part)
        is WordInline.ChartObject -> chart(i, part)
        is WordInline.DiagramObject -> diagram(i, part)
    }

    private fun text(t: WordInline.Text, base: RunProps): String {
        val link = t.props.link
        if (link is LinkTarget.Bookmark && link.name.startsWith("${NOTE_BOOKMARK}Ref")) {
            val kind = if (link.name.startsWith("${NOTE_BOOKMARK}RefEdn")) "endnoteRef" else "footnoteRef"
            return run(t.props, base, "<w:$kind/>", sayPosition = true)
        }
        val starts = commentStarts[t].orEmpty()
        val ends = commentEnds[t].orEmpty()
        // The reader stands a space in for a comment on no text.
        val body = if (t.text == "\u00A0" && ends.isNotEmpty() && starts == ends) "" else run(t.props, base, content(t.text))
        return starts.joinToString("") { """<w:commentRangeStart w:id="$it"/>""" } + body +
            ends.joinToString("") { """<w:commentRangeEnd w:id="$it"/><w:r><w:commentReference w:id="$it"/></w:r>""" }
    }

    private fun run(props: RunProps, base: RunProps, content: String, sayPosition: Boolean = false): String {
        val rPr = runProps(props, base, sayPosition)
        return "<w:r>" + (if (rPr.isEmpty()) "" else "<w:rPr>$rPr</w:rPr>") + content + "</w:r>"
    }

    /** Run content for [s], its tabs and line ends as elements. */
    private fun content(s: String): String = buildString {
        var from = 0
        for (i in 0..s.length) {
            val c = s.getOrNull(i)
            if (c != null && c != '\n' && c != '\t') continue
            if (i > from) append("""<w:t xml:space="preserve">${esc(s.substring(from, i))}</w:t>""")
            if (c == '\n') append("<w:br/>") else if (c == '\t') append("<w:tab/>")
            from = i + 1
        }
    }

    private fun chart(c: WordInline.ChartObject, part: String): String {
        val copy = c.copy?.invoke() ?: return c.preview?.let { picture(it, part, c.placement) } ?: ""
        val rel = pkg.chart(part, "word", copy)
        val graphic = """<a:graphic><a:graphicData uri="$CHART_NS"><c:chart xmlns:c="$CHART_NS" r:id="$rel"/></a:graphicData></a:graphic>"""
        return drawing("Chart", nextId++, emu(c.widthPt * EMU_PER_PT), emu(c.heightPt * EMU_PER_PT), graphic, c.placement)
    }

    private fun diagram(d: WordInline.DiagramObject, part: String): String {
        val copy = d.diagram.copy ?: return d.preview?.let { picture(it, part, d.placement) } ?: ""
        val graphic = pkg.diagram(part, "word", copy)
        val m = copy.margins
        return drawing("Diagram", nextId++, emu(d.diagram.widthEmu - m.left - m.right), emu(d.diagram.heightEmu - m.top - m.bottom), graphic, d.placement, m)
    }

    /** Shapes with their text, one by itself or several as a group. Versions of Word before 2010 show nothing of them. */
    private fun shapes(d: WordInline.DrawingObject, part: String): String {
        class Placed(val element: SlideElement, val box: WordTextBox?, val blocks: List<WordBlock>)
        val all = d.drawing.layers.flatMap { l ->
            l.shapes.elements.mapIndexed { i, e ->
                val last = i == l.shapes.elements.lastIndex
                Placed(e.at(e.xf.copy(x = e.xf.x + l.xPt * EMU_PER_PT, y = e.xf.y + l.yPt * EMU_PER_PT)), l.box.takeIf { last }, if (last) l.blocks else emptyList())
            }
        }
        val id = nextId++
        val parts = all.map { p ->
            when (val e = p.element) {
                is ShapeElement -> shape(e, p.box, p.blocks, part)
                is PictureElement -> pictureInGroup(e, part)
                else -> ""
            }
        }
        val alone = all.singleOrNull()?.element is ShapeElement
        val cx = emu(d.widthPt * EMU_PER_PT)
        val cy = emu(d.heightPt * EMU_PER_PT)
        val content = if (alone) parts.single() else {
            """<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="$cx" cy="$cy"/><a:chOff x="0" y="0"/><a:chExt cx="$cx" cy="$cy"/></a:xfrm></wpg:grpSpPr>${parts.joinToString("")}</wpg:wgp>"""
        }
        val (prefix, uri) = if (alone) "wps" to WPS_NS else "wpg" to WPG_NS
        val graphic = """<a:graphic><a:graphicData uri="$uri">$content</a:graphicData></a:graphic>"""
        return drawing(if (alone) "Shape" else "Group", id, cx, cy, graphic, d.placement, requires = prefix)
    }

    private fun shape(e: ShapeElement, box: WordTextBox?, blocks: List<WordBlock>, part: String): String {
        val id = nextId++
        val text = if (box == null) "" else buildString {
            append("<wps:txbx><w:txbxContent>")
            blocks(blocks, part) { append(it) }
            if (blocks.lastOrNull() !is WordParagraph) append("<w:p/>")
            append("</w:txbxContent></wps:txbx>")
        }
        val how = if (box == null) "" else {
            val anchor = when (box.anchor) {
                VAlign.TOP -> "t"
                VAlign.CENTER -> "ctr"
                VAlign.BOTTOM -> "b"
            }
            val (insets, turned) = DocxShapes.said(box, e)
            val vert = if (turned > 0) """ vert="vert"""" else if (turned < 0) """ vert="vert270"""" else ""
            val sides = listOf("lIns", "tIns", "rIns", "bIns").zip(insets).joinToString("") { (name, v) -> """ $name="${(v * EMU_PER_PT).roundToInt().coerceAtLeast(0)}"""" }
            """ rot="0"$vert wrap="square"$sides anchor="$anchor""""
        }
        return """<wps:wsp><wps:cNvPr id="$id" name="Shape $id"/><wps:cNvSpPr/><wps:spPr>${shown.shape(e, part)}</wps:spPr>$text<wps:bodyPr$how>${box?.art?.let(::warp).orEmpty()}<a:noAutofit/></wps:bodyPr></wps:wsp>"""
    }

    private fun warp(art: WordArt): String {
        val values = art.adjust.entries.joinToString("") { (name, v) -> """<a:gd name="${esc(name)}" fmla="val ${v.roundToInt()}"/>""" }
        return """<a:prstTxWarp prst="${esc(art.warp)}"><a:avLst>$values</a:avLst></a:prstTxWarp>"""
    }

    private fun pictureInGroup(e: PictureElement, part: String): String {
        val rel = pkg.image(part, "word/media", e.image) ?: return ""
        return picture(e, nextId++, rel)
    }

    private fun picture(e: PictureElement, id: Int, rel: String) =
        """<pic:pic><pic:nvPicPr><pic:cNvPr id="$id" name="Picture $id"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill>${shown.blip(e, rel)}</pic:blipFill><pic:spPr>${shown.picture(e)}</pic:spPr></pic:pic>"""

    private fun picture(i: WordInline.Image, part: String, place: WordPlacement?): String {
        val rel = pkg.image(part, "word/media", i.image) ?: return ""
        val cx = emu(i.widthPt * EMU_PER_PT)
        val cy = emu(i.heightPt * EMU_PER_PT)
        val id = nextId++
        val look = i.look
        val turned = Transform(0f, 0f, i.widthPt * EMU_PER_PT, i.heightPt * EMU_PER_PT, look.rotation, look.flipH, look.flipV)
        val pic = if (look == PictureLook.PLAIN) OpcMedia.picture("pic", id.toLong(), rel, 0, 0, cx, cy)
        else picture(PictureElement(turned, i.image, look.cropLeft, look.cropTop, look.cropRight, look.cropBottom), id, rel)
        val graphic = """<a:graphic><a:graphicData uri="${OpcMedia.PIC_NS}">$pic</a:graphicData></a:graphic>"""
        return drawing("Picture", id, cx, cy, graphic, place)
    }

    /** A length of something that cannot be without one, in EMU. */
    private fun emu(v: Float) = v.roundToLong().coerceAtLeast(1)

    /** [graphic] in a frame of [cx] by [cy] EMU that is in the line of text or, with [place], where that says. [margins] are around the frame. Only programs that know what [requires] stands for are to read it. */
    @Suppress("LongParameterList")
    private fun drawing(kind: String, id: Int, cx: Long, cy: Long, graphic: String, place: WordPlacement?, margins: DiagramMargins = DiagramMargins.NONE, requires: String? = null): String {
        val extent = """<wp:extent cx="$cx" cy="$cy"/>""" + with(margins) {
            """<wp:effectExtent l="${left.roundToLong()}" t="${top.roundToLong()}" r="${right.roundToLong()}" b="${bottom.roundToLong()}"/>"""
        }
        val content = """<wp:docPr id="$id" name="$kind $id"/><wp:cNvGraphicFramePr/>$graphic"""
        val frame = if (place == null) {
            """<wp:inline distT="0" distB="0" distL="0" distR="0">$extent$content</wp:inline>"""
        } else {
            fun position(axis: String, relative: String, align: String?, offset: Float) = """<wp:position$axis relativeFrom="$relative">""" +
                (if (align != null) "<wp:align>$align</wp:align>" else "<wp:posOffset>${offset.roundToLong()}</wp:posOffset>") + "</wp:position$axis>"
            val (left, top, right, bottom) = place.distances
            """<wp:anchor distT="$top" distB="$bottom" distL="$left" distR="$right" simplePos="0" relativeHeight="${place.order + 1}" """ +
                """behindDoc="${if (place.behindText) 1 else 0}" locked="0" layoutInCell="${if (place.inCell) 1 else 0}" allowOverlap="1"><wp:simplePos x="0" y="0"/>""" +
                position("H", place.hRelative, place.hAlign, place.xPt * EMU_PER_PT + margins.left) +
                position("V", place.vRelative, place.vAlign, place.yPt * EMU_PER_PT + margins.top) +
                extent + wrap(place) + content + "</wp:anchor>"
        }
        if (requires == null) return "<w:r><w:drawing>$frame</w:drawing></w:r>"
        return """<w:r><mc:AlternateContent><mc:Choice Requires="$requires"><w:drawing>$frame</w:drawing></mc:Choice><mc:Fallback/></mc:AlternateContent></w:r>"""
    }

    private fun wrap(place: WordPlacement): String {
        fun outline() = (place.outline ?: FRAME).let { it + it.first() }.withIndex().joinToString("", """<wp:wrapPolygon edited="0">""", "</wp:wrapPolygon>") { (i, p) ->
            """<wp:${if (i == 0) "start" else "lineTo"} x="${(p.x * WrapPoint.UNITS).roundToInt()}" y="${(p.y * WrapPoint.UNITS).roundToInt()}"/>"""
        }
        val sides = """wrapText="${place.wrapText}""""
        return when (place.wrap) {
            WordPlacement.Wrap.NONE -> "<wp:wrapNone/>"
            WordPlacement.Wrap.TOP_AND_BOTTOM -> "<wp:wrapTopAndBottom/>"
            WordPlacement.Wrap.SQUARE -> "<wp:wrapSquare $sides/>"
            WordPlacement.Wrap.TIGHT -> "<wp:wrapTight $sides>${outline()}</wp:wrapTight>"
            WordPlacement.Wrap.THROUGH -> "<wp:wrapThrough $sides>${outline()}</wp:wrapThrough>"
        }
    }

    private fun placeComments() {
        val first = LinkedHashMap<Int, WordInline>()
        val last = HashMap<Int, WordInline>()
        for (p in body) for (i in p.inlines) if (i is WordInline.Text) for (c in i.props.comments) {
            if (c !in doc.comments.indices) continue
            first.putIfAbsent(c, i)
            last[c] = i
        }
        for ((c, i) in first) commentStarts.getOrPut(i) { ArrayList() }.add(c)
        for ((c, i) in last) commentEnds.getOrPut(i) { ArrayList() }.add(c)
        commentEnds.values.forEach { it.sort() }
        commentStarts.values.forEach { it.sort() }
    }

    // ------------------------------------------------------------------ tables

    private fun table(t: WordTable, part: String, out: (String) -> Unit) {
        val grid = t.gridColumnsPt.map { tw(it).coerceAtLeast(1) }
        val first = t.rows.firstOrNull()?.cells?.firstOrNull() ?: return
        val jc = when (t.alignment) {
            HAlign.CENTER -> """<w:jc w:val="center"/>"""
            HAlign.RIGHT -> """<w:jc w:val="right"/>"""
            else -> ""
        }
        out(
            """<w:tbl><w:tblPr><w:tblW w:w="${grid.sum()}" w:type="dxa"/>$jc<w:tblInd w:w="${tw(t.indentPt)}" w:type="dxa"/><w:tblLayout w:type="fixed"/>""" +
                """<w:tblCellMar>${margins(first.marginLeftPt, first.marginRightPt)}</w:tblCellMar></w:tblPr>""" +
                "<w:tblGrid>" + grid.joinToString("") { """<w:gridCol w:w="$it"/>""" } + "</w:tblGrid>",
        )
        for (row in t.rows) {
            val after = grid.size - row.cells.sumOf { it.gridSpan }
            val height = row.heightPt?.let { """<w:trHeight w:val="${tw(it)}" w:hRule="${if (row.exactHeight) "exact" else "atLeast"}"/>""" }.orEmpty()
            val trPr = (if (after > 0) """<w:gridAfter w:val="$after"/>""" else "") + height
            out("<w:tr>" + if (trPr.isEmpty()) "" else "<w:trPr>$trPr</w:trPr>")
            var col = 0
            for (cell in row.cells) {
                val width = (col until (col + cell.gridSpan)).sumOf { grid.getOrElse(it) { 0 } }
                col += cell.gridSpan
                out(
                    buildString {
                        append("""<w:tc><w:tcPr><w:tcW w:w="$width" w:type="dxa"/>""")
                        if (cell.gridSpan > 1) append("""<w:gridSpan w:val="${cell.gridSpan}"/>""")
                        when (cell.vMerge) {
                            VMerge.RESTART -> append("""<w:vMerge w:val="restart"/>""")
                            VMerge.CONTINUE -> append("<w:vMerge/>")
                            VMerge.NONE -> Unit
                        }
                        with(cell.borders) { append("<w:tcBorders>${border("top", top)}${border("left", left)}${border("bottom", bottom)}${border("right", right)}</w:tcBorders>") }
                        cell.shading?.let { append(shading(it)) }
                        if (cell.marginLeftPt != first.marginLeftPt || cell.marginRightPt != first.marginRightPt) {
                            append("<w:tcMar>${margins(cell.marginLeftPt, cell.marginRightPt)}</w:tcMar>")
                        }
                        if (cell.vAlign != VAlign.TOP) append("""<w:vAlign w:val="${cell.vAlign.name.lowercase()}"/>""")
                        append("</w:tcPr>")
                    },
                )
                blocks(cell.blocks, part, out)
                if (cell.blocks.lastOrNull() !is WordParagraph) out("<w:p/>")
                out("</w:tc>")
            }
            out("</w:tr>")
        }
        out("</w:tbl>")
    }

    private fun margins(left: Float, right: Float) = """<w:left w:w="${tw(left)}" w:type="dxa"/><w:right w:w="${tw(right)}" w:type="dxa"/>"""

    private fun border(side: String, b: BorderLine?): String {
        b ?: return """<w:$side w:val="nil"/>"""
        val size = (b.widthPt * 8).roundToInt().coerceIn(2, 96)
        return """<w:$side w:val="${if (b.dashed) "dashed" else "single"}" w:sz="$size" w:space="0" w:color="${hex(b.color)}"/>"""
    }

    companion object {
        /** The outline of a frame. */
        private val FRAME = listOf(WrapPoint(0f, 0f), WrapPoint(0f, 1f), WrapPoint(1f, 1f), WrapPoint(1f, 0f))

        /** With [macros] the file is a .docm. */
        fun write(doc: WordDocument, target: File, macros: VbaProject? = null) = PackageWriter(target).use { DocxExporter(doc, it, macros).write() }

        private const val MAIN = "word/document.xml"
        private const val MACRO_TYPE = "application/vnd.ms-word.document.macroEnabled.main+xml"
        private const val TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml"
        private const val DEFAULT_FONT = "Times New Roman"

        /** The readers' own bookmarks between notes and the text that refers to them. */
        private const val NOTE_BOOKMARK = "_Note"
        private const val CHART_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
        private const val WPS_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
        private const val W14_NS = "http://schemas.microsoft.com/office/word/2010/wordml"
        private const val WPG_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
        private const val NS = """xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${PackageWriter.REL}" """ +
            """xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="${OpcMedia.A_NS}" xmlns:pic="${OpcMedia.PIC_NS}" """ +
            """xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="$WPS_NS" xmlns:wpg="$WPG_NS" xmlns:w14="$W14_NS" mc:Ignorable="w14""""
        private val DATE = Regex("""\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(\.\d+)?(Z|[+-]\d\d:\d\d)?""")
        private val HIGHLIGHTS: Map<Int, String> = DocxParser.HIGHLIGHT.entries.associate { (name, color) -> color to name!! }

        /** Points to twentieths of a point. */
        private fun tw(pt: Float): Int = (pt * 20).roundToInt()

        private fun paragraphs(blocks: List<WordBlock>): Sequence<WordParagraph> = sequence {
            for (b in blocks) when (b) {
                is WordParagraph -> yield(b)
                is WordTable -> for (r in b.rows) for (c in r.cells) yieldAll(paragraphs(c.blocks))
            }
        }
    }
}
