package com.officeviewer.internal.export

import com.officeviewer.internal.CfStyle
import com.officeviewer.internal.CondFormat
import com.officeviewer.internal.NumberFormatter
import com.officeviewer.internal.diagram.DiagramCopy
import com.officeviewer.internal.edit.FormulaShifter
import com.officeviewer.internal.edit.XmlDom
import com.officeviewer.internal.export.PackageWriter.Companion.esc
import com.officeviewer.internal.export.PackageWriter.Companion.hex
import com.officeviewer.internal.vba.VbaProject
import com.officeviewer.internal.xls.XlsFormulas
import com.officeviewer.internal.xlsx.XlsxCommentsPatcher
import com.officeviewer.internal.xlsx.XlsxSheetPatcher
import com.officeviewer.model.BorderLine
import com.officeviewer.model.Borders
import com.officeviewer.model.CellHAlign
import com.officeviewer.model.CellKind
import com.officeviewer.model.CellRange
import com.officeviewer.model.CellStyle
import com.officeviewer.model.ImageData
import com.officeviewer.model.LinkTarget
import com.officeviewer.model.Sheet
import com.officeviewer.model.SheetAnchorEnd
import com.officeviewer.model.SheetDiagram
import com.officeviewer.model.VAlign
import java.io.File
import java.io.Writer

/** A workbook to be written as XLSX: what [Sheet] holds for showing, and what it does not. */
internal class XlsxContent(
    val sheets: List<XlsxSheetContent>,
    val active: Int = 0,
    /** The look of a cell without one of its own. */
    val base: CellStyle = CellStyle(fontName = "Calibri"),
    val date1904: Boolean = false,
    val names: List<XlsxName> = emptyList(),
    /** What macros call the workbook. */
    val codeName: String? = null,
)

internal class XlsxSheetContent(
    /** Name, merged cells, links, comments, frozen panes and grid lines come from here. */
    val sheet: Sheet,
    /** By row, then column. */
    val cells: List<XlsxCell> = emptyList(),
    /** "hidden" or "veryHidden"; null for a sheet that shows. */
    val state: String? = null,
    val defaultColWidthPt: Float = 48f,
    val defaultRowHeightPt: Float = 15f,
    val columns: List<XlsxColumns> = emptyList(),
    val rows: Map<Int, XlsxRow> = emptyMap(),
    val formats: List<CondFormat> = emptyList(),
    /** The chart part of each of the sheet's charts, in their order; null for one that is left out. */
    val charts: List<String?> = emptyList(),
    /** What macros call the sheet. */
    val codeName: String? = null,
) {
    fun with(sheet: Sheet, charts: List<String?>) =
        XlsxSheetContent(sheet, cells, state, defaultColWidthPt, defaultRowHeightPt, columns, rows, formats, charts, codeName)
}

internal class XlsxCell(
    val row: Int,
    val col: Int,
    val kind: CellKind,
    /** The value as it is stored, without the number format; for a number see [number]. */
    val text: String,
    val number: Double,
    val style: CellStyle,
    val format: String?,
    val formula: String? = null,
)

/** Columns [first] to [last] with a width in characters. */
internal class XlsxColumns(val first: Int, val last: Int, val width: Float, val hidden: Boolean)

internal class XlsxRow(val heightPt: Float, val custom: Boolean, val hidden: Boolean)

/** A defined name; [sheet] is the index of the sheet it belongs to, or -1. */
internal class XlsxName(val name: String, val sheet: Int, val formula: String, val hidden: Boolean)

/** Writes [XlsxContent] as a new XLSX package. */
internal class XlsxExporter private constructor(private val book: XlsxContent, private val pkg: PackageWriter, private val macros: VbaProject?) {

    /** The distinct pieces styles.xml is made of, in the order they are first used. */
    private class Pool {
        private val ids = LinkedHashMap<String, Int>()
        fun id(xml: String): Int = ids.getOrPut(xml) { ids.size }
        val size: Int get() = ids.size
        override fun toString() = ids.keys.joinToString("")
    }

    private val fonts = Pool()
    private val fills = Pool().apply {
        id("""<fill><patternFill patternType="none"/></fill>""")
        id("""<fill><patternFill patternType="gray125"/></fill>""")
    }
    private val borders = Pool()
    private val xfs = Pool()
    private val dxfs = Pool()
    private val formats = LinkedHashMap<String, Int>()
    private val styles = HashMap<Pair<CellStyle, String?>, Int>()
    private val strings = LinkedHashMap<String, Int>()
    private var stringUses = 0
    private var chartCount = 0

    private fun write() {
        styleId(book.base, null)
        pkg.rel("", "officeDocument", MAIN)
        val ids = book.sheets.mapIndexed { i, s ->
            sheet(s, i)
            pkg.rel(MAIN, "worksheet", part(i))
        }
        pkg.part(MAIN, if (macros == null) "$TYPE.sheet.main+xml" else MACRO_TYPE) { w ->
            w.write("<workbook $NS><workbookPr${if (book.date1904) """ date1904="1"""" else ""}${codeName(book.codeName)}/>")
            w.write("""<bookViews><workbookView activeTab="${book.active}" firstSheet="0"/></bookViews><sheets>""")
            book.sheets.forEachIndexed { i, s ->
                val state = s.state?.let { """ state="$it"""" }.orEmpty()
                w.write("""<sheet name="${esc(s.sheet.name)}" sheetId="${i + 1}"$state r:id="${ids[i]}"/>""")
            }
            w.write("</sheets>")
            if (book.names.isNotEmpty()) {
                w.write("<definedNames>")
                for (n in book.names) {
                    val local = if (n.sheet >= 0) """ localSheetId="${n.sheet}"""" else ""
                    w.write("""<definedName name="${esc(n.name)}"$local${if (n.hidden) """ hidden="1"""" else ""}>${esc(n.formula)}</definedName>""")
                }
                w.write("</definedNames>")
            }
            w.write("""<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>""")
        }
        macros?.let { pkg.macros(MAIN, it) }
        pkg.rel(MAIN, "styles", "xl/styles.xml")
        pkg.part("xl/styles.xml", "$TYPE.styles+xml", styles())
        if (strings.isNotEmpty()) {
            pkg.rel(MAIN, "sharedStrings", "xl/sharedStrings.xml")
            pkg.part("xl/sharedStrings.xml", "$TYPE.sharedStrings+xml") { w ->
                w.write("""<sst xmlns="${XmlDom.SSML_NS}" count="$stringUses" uniqueCount="${strings.size}">""")
                for (s in strings.keys) w.write("""<si><t xml:space="preserve">${esc(s)}</t></si>""")
                w.write("</sst>")
            }
        }
        pkg.finish()
    }

    /** By this name the macros know the workbook or a sheet. */
    private fun codeName(name: String?): String = if (macros == null || name.isNullOrEmpty()) "" else """ codeName="${esc(name)}""""

    private fun part(index: Int) = "xl/worksheets/sheet${index + 1}.xml"

    // ------------------------------------------------------------------ sheets

    private fun sheet(s: XlsxSheetContent, index: Int) = pkg.part(part(index), "$TYPE.worksheet+xml") { w ->
        val sh = s.sheet
        w.write("<worksheet $NS>")
        codeName(s.codeName).let { if (it.isNotEmpty()) w.write("<sheetPr$it/>") }
        w.write("<sheetViews><sheetView")
        if (!sh.showGridLines) w.write(""" showGridLines="0"""")
        if (index == book.active) w.write(""" tabSelected="1"""")
        w.write(""" workbookViewId="0">""")
        if (sh.frozenRows > 0 || sh.frozenCols > 0) {
            val x = if (sh.frozenCols > 0) """ xSplit="${sh.frozenCols}"""" else ""
            val y = if (sh.frozenRows > 0) """ ySplit="${sh.frozenRows}"""" else ""
            val pane = (if (sh.frozenRows > 0) "bottom" else "top") + if (sh.frozenCols > 0) "Right" else "Left"
            w.write("""<pane$x$y topLeftCell="${XlsxSheetPatcher.cellRef(sh.frozenRows, sh.frozenCols)}" activePane="$pane" state="frozen"/>""")
            w.write("""<selection pane="$pane"/>""")
        }
        w.write("</sheetView></sheetViews>")
        w.write("""<sheetFormatPr defaultColWidth="${s.defaultColWidthPt / 0.75f / 7f}" defaultRowHeight="${s.defaultRowHeightPt}"/>""")
        if (s.columns.isNotEmpty()) {
            w.write("<cols>")
            for (c in s.columns.sortedBy { it.first }) {
                w.write("""<col min="${c.first + 1}" max="${c.last + 1}" width="${c.width}" customWidth="1"${if (c.hidden) """ hidden="1"""" else ""}/>""")
            }
            w.write("</cols>")
        }
        rows(s, w)
        val merges = sh.merges.filter { it.firstRow != it.lastRow || it.firstCol != it.lastCol }
        if (merges.isNotEmpty()) {
            w.write("""<mergeCells count="${merges.size}">""")
            for (m in merges) w.write("""<mergeCell ref="${ref(m)}"/>""")
            w.write("</mergeCells>")
        }
        for (f in s.formats) conditionalFormat(f, w)
        links(sh, part(index), w)
        drawing(s, index, w)
        if (sh.comments.isNotEmpty()) {
            val (notes, shapes) = XlsxCommentsPatcher.create(sh.comments, index + 1)
            val name = "xl/comments${index + 1}.xml"
            pkg.rel(part(index), "comments", name)
            pkg.later(name, "$TYPE.comments+xml", notes)
            val vml = "xl/drawings/vmlDrawing${index + 1}.vml"
            pkg.default("vml", "application/vnd.openxmlformats-officedocument.vmlDrawing")
            pkg.later(vml, null, shapes)
            w.write("""<legacyDrawing r:id="${pkg.rel(part(index), "vmlDrawing", vml)}"/>""")
        }
        w.write("</worksheet>")
    }

    private fun rows(s: XlsxSheetContent, w: Writer) {
        w.write("<sheetData>")
        val byRow = s.cells.groupBy { it.row }
        for (r in (byRow.keys + s.rows.keys).toSortedSet()) {
            w.write("""<row r="${r + 1}"""")
            s.rows[r]?.let {
                w.write(""" ht="${it.heightPt}"""")
                if (it.custom) w.write(""" customHeight="1"""")
                if (it.hidden) w.write(""" hidden="1"""")
            }
            w.write(">")
            byRow[r]?.forEach { cell(it, w) }
            w.write("</row>")
        }
        w.write("</sheetData>")
    }

    private fun cell(c: XlsxCell, w: Writer) {
        w.write("""<c r="${XlsxSheetPatcher.cellRef(c.row, c.col)}" s="${styleId(c.style, c.format)}"""")
        val formula = c.formula?.let { "<f>${esc(it)}</f>" }.orEmpty()
        val (type, value) = when (c.kind) {
            CellKind.NUMBER -> if (c.number.isFinite()) null to XlsFormulas.number(c.number) else "e" to "#NUM!"
            CellKind.BOOLEAN -> "b" to if (c.text == "TRUE") "1" else "0"
            CellKind.ERROR -> "e" to c.text
            CellKind.TEXT -> if (c.formula != null) {
                "str" to c.text
            } else {
                stringUses++
                "s" to strings.getOrPut(c.text) { strings.size }.toString()
            }
            CellKind.EMPTY -> if (c.formula != null) "str" to "" else null to null
        }
        if (type != null) w.write(""" t="$type"""")
        if (value == null) w.write("/>") else w.write(">$formula<v>${esc(value)}</v></c>")
    }

    private fun conditionalFormat(f: CondFormat, w: Writer) {
        val first = f.ranges.first()
        w.write("""<conditionalFormatting sqref="${f.ranges.joinToString(" ") { ref(it) }}">""")
        for (r in f.rules) {
            val dxf = r.style?.let { """ dxfId="${dxfs.id(dxf(it))}"""" }.orEmpty()
            val operator = r.operator?.let { """ operator="$it"""" }.orEmpty()
            w.write("""<cfRule type="${r.type}"$dxf priority="${r.priority}"$operator>""")
            // XLSX writes the formulas for the first cell of the ranges.
            for (x in r.formulas) w.write("<formula>${esc(FormulaShifter.offsetRelative(x, first.firstRow - f.baseRow, first.firstCol - f.baseCol))}</formula>")
            w.write("</cfRule>")
        }
        w.write("</conditionalFormatting>")
    }

    private fun links(sheet: Sheet, part: String, w: Writer) {
        val links = sheet.links.mapNotNull { l ->
            when (val t = l.target) {
                is LinkTarget.Url -> pkg.link(part, t.url)?.let { """<hyperlink ref="${ref(l.range)}" r:id="$it"/>""" }
                is LinkTarget.Cell -> """<hyperlink ref="${ref(l.range)}" location="${esc(t.reference)}"/>"""
                else -> null
            }
        }
        if (links.isNotEmpty()) w.write(links.joinToString("", "<hyperlinks>", "</hyperlinks>"))
    }

    /** Something over the cells: where it starts, where it ends or how large it is, and what it is, given its id. */
    private class Placed(
        val row: Int,
        val col: Int,
        val xPt: Float,
        val yPt: Float,
        val end: SheetAnchorEnd?,
        val widthPt: Float,
        val heightPt: Float,
        val content: (Int) -> String?,
    )

    /** Writes the sheet's charts, SmartArt and pictures, with the drawing that places them. */
    private fun drawing(s: XlsxSheetContent, index: Int, w: Writer) {
        val drawing = "xl/drawings/drawing${index + 1}.xml"
        val placed = s.sheet.charts.zip(s.charts).mapNotNull { (at, xml) ->
            xml?.let { Placed(at.row, at.col, at.offsetXPt, at.offsetYPt, at.end, at.widthPt, at.heightPt) { id -> chart(xml, drawing, id) } }
        } + s.sheet.diagrams.mapNotNull { at -> at.diagram.copy?.let { diagram(at, it, drawing) } } + s.sheet.images.map { at ->
            Placed(at.row, at.col, at.offsetXPt, at.offsetYPt, at.end, at.widthPt, at.heightPt) { id -> picture(at.image, drawing, id) }
        }
        val sb = StringBuilder()
        fun emu(pt: Float) = (pt * EMU_PER_PT).toLong().coerceAtLeast(0)
        fun cell(name: String, col: Int, x: Float, row: Int, y: Float) =
            "<xdr:$name><xdr:col>$col</xdr:col><xdr:colOff>${emu(x)}</xdr:colOff><xdr:row>$row</xdr:row><xdr:rowOff>${emu(y)}</xdr:rowOff></xdr:$name>"
        placed.forEachIndexed { i, at ->
            val content = at.content(i + 2) ?: return@forEachIndexed
            val end = at.end
            sb.append(if (end != null) "<xdr:twoCellAnchor>" else "<xdr:oneCellAnchor>")
            sb.append(cell("from", at.col, at.xPt, at.row, at.yPt))
            sb.append(if (end != null) cell("to", end.col, end.offsetXPt, end.row, end.offsetYPt) else """<xdr:ext cx="${emu(at.widthPt)}" cy="${emu(at.heightPt)}"/>""")
            sb.append(content).append("<xdr:clientData/>")
            sb.append(if (end != null) "</xdr:twoCellAnchor>" else "</xdr:oneCellAnchor>")
        }
        if (sb.isEmpty()) return
        val xml = """${PackageWriter.HEADER}<xdr:wsDr xmlns:xdr="$DRAWING/spreadsheetDrawing" xmlns:a="$DRAWING/main">$sb</xdr:wsDr>"""
        pkg.later(drawing, "application/vnd.openxmlformats-officedocument.drawing+xml", xml.toByteArray())
        w.write("""<drawing r:id="${pkg.rel(part(index), "drawing", drawing)}"/>""")
    }

    private fun chart(xml: String, drawing: String, id: Int): String {
        val part = "xl/charts/chart${++chartCount}.xml"
        pkg.later(part, "application/vnd.openxmlformats-officedocument.drawingml.chart+xml", (PackageWriter.HEADER + xml).toByteArray())
        val rel = pkg.rel(drawing, "chart", part)
        return frame("Chart", id, """<a:graphic><a:graphicData uri="$DRAWING/chart"><c:chart xmlns:c="$DRAWING/chart" xmlns:r="${PackageWriter.REL}" r:id="$rel"/></a:graphicData></a:graphic>""")
    }

    /** The SmartArt's frame lies within the picture [at] places. */
    private fun diagram(at: SheetDiagram, copy: DiagramCopy, drawing: String): Placed {
        val m = copy.margins
        val sx = at.widthPt / at.diagram.widthEmu
        val sy = at.heightPt / at.diagram.heightEmu
        val end = at.end?.let { SheetAnchorEnd(it.row, it.col, it.offsetXPt - m.right * sx, it.offsetYPt - m.bottom * sy) }
        return Placed(
            at.row, at.col, at.offsetXPt + m.left * sx, at.offsetYPt + m.top * sy, end,
            at.widthPt - (m.left + m.right) * sx, at.heightPt - (m.top + m.bottom) * sy,
        ) { id -> frame("Diagram", id, pkg.diagram(drawing, "xl", copy)) }
    }

    private fun frame(name: String, id: Int, graphic: String) =
        """<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="$id" name="$name ${id - 1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>""" +
            """<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>$graphic</xdr:graphicFrame>"""

    private fun picture(image: ImageData, drawing: String, id: Int): String? = pkg.image(drawing, "xl/media", image)?.let { rel ->
        """<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="$id" name="Picture ${id - 1}"/><xdr:cNvPicPr/></xdr:nvPicPr>""" +
            """<xdr:blipFill><a:blip xmlns:r="${PackageWriter.REL}" r:embed="$rel"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>""" +
            """<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>"""
    }

    private fun ref(r: CellRange): String {
        val first = XlsxSheetPatcher.cellRef(r.firstRow, r.firstCol)
        return if (r.firstRow == r.lastRow && r.firstCol == r.lastCol) first else first + ":" + XlsxSheetPatcher.cellRef(r.lastRow, r.lastCol)
    }

    // ------------------------------------------------------------------ styles

    private fun styleId(s: CellStyle, format: String?): Int = styles.getOrPut(s to format) {
        val font = fonts.id(
            "<font>" + fontFlags(s.bold, s.italic, s.strike, s.underline) + """<sz val="${s.fontSizePt}"/>""" +
                s.color?.let { """<color rgb="${argb(it)}"/>""" }.orEmpty() + """<name val="${esc(s.fontName ?: "Calibri")}"/></font>""",
        )
        val fill = s.fill?.let { fills.id("""<fill><patternFill patternType="solid"><fgColor rgb="${argb(it)}"/><bgColor indexed="64"/></patternFill></fill>""") } ?: 0
        val h = when (s.hAlign) {
            CellHAlign.GENERAL -> null
            CellHAlign.CENTER_CONTINUOUS -> "centerContinuous"
            else -> s.hAlign.name.lowercase()
        }
        val alignment = buildString {
            if (h != null) append(""" horizontal="$h"""")
            if (s.vAlign != VAlign.BOTTOM) append(""" vertical="${s.vAlign.name.lowercase()}"""")
            if (s.wrap) append(""" wrapText="1"""")
            if (s.indent > 0) append(""" indent="${s.indent}"""")
        }
        val number = formatId(format)
        val border = borders.id("<border>${border(s.borders)}<diagonal/></border>")
        xfs.id(
            """<xf numFmtId="$number" fontId="$font" fillId="$fill" borderId="$border" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"""" +
                if (alignment.isEmpty()) "/>" else "><alignment$alignment/></xf>",
        )
    }

    private fun formatId(format: String?): Int {
        if (format == null) return 0
        return BUILT_IN[format] ?: formats.getOrPut(format) { 164 + formats.size }
    }

    private fun fontFlags(bold: Boolean?, italic: Boolean?, strike: Boolean?, underline: Boolean?): String {
        fun flag(name: String, on: Boolean?, off: String) = if (on == null) "" else if (on) "<$name/>" else off
        return flag("b", bold, "") + flag("i", italic, "") + flag("strike", strike, "") + flag("u", underline, "")
    }

    private fun border(b: Borders): String = side("left", b.left) + side("right", b.right) + side("top", b.top) + side("bottom", b.bottom)

    private fun side(name: String, b: BorderLine?): String {
        b ?: return "<$name/>"
        val style = when {
            b.widthPt < 0.6f -> "hair"
            b.dashed -> if (b.widthPt > 1f) "mediumDashed" else "dashed"
            b.widthPt > 2f -> "thick"
            b.widthPt > 1f -> "medium"
            else -> "thin"
        }
        return """<$name style="$style"><color rgb="${argb(b.color)}"/></$name>"""
    }

    private fun dxf(s: CfStyle): String {
        fun off(name: String, on: Boolean?) = if (on == false) """<$name val="0"/>""" else ""
        val font = fontFlags(s.bold, s.italic, s.strike, s.underline) + off("b", s.bold) + off("i", s.italic) + off("strike", s.strike) +
            (if (s.underline == false) """<u val="none"/>""" else "") + s.color?.let { """<color rgb="${argb(it)}"/>""" }.orEmpty()
        return "<dxf>" + (if (font.isEmpty()) "" else "<font>$font</font>") +
            s.fill?.let { """<fill><patternFill><bgColor rgb="${argb(it)}"/></patternFill></fill>""" }.orEmpty() +
            // Only the sides the rule sets: naming one without a style would take the cell's own away.
            s.borders?.let { b ->
                "<border>" + listOf("left" to b.left, "right" to b.right, "top" to b.top, "bottom" to b.bottom)
                    .filter { it.second != null }.joinToString("") { side(it.first, it.second) } + "</border>"
            }.orEmpty() + "</dxf>"
    }

    private fun argb(color: Int) = "FF" + hex(color)

    private fun styles(): String = buildString {
        append("""<styleSheet xmlns="${XmlDom.SSML_NS}">""")
        if (formats.isNotEmpty()) {
            append("""<numFmts count="${formats.size}">""")
            for ((code, id) in formats) append("""<numFmt numFmtId="$id" formatCode="${esc(code)}"/>""")
            append("</numFmts>")
        }
        append("""<fonts count="${fonts.size}">$fonts</fonts><fills count="${fills.size}">$fills</fills><borders count="${borders.size}">$borders</borders>""")
        append("""<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${xfs.size}">$xfs</cellXfs>""")
        append("""<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>""")
        append("""<dxfs count="${dxfs.size}">$dxfs</dxfs></styleSheet>""")
    }

    companion object {
        /** With [macros] the file is an .xlsm. */
        fun write(book: XlsxContent, target: File, macros: VbaProject? = null) = PackageWriter(target).use { XlsxExporter(book, it, macros).write() }

        private const val EMU_PER_PT = 12700f
        private const val DRAWING = "http://schemas.openxmlformats.org/drawingml/2006"
        private const val MAIN = "xl/workbook.xml"
        private const val MACRO_TYPE = "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
        private const val TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml"
        private const val NS = """xmlns="${XmlDom.SSML_NS}" xmlns:r="${PackageWriter.REL}""""

        /** Number formats every spreadsheet knows by number. */
        private val BUILT_IN: Map<String, Int> = (49 downTo 0).mapNotNull { id -> NumberFormatter.builtin(id)?.let { it to id } }.toMap()
    }
}
