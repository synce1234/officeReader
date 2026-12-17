package com.officeviewer.internal.xlsx

import com.officeviewer.OfficeReadException
import com.officeviewer.internal.Colors
import com.officeviewer.internal.NumberFormatter
import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.SheetBuilder
import com.officeviewer.internal.ColorResolver
import com.officeviewer.internal.Theme
import com.officeviewer.internal.chart.ChartParser
import com.officeviewer.model.Chart
import com.officeviewer.internal.xml.XElement
import com.officeviewer.internal.xml.Xml
import com.officeviewer.model.BorderLine
import com.officeviewer.model.Borders
import com.officeviewer.model.CellHAlign
import com.officeviewer.model.CellKind
import com.officeviewer.model.CellStyle
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.Sheet
import com.officeviewer.model.SheetCell
import com.officeviewer.model.VAlign
import com.officeviewer.model.Workbook
import org.xmlpull.v1.XmlPullParser

/** Parses SpreadsheetML (XLSX). Worksheets and shared strings are streamed. */
internal class XlsxParser(private val pkg: OpcPackage, private val main: String) {
    private val theme = Theme.parse(pkg.xml(pkg.relByType(main, "/theme")))
    private var palette = Colors.PALETTE
    private val numFmts = HashMap<Int, String>()
    private val styles = ArrayList<CellStyle>()
    private val xfFormats = ArrayList<String?>()
    private var date1904 = false
    private val sharedStrings = ArrayList<String>()

    fun parse(): Workbook {
        val wb = pkg.xml(main) ?: throw OfficeReadException("Missing $main")
        date1904 = wb.child("workbookPr")?.attr("date1904").let { it == "1" || it == "true" }
        readStyles(pkg.xml(pkg.relByType(main, "/styles")))
        pkg.relByType(main, "/sharedStrings")?.let { readSharedStrings(it) }

        val sheets = ArrayList<Sheet>()
        val activeTab = wb.path("bookViews", "workbookView")?.intAttr("activeTab") ?: 0
        var active = 0
        wb.child("sheets")?.children("sheet")?.forEachIndexed { index, s ->
            if (s.attr("state") == "hidden" || s.attr("state") == "veryHidden") return@forEachIndexed
            val rel = pkg.rels(main)[s.relAttr("id")] ?: return@forEachIndexed
            if (!rel.type.endsWith("/worksheet")) return@forEachIndexed
            if (index == activeTab) active = sheets.size
            sheets.add(readSheet(s.attr("name") ?: "Sheet${index + 1}", rel.target))
        }
        if (sheets.isEmpty()) throw OfficeReadException("The workbook has no worksheets")
        return Workbook(OfficeFormat.XLSX, sheets, active)
    }

    // ---------------------------------------------------------------- styles

    private fun color(e: XElement?): Int? {
        e ?: return null
        if (e.attr("auto") == "1" || e.attr("auto") == "true") return null
        val base = e.attr("rgb")?.let { Colors.parseHex(it) }
            ?: e.intAttr("theme")?.let { theme.spreadsheetColor(it) }
            ?: e.intAttr("indexed")?.let { Colors.indexed(it, palette) }
            ?: return null
        val tint = e.attr("tint")?.toDoubleOrNull() ?: 0.0
        return Colors.tint(base, tint)
    }

    private class Font(
        val name: String?,
        val size: Float,
        val bold: Boolean,
        val italic: Boolean,
        val underline: Boolean,
        val strike: Boolean,
        val color: Int?,
    )

    private fun readStyles(root: XElement?) {
        if (root != null) {
            root.path("colors", "indexedColors")?.children("rgbColor")?.let { list ->
                if (list.isNotEmpty()) {
                    val p = Colors.PALETTE.copyOf()
                    list.forEachIndexed { i, c -> if (i < p.size) Colors.parseHex(c.attr("rgb"))?.let { p[i] = it } }
                    palette = p
                }
            }
            root.child("numFmts")?.children("numFmt")?.forEach { f ->
                val id = f.intAttr("numFmtId") ?: return@forEach
                numFmts[id] = f.attr("formatCode") ?: return@forEach
            }
            val fonts = root.child("fonts")?.children("font")?.map { f ->
                fun has(n: String) = f.child(n)?.boolVal() ?: false
                Font(
                    name = f.child("name")?.attr("val"),
                    size = f.child("sz")?.floatAttr("val") ?: 11f,
                    bold = has("b"),
                    italic = has("i"),
                    underline = f.child("u")?.let { it.attr("val") != "none" } ?: false,
                    strike = has("strike"),
                    color = color(f.child("color")),
                )
            } ?: emptyList()
            val fills = root.child("fills")?.children("fill")?.map { f ->
                val pf = f.child("patternFill")
                when {
                    pf != null -> when (pf.attr("patternType")) {
                        null, "none" -> null
                        "solid" -> color(pf.child("fgColor")) ?: color(pf.child("bgColor"))
                        // Patterned fills: approximate with a blend of the two colors.
                        else -> color(pf.child("fgColor"))?.let {
                            Colors.mix(it, color(pf.child("bgColor")) ?: Colors.WHITE, 0.5f)
                        }
                    }
                    f.child("gradientFill") != null ->
                        color(f.child("gradientFill")?.children("stop")?.firstOrNull()?.child("color"))
                    else -> null
                }
            } ?: emptyList()
            val borders = root.child("borders")?.children("border")?.map { b ->
                fun side(vararg names: String): BorderLine? {
                    val e = names.firstNotNullOfOrNull { b.child(it) } ?: return null
                    val style = e.attr("style") ?: return null
                    val w = when (style) {
                        "none" -> return null
                        "hair" -> 0.5f
                        "medium", "mediumDashed", "mediumDashDot", "mediumDashDotDot", "slantDashDot" -> 1.5f
                        "thick", "double" -> 2.25f
                        else -> 0.75f
                    }
                    val dashed = style.contains("ash") || style.contains("otted")
                    return BorderLine(w, color(e.child("color")) ?: Colors.BLACK, dashed)
                }
                Borders(side("top"), side("left", "start"), side("bottom"), side("right", "end"))
            } ?: emptyList()

            root.child("cellXfs")?.children("xf")?.forEach { xf ->
                val font = fonts.getOrNull(xf.intAttr("fontId") ?: 0)
                val al = xf.child("alignment")
                val numFmtId = xf.intAttr("numFmtId") ?: 0
                xfFormats.add(numFmts[numFmtId] ?: NumberFormatter.builtin(numFmtId))
                styles.add(
                    CellStyle(
                        fontName = font?.name,
                        fontSizePt = font?.size ?: 11f,
                        bold = font?.bold ?: false,
                        italic = font?.italic ?: false,
                        underline = font?.underline ?: false,
                        strike = font?.strike ?: false,
                        color = font?.color,
                        fill = fills.getOrNull(xf.intAttr("fillId") ?: 0),
                        borders = borders.getOrNull(xf.intAttr("borderId") ?: 0) ?: Borders(),
                        hAlign = when (al?.attr("horizontal")) {
                            "left" -> CellHAlign.LEFT
                            "center" -> CellHAlign.CENTER
                            "right" -> CellHAlign.RIGHT
                            "fill" -> CellHAlign.FILL
                            "justify", "distributed" -> CellHAlign.JUSTIFY
                            "centerContinuous" -> CellHAlign.CENTER_CONTINUOUS
                            else -> CellHAlign.GENERAL
                        },
                        vAlign = when (al?.attr("vertical")) {
                            "top" -> VAlign.TOP
                            "center", "justify", "distributed" -> VAlign.CENTER
                            else -> VAlign.BOTTOM
                        },
                        wrap = al?.attr("wrapText").let { it == "1" || it == "true" },
                        indent = al?.intAttr("indent") ?: 0,
                    ),
                )
            }
        }
        if (styles.isEmpty()) {
            styles.add(CellStyle.DEFAULT)
            xfFormats.add(null)
        }
    }

    // ---------------------------------------------------------------- shared strings

    private fun readSharedStrings(part: String) {
        pkg.open(part)?.use { input ->
            val p = Xml.newParser(input)
            val sb = StringBuilder()
            var inSi = false
            var inT = false
            var skipDepth = 0
            var ev = p.eventType
            while (ev != XmlPullParser.END_DOCUMENT) {
                when (ev) {
                    XmlPullParser.START_TAG -> when (p.name) {
                        "si" -> { inSi = true; sb.setLength(0) }
                        "rPh", "phoneticPr" -> skipDepth++
                        "t" -> inT = inSi && skipDepth == 0
                    }
                    XmlPullParser.TEXT -> if (inT) sb.append(p.text)
                    XmlPullParser.END_TAG -> when (p.name) {
                        "si" -> { sharedStrings.add(unescape(sb.toString())); inSi = false }
                        "rPh", "phoneticPr" -> skipDepth--
                        "t" -> inT = false
                    }
                }
                ev = p.next()
            }
        }
    }

    // ---------------------------------------------------------------- worksheet

    private fun readSheet(name: String, part: String): Sheet {
        val b = SheetBuilder(name)
        var drawingId: String? = null
        pkg.open(part)?.use { input ->
            val p = Xml.newParser(input)
            var row = -1
            var nextCol = 0
            var cellRef: Pair<Int, Int>? = null
            var cellType: String? = null
            var cellStyle = 0
            var value: StringBuilder? = null
            var inlineText: StringBuilder? = null
            var inV = false
            var inIsT = false
            var ev = p.eventType
            while (ev != XmlPullParser.END_DOCUMENT) {
                when (ev) {
                    XmlPullParser.START_TAG -> when (p.name) {
                        "sheetFormatPr" -> {
                            p.attr("defaultRowHeight")?.toFloatOrNull()?.let { b.defaultRowHeightPt = it }
                            val dcw = p.attr("defaultColWidth")?.toFloatOrNull()
                            if (dcw != null) {
                                b.defaultColWidthPt = SheetBuilder.charsToPt(dcw)
                            } else {
                                p.attr("baseColWidth")?.toFloatOrNull()?.let {
                                    b.defaultColWidthPt = SheetBuilder.charsToPt(it + 0.43f + 5f / 7f)
                                }
                            }
                        }
                        "sheetView" -> if (p.attr("showGridLines").let { it == "0" || it == "false" }) b.showGridLines = false
                        "col" -> {
                            val min = p.attr("min")?.toIntOrNull() ?: 1
                            val max = (p.attr("max")?.toIntOrNull() ?: min).coerceAtMost(min + 2000)
                            val w = p.attr("width")?.toFloatOrNull()
                            val hidden = p.attr("hidden").let { it == "1" || it == "true" }
                            val pt = if (w != null) SheetBuilder.charsToPt(w) else b.defaultColWidthPt
                            for (c in min..max) b.setColumnWidth(c - 1, pt, hidden)
                        }
                        "row" -> {
                            row = (p.attr("r")?.toIntOrNull() ?: (row + 2)) - 1
                            nextCol = 0
                            val hidden = p.attr("hidden").let { it == "1" || it == "true" }
                            b.setRowHeight(row, p.attr("ht")?.toFloatOrNull(), hidden)
                        }
                        "c" -> {
                            cellRef = p.attr("r")?.let { SheetBuilder.parseRef(it) } ?: (row to nextCol)
                            cellType = p.attr("t")
                            cellStyle = p.attr("s")?.toIntOrNull() ?: 0
                            value = null
                            inlineText = null
                        }
                        "v" -> { inV = true; value = StringBuilder() }
                        "is" -> inlineText = StringBuilder()
                        "t" -> if (inlineText != null) inIsT = true
                        "mergeCell" -> p.attr("ref")?.let { SheetBuilder.parseRange(it) }?.let { b.addMerge(it) }
                        "drawing" -> drawingId = p.relAttr("id")
                    }
                    XmlPullParser.TEXT -> {
                        if (inV) value?.append(p.text)
                        if (inIsT) inlineText?.append(p.text)
                    }
                    XmlPullParser.END_TAG -> when (p.name) {
                        "v" -> inV = false
                        "t" -> inIsT = false
                        "c" -> {
                            val ref = cellRef
                            if (ref != null) {
                                val cell = makeCell(cellType, cellStyle, value?.toString(), inlineText?.toString())
                                b.addCell(ref.first, ref.second, cell)
                                nextCol = ref.second + 1
                            }
                            cellRef = null
                        }
                    }
                }
                ev = p.next()
            }
        }
        drawingId?.let { readDrawing(pkg.relTarget(part, it), b) }
        return b.build()
    }

    private fun XmlPullParser.attr(name: String): String? {
        for (i in 0 until attributeCount) {
            if (getAttributeName(i) == name && getAttributeNamespace(i).isNullOrEmpty()) return getAttributeValue(i)
        }
        return null
    }

    private fun XmlPullParser.relAttr(name: String): String? {
        for (i in 0 until attributeCount) {
            if (getAttributeName(i) == name && getAttributeNamespace(i)?.endsWith("/relationships") == true) {
                return getAttributeValue(i)
            }
        }
        return null
    }

    private fun makeCell(type: String?, styleIndex: Int, v: String?, inline: String?): SheetCell {
        val style = styles.getOrNull(styleIndex) ?: styles[0]
        val fmt = xfFormats.getOrNull(styleIndex)
        return when (type) {
            "s" -> {
                val s = v?.trim()?.toIntOrNull()?.let { sharedStrings.getOrNull(it) } ?: ""
                SheetCell(NumberFormatter.formatText(s, fmt), if (s.isEmpty()) CellKind.EMPTY else CellKind.TEXT, style)
            }
            "inlineStr" -> {
                val s = unescape(inline ?: v ?: "")
                SheetCell(s, if (s.isEmpty()) CellKind.EMPTY else CellKind.TEXT, style)
            }
            "str" -> SheetCell(unescape(v ?: ""), if (v.isNullOrEmpty()) CellKind.EMPTY else CellKind.TEXT, style)
            "b" -> SheetCell(if (v?.trim() == "1") "TRUE" else "FALSE", CellKind.BOOLEAN, style)
            "e" -> SheetCell(v ?: "#N/A", CellKind.ERROR, style)
            "d" -> SheetCell(v ?: "", CellKind.TEXT, style)
            else -> {
                val d = v?.trim()?.toDoubleOrNull()
                if (d == null) {
                    SheetCell("", CellKind.EMPTY, style)
                } else {
                    val r = NumberFormatter.format(d, fmt, date1904)
                    SheetCell(r.text, CellKind.NUMBER, style, r.color)
                }
            }
        }
    }

    // ---------------------------------------------------------------- drawings

    private fun readDrawing(part: String?, b: SheetBuilder) {
        val root = pkg.xml(part ?: return) ?: return
        for (anchor in root.children) {
            if (anchor.name !in setOf("twoCellAnchor", "oneCellAnchor", "absoluteAnchor")) continue
            // A chart (graphicFrame with c:chart), else a picture.
            val chart = anchor.descendants("graphicFrame").firstOrNull()?.descendants("chart")?.firstOrNull()
                ?.relAttr("id")?.let { id -> readChart(pkg.relTarget(part, id)) }
            val img = if (chart != null) {
                null
            } else {
                val blip = anchor.descendants("blip").firstOrNull() ?: continue
                pkg.image(part, blip.relAttr("embed")) ?: continue
            }
            val from = anchor.child("from")
            val to = anchor.child("to")
            val ext = anchor.child("ext")
            fun cell(e: XElement?, n: String) = e?.child(n)?.text?.trim()?.toIntOrNull()
            fun off(e: XElement?, n: String) = (e?.child(n)?.text?.trim()?.toFloatOrNull() ?: 0f) / EMU_PER_PT
            val extW = (ext?.floatAttr("cx") ?: 0f) / EMU_PER_PT
            val extH = (ext?.floatAttr("cy") ?: 0f) / EMU_PER_PT
            if (anchor.name == "absoluteAnchor") {
                val pos = anchor.child("pos")
                val x = (pos?.floatAttr("x") ?: 0f) / EMU_PER_PT
                val y = (pos?.floatAttr("y") ?: 0f) / EMU_PER_PT
                b.addImage(SheetBuilder.Anchor(img, 0, 0, x, y, null, null, 0f, 0f, extW, extH, chart))
                continue
            }
            b.addImage(
                SheetBuilder.Anchor(
                    image = img,
                    row = cell(from, "row") ?: 0,
                    col = cell(from, "col") ?: 0,
                    dx = off(from, "colOff"),
                    dy = off(from, "rowOff"),
                    toRow = cell(to, "row"),
                    toCol = cell(to, "col"),
                    toDx = off(to, "colOff"),
                    toDy = off(to, "rowOff"),
                    widthPt = if (to == null) extW else null,
                    heightPt = if (to == null) extH else null,
                    chart = chart,
                ),
            )
        }
    }

    /** A chart part; a chart that cannot be read is left out rather than failing the workbook. */
    private fun readChart(part: String?): Chart? {
        val root = pkg.xml(part ?: return null) ?: return null
        return try {
            ChartParser(ColorResolver(theme)).parse(root)
        } catch (e: Exception) {
            null
        }
    }

    companion object {
        private const val EMU_PER_PT = 12700f
        private val ESCAPE = Regex("_x([0-9A-Fa-f]{4})_")

        /** Decodes the _xHHHH_ escapes SpreadsheetML uses for control characters. */
        fun unescape(s: String): String =
            if (!s.contains("_x")) s else ESCAPE.replace(s) { it.groupValues[1].toInt(16).toChar().toString() }
    }
}
