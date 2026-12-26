package com.officeviewer.internal.xlsx

import com.officeviewer.model.LinkTarget
import com.officeviewer.OfficeReadException
import com.officeviewer.ReadProgress
import com.officeviewer.internal.CfRule
import com.officeviewer.internal.CfStyle
import com.officeviewer.internal.Cfvo
import com.officeviewer.internal.ColorScaleRule
import com.officeviewer.internal.Colors
import com.officeviewer.internal.CondFormat
import com.officeviewer.internal.DataBarRule
import com.officeviewer.internal.NumberFormatter
import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.SheetBuilder
import com.officeviewer.internal.ColorResolver
import com.officeviewer.internal.Theme
import com.officeviewer.internal.chart.ChartCells
import com.officeviewer.internal.chart.ChartExParser
import com.officeviewer.internal.chart.ChartParts
import com.officeviewer.internal.pptx.PptxParser
import com.officeviewer.model.Chart
import com.officeviewer.internal.edit.FormulaShifter
import com.officeviewer.internal.formula.FormulaText
import com.officeviewer.internal.xml.ByteXmlReader
import com.officeviewer.internal.xml.XElement
import com.officeviewer.internal.xml.Xml
import com.officeviewer.model.BorderLine
import com.officeviewer.model.Borders
import com.officeviewer.model.CellHAlign
import com.officeviewer.model.CellKind
import com.officeviewer.model.CellRange
import com.officeviewer.model.CellStyle
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.Sheet
import com.officeviewer.model.SheetCell
import com.officeviewer.model.SheetChart
import com.officeviewer.model.SheetComment
import com.officeviewer.model.VAlign
import com.officeviewer.model.Workbook
import org.xmlpull.v1.XmlPullParser
import java.util.IdentityHashMap
import java.util.concurrent.CancellationException

/** Parsed XLSX workbook plus lightweight metadata captured only when opening in edit mode. */
internal class XlsxParseResult(
    val workbook: Workbook,
    val mainPart: String,
    /** The sheets not shown, whose cells formulas may use. In all lists by sheet they come after those shown. */
    val hiddenSheets: List<Sheet>,
    val sheetParts: List<String>,
    val styles: List<CellStyle>,
    val xfFormats: List<String?>,
    val date1904: Boolean,
    val cellStyles: List<HashMap<Long, Int>>,
    val formulas: List<HashMap<Long, String>>,
    /** Ranges of the array formulas of each sheet, by the cell that holds the formula. */
    val arrayFormulas: List<HashMap<Long, CellRange>>,
    /** Those of them that fill as many cells as they have values. */
    val dynamicArrays: List<Set<Long>>,
    /** The workbook's defined names, all of them and in the file's order. */
    val names: List<XlsxName>,
    /** Formulas that depend on themselves are meant to, and are worked out in rounds. */
    val iterates: Boolean,
)

/** A defined name; [sheet] is the index of the only sheet it is for, -1 for all, -2 for one that was not read. */
internal class XlsxName(val name: String, val sheet: Int, val text: String)

/** Parses SpreadsheetML (XLSX). Worksheets and shared strings are streamed. */
internal class XlsxParser(
    private val pkg: OpcPackage,
    private val main: String,
    /** Hears how far reading has got, and gets a first look at a large active sheet. */
    private val progress: ReadProgress? = null,
) {
    private val theme = Theme.parse(pkg.xml(pkg.relByType(main, "/theme")))
    private var palette = Colors.PALETTE
    private val numFmts = HashMap<Int, String>()
    private val styles = ArrayList<CellStyle>()
    private val xfFormats = ArrayList<String?>()
    private val dxfs = ArrayList<CfStyle>()
    private var date1904 = false
    private val sharedStrings = ArrayList<String>()
    private val persons: Map<String, String> by lazy {
        pkg.xml(pkg.relByType(main, "/person"))?.children("person")
            ?.mapNotNull { p -> p.attr("id")?.let { it to (p.attr("displayName") ?: "") } }
            ?.toMap() ?: emptyMap()
    }

    fun parse(): Workbook = parseInternal(captureEdit = false).workbook

    fun parseEditable(): XlsxParseResult = parseInternal(captureEdit = true)

    private fun parseInternal(captureEdit: Boolean): XlsxParseResult {
        val wb = pkg.xml(main) ?: throw OfficeReadException("Missing $main")
        date1904 = wb.child("workbookPr")?.attr("date1904").let { it == "1" || it == "true" }
        readStyles(pkg.xml(pkg.relByType(main, "/styles")))
        val stringsPart = pkg.relByType(main, "/sharedStrings")

        class Entry(val name: String, val part: String, val active: Boolean, val index: Int)
        val activeTab = wb.path("bookViews", "workbookView")?.intAttr("activeTab") ?: 0
        val entries = ArrayList<Entry>()
        val hidden = ArrayList<Entry>()
        val skipped = HashMap<String, Entry>()
        wb.child("sheets")?.children("sheet")?.forEachIndexed { index, s ->
            val isHidden = s.attr("state") == "hidden" || s.attr("state") == "veryHidden"
            val rel = pkg.rels(main)[s.relAttr("id")] ?: return@forEachIndexed
            if (!rel.type.endsWith("/worksheet")) return@forEachIndexed
            val entry = Entry(s.attr("name") ?: "Sheet${index + 1}", rel.target, index == activeTab, index)
            when {
                !isHidden -> entries.add(entry)
                captureEdit -> hidden.add(entry)
                else -> skipped[entry.name.lowercase()] = entry
            }
        }
        // Progress counts the bytes of the shared strings and the worksheets, the parts that take time.
        totalBytes = (listOfNotNull(stringsPart) + (entries + hidden).map { it.part }).sumOf { pkg.size(it) }.coerceAtLeast(1)
        stringsPart?.let { readSharedStrings(it) }

        if (entries.isEmpty()) throw OfficeReadException("The workbook has no worksheets")
        val active = entries.indexOfFirst { it.active }.coerceAtLeast(0)
        // The sheet shown first is read first, so a large one can be shown before the others are read.
        val sheets = arrayOfNulls<Sheet>(entries.size)
        val spilling = if (captureEdit) XlsxMetadata.dynamic(pkg, main) else emptySet()
        val captures = List(entries.size + hidden.size) { SheetEditCapture(spilling) }
        val order = listOf(active) + entries.indices.filter { it != active }
        for (i in order) {
            val e = entries[i]
            val preview: ((Sheet) -> Unit)? = if (i == active && pkg.size(e.part) >= PREVIEW_MIN_BYTES) {
                { first ->
                    val shown = entries.mapIndexed { k, other -> if (k == i) first else SheetBuilder(other.name).build() }
                    progress?.onPreview(Workbook(OfficeFormat.XLSX, shown, active))
                }
            } else {
                null
            }
            val editCapture = if (captureEdit) captures[i] else null
            sheets[i] = readSheet(e.name, e.part, preview.takeIf { progress != null }, editCapture)
        }
        val hiddenSheets = hidden.mapIndexed { i, e -> readSheet(e.name, e.part, null, captures[entries.size + i]) }
        val read = HashMap<String, Sheet?>()
        for (s in sheets.map { it!! } + hiddenSheets) read[s.name.lowercase()] = s
        val formats = IdentityHashMap<CellStyle, String?>()
        styles.forEachIndexed { i, st -> formats[st] = xfFormats.getOrNull(i) }
        val cells = XlsxChartCells(
            // A sheet that is not shown is only read when a chart needs it.
            sheet = { name -> read.getOrPut(name.lowercase()) { skipped[name.lowercase()]?.let { readSheet(it.name, it.part) } } },
            names = wb.child("definedNames")?.children("definedName").orEmpty().associate { (it.attr("name") ?: "").lowercase() to it.text },
            format = { formats[it] },
        )
        val book = Workbook(OfficeFormat.XLSX, withCharts(sheets.map { it!! }, cells), active)
        val all = entries + hidden
        val names = if (!captureEdit) emptyList() else wb.child("definedNames")?.children("definedName").orEmpty().map { d ->
            val local = d.intAttr("localSheetId")
            val sheet = if (local == null) -1 else all.indexOfFirst { it.index == local }.let { if (it < 0) -2 else it }
            XlsxName(d.attr("name") ?: "", sheet, d.text)
        }
        return XlsxParseResult(
            workbook = book,
            mainPart = main,
            hiddenSheets = hiddenSheets,
            sheetParts = all.map { it.part },
            styles = styles,
            xfFormats = xfFormats,
            date1904 = date1904,
            cellStyles = captures.map { it.cellStyles },
            formulas = captures.map { it.formulas },
            arrayFormulas = captures.map { it.arrays },
            dynamicArrays = captures.map { it.dynamic },
            names = names,
            iterates = wb.child("calcPr")?.attr("iterate").let { it == "1" || it == "true" },
        )
    }

    private class SheetEditCapture(/** Cell metadata of formulas that spill. */ private val spilling: Set<Int>) {
        val cellStyles = HashMap<Long, Int>()
        val formulas = HashMap<Long, String>()
        val arrays = HashMap<Long, CellRange>()
        val dynamic = HashSet<Long>()
        val sharedMasters = HashMap<String, Triple<Int, Int, String>>()

        /** [ref] is the range of a shared formula, or without [sharedSi] that of an array formula. */
        fun recordCell(row: Int, col: Int, styleIndex: Int, text: String?, sharedSi: String?, ref: String?, metadata: Int) {
            val k = XlsxSheetPatcher.cellKey(row, col)
            val formulaText = text?.let { FormulaText.shown(it) }
            if (styleIndex > 0) cellStyles[k] = styleIndex
            if (sharedSi != null) {
                if (!ref.isNullOrEmpty() && !formulaText.isNullOrEmpty()) {
                    sharedMasters[sharedSi] = Triple(row, col, formulaText)
                    formulas[k] = if (formulaText.startsWith("=")) formulaText else "=$formulaText"
                } else {
                    sharedMasters[sharedSi]?.let { (mr, mc, expr) ->
                        val expanded = FormulaShifter.offsetRelative(expr, row - mr, col - mc)
                        formulas[k] = if (expanded.startsWith("=")) expanded else "=$expanded"
                    }
                }
            } else if (!formulaText.isNullOrEmpty()) {
                formulas[k] = if (formulaText.startsWith("=")) formulaText else "=$formulaText"
                ref?.let { SheetBuilder.parseRange(it) }?.let {
                    arrays[k] = it
                    if (metadata in spilling) dynamic.add(k)
                }
            }
        }
    }

    // ---------------------------------------------------------------- progress

    private var totalBytes = 1L
    private var doneBytes = 0L
    private var reported = -1f

    /** Reports progress while a part is read, from the bytes read of it so far. */
    private fun partProgress(): ((Long) -> Unit)? {
        val p = progress ?: return null
        val base = doneBytes
        return { read ->
            val f = ((base + read).toFloat() / totalBytes).coerceIn(0f, 1f)
            if (f - reported >= 0.01f) {
                reported = f
                p.onProgress(f)
            }
        }
    }

    private fun partDone(part: String) {
        doneBytes += pkg.size(part)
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

    private fun borders(b: XElement): Borders {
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
        return Borders(side("top"), side("left", "start"), side("bottom"), side("right", "end"))
    }

    /** A differential format: what a conditional rule changes. Unset parts stay as the cell has them. */
    private fun dxf(d: XElement): CfStyle {
        val f = d.child("font")
        fun flag(n: String): Boolean? = f?.child(n)?.boolVal()
        val fill = d.child("fill")?.let { fill ->
            val pf = fill.child("patternFill")
            when {
                pf != null -> when (pf.attr("patternType")) {
                    "none" -> null
                    // A differential solid fill keeps its color in bgColor.
                    null, "solid" -> color(pf.child("bgColor")) ?: color(pf.child("fgColor"))
                    else -> color(pf.child("fgColor"))?.let { Colors.mix(it, color(pf.child("bgColor")) ?: Colors.WHITE, 0.5f) }
                }
                else -> color(fill.child("gradientFill")?.children("stop")?.firstOrNull()?.child("color"))
            }
        }
        return CfStyle(
            color = color(f?.child("color")),
            bold = flag("b"),
            italic = flag("i"),
            underline = f?.child("u")?.let { it.attr("val") != "none" },
            strike = flag("strike"),
            fill = fill,
            borders = d.child("border")?.let { borders(it) },
        )
    }

    // ---------------------------------------------------------------- conditional formatting

    /**
     * The <conditionalFormatting> elements of a sheet, with the Excel 2010 details of data bars from
     * the sheet's <extLst> (matched by id). A rule that cannot be read is left out.
     */
    private fun conditionalFormats(blocks: List<XElement>, ext: List<XElement>): List<CondFormat> {
        val x14 = HashMap<String, XElement>()
        for (e in ext) for (cf in e.descendants("conditionalFormatting")) {
            for (r in cf.children("cfRule")) r.attr("id")?.let { x14[it] = r }
        }
        return blocks.mapNotNull { cf ->
            val ranges = cf.attr("sqref")?.split(' ')?.mapNotNull { SheetBuilder.parseRange(it) }.orEmpty()
            val rules = cf.children("cfRule").mapNotNull { r -> runCatching { cfRule(r, x14) }.getOrNull() }
            if (ranges.isEmpty() || rules.isEmpty()) null else CondFormat(ranges, rules)
        }
    }

    private fun cfRule(r: XElement, x14: Map<String, XElement>): CfRule? {
        val type = r.attr("type") ?: return null
        fun flag(n: String, default: Boolean) = r.attr(n)?.let { it == "1" || it == "true" } ?: default
        val style = r.intAttr("dxfId")?.let { dxfs.getOrNull(it) }
        val scale = r.child("colorScale")?.let { cs ->
            ColorScaleRule(cs.children("cfvo").map { Cfvo(it.attr("type") ?: "min", it.attr("val")) }, cs.children("color").map { color(it) ?: Colors.WHITE })
        }
        val bar = r.child("dataBar")?.let { db -> dataBar(db, r.descendants("id").firstOrNull()?.text?.trim()?.let { x14[it] }?.child("dataBar")) }
        return CfRule(
            type = type,
            priority = r.intAttr("priority") ?: Int.MAX_VALUE,
            stopIfTrue = flag("stopIfTrue", false),
            style = style,
            operator = r.attr("operator"),
            formulas = r.children("formula").map { it.text },
            text = r.attr("text"),
            rank = r.intAttr("rank") ?: 10,
            percent = flag("percent", false),
            bottom = flag("bottom", false),
            aboveAverage = flag("aboveAverage", true),
            equalAverage = flag("equalAverage", false),
            stdDev = r.intAttr("stdDev") ?: 0,
            timePeriod = r.attr("timePeriod"),
            scale = scale,
            bar = bar,
        )
    }

    /** A data bar from its Excel 2007 element and, when the file has one, its Excel 2010 element. */
    private fun dataBar(db: XElement, ext: XElement?): DataBarRule? {
        val color = color(db.child("color")) ?: DEFAULT_BAR
        val showValue = db.attr("showValue").let { it != "0" && it != "false" }
        if (ext == null) {
            val v = db.children("cfvo")
            if (v.size < 2) return null
            return DataBarRule(
                Cfvo(v[0].attr("type") ?: "min", v[0].attr("val")), Cfvo(v[1].attr("type") ?: "max", v[1].attr("val")),
                color, db.intAttr("minLength") ?: 10, db.intAttr("maxLength") ?: 90, showValue, axis = "none",
            )
        }
        fun flag(n: String, default: Boolean) = ext.attr(n)?.let { it == "1" || it == "true" } ?: default
        val v = ext.children("cfvo")
        if (v.size < 2) return null
        fun cfvo(e: XElement) = Cfvo(e.attr("type") ?: "min", e.child("f")?.text ?: e.attr("val"))
        val fill = color(ext.child("fillColor")) ?: color
        val border = if (flag("border", false)) color(ext.child("borderColor")) ?: fill else null
        val negFill = if (flag("negativeBarColorSameAsPositive", false)) fill else color(ext.child("negativeFillColor")) ?: NEGATIVE_BAR
        val negBorder = when {
            border == null -> null
            flag("negativeBarBorderColorSameAsPositive", true) -> border
            else -> color(ext.child("negativeBorderColor")) ?: NEGATIVE_BAR
        }
        return DataBarRule(
            cfvo(v[0]), cfvo(v[1]), fill,
            ext.intAttr("minLength") ?: 10, ext.intAttr("maxLength") ?: 90, showValue,
            gradient = flag("gradient", true),
            border = border,
            negativeColor = negFill,
            negativeBorder = negBorder,
            axis = ext.attr("axisPosition") ?: "automatic",
            axisColor = color(ext.child("axisColor")) ?: Colors.BLACK,
        )
    }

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
            val borders = root.child("borders")?.children("border")?.map { borders(it) } ?: emptyList()
            root.child("dxfs")?.children("dxf")?.forEach { dxfs.add(dxf(it)) }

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
        try {
            readSharedStringsFast(part)
        } catch (e: OfficeReadException) {
            throw e
        } catch (e: CancellationException) {
            throw e
        } catch (e: Exception) {
            sharedStrings.clear()
            readSharedStringsPull(part)
        }
        partDone(part)
    }

    private fun readSharedStringsFast(part: String) {
        val input = pkg.open(part) ?: return
        input.use {
            val x = ByteXmlReader(it, partProgress())
            val sb = StringBuilder()
            var inSi = false
            var inT = false
            var skipDepth = 0
            while (true) {
                when (x.next()) {
                    ByteXmlReader.START -> when {
                        x.isName(SI) -> { inSi = true; sb.setLength(0) }
                        x.isName(RPH) || x.isName(PHONETIC_PR) -> skipDepth++
                        x.isName(T) -> inT = inSi && skipDepth == 0
                    }
                    ByteXmlReader.TEXT -> if (inT) sb.append(x.text())
                    ByteXmlReader.END -> when {
                        x.isName(SI) -> { sharedStrings.add(unescape(sb.toString())); inSi = false }
                        x.isName(RPH) || x.isName(PHONETIC_PR) -> skipDepth--
                        x.isName(T) -> inT = false
                    }
                    ByteXmlReader.EOF -> return
                }
            }
        }
    }

    /** The XmlPullParser reader, for parts the fast reader cannot read (UTF-16). */
    private fun readSharedStringsPull(part: String) {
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

    /** Reads a worksheet; [preview] gets the first [PREVIEW_ROWS] rows as soon as they are read. */
    /**
     * A sheet view's pane: frozen panes keep [xSplit] columns and [ySplit] rows in view. A plain
     * split ("split", the default) measures in twips and scrolls both sides, so it is left out.
     */
    private fun frozenPane(b: SheetBuilder, state: String?, xSplit: String?, ySplit: String?) {
        if (state != "frozen" && state != "frozenSplit") return
        b.frozenCols = xSplit?.toDoubleOrNull()?.toInt()?.coerceAtLeast(0) ?: 0
        b.frozenRows = ySplit?.toDoubleOrNull()?.toInt()?.coerceAtLeast(0) ?: 0
    }

    private fun readSheet(name: String, part: String, preview: ((Sheet) -> Unit)? = null, editCapture: SheetEditCapture? = null): Sheet {
        val sheet = try {
            readSheetFast(name, part, preview, editCapture)
        } catch (e: OfficeReadException) {
            throw e
        } catch (e: CancellationException) {
            throw e
        } catch (e: Exception) {
            editCapture?.cellStyles?.clear()
            editCapture?.formulas?.clear()
            editCapture?.arrays?.clear()
            editCapture?.sharedMasters?.clear()
            readSheetPull(name, part, editCapture)
        }
        partDone(part)
        return sheet
    }

    private fun readSheetFast(name: String, part: String, preview: ((Sheet) -> Unit)?, editCapture: SheetEditCapture?): Sheet {
        val b = SheetBuilder(name)
        var views = 0 // sheetView elements so far; only the first window counts
        var drawingId: String? = null
        val links = ArrayList<PendingLink>()
        val cfs = ArrayList<XElement>()
        val ext = ArrayList<XElement>()
        pkg.open(part)?.use { input ->
            val x = ByteXmlReader(input, partProgress())
            var row = -1
            var nextCol = 0
            var cellRow = -1
            var cellCol = -1
            var cellType: String? = null
            var cellStyle = 0
            var cellMeta = 0
            var value: String? = null
            var inlineText: StringBuilder? = null
            var formulaText: StringBuilder? = null
            var sharedSi: String? = null
            var sharedRef: String? = null
            var inV = false
            var inIsT = false
            var inF = false
            var rowsRead = 0
            loop@ while (true) {
                when (x.next()) {
                    ByteXmlReader.START -> when {
                        x.isName(C) -> {
                            val ref = x.attrCellRef(R)
                            if (ref >= 0) {
                                cellRow = (ref ushr 32).toInt()
                                cellCol = ref.toInt()
                            } else {
                                cellRow = row
                                cellCol = nextCol
                            }
                            val ti = x.attrIndex(T, TYPE_BYTES)
                            cellType = when (ti) {
                                ByteXmlReader.MISSING -> null
                                ByteXmlReader.OTHER -> x.attr(T)
                                else -> TYPES[ti]
                            }
                            cellStyle = x.attrInt(S).coerceAtLeast(0)
                            cellMeta = if (editCapture == null) 0 else x.attrInt(CM)
                            value = null
                            inlineText = null
                            formulaText = null
                            sharedSi = null
                            sharedRef = null
                        }
                        x.isName(V) -> inV = true
                        x.isName(F) -> if (editCapture != null && cellRow >= 0) {
                            inF = true
                            formulaText = StringBuilder()
                            if (x.attr(T) == "shared") {
                                sharedSi = x.attr(SI)
                                sharedRef = x.attr(REF)
                            } else if (x.attr(T) == "array") {
                                sharedRef = x.attr(REF)
                            }
                        }
                        x.isName(ROW) -> {
                            val r = x.attrInt(R)
                            row = if (r > 0) r - 1 else row + 1
                            nextCol = 0
                            val hidden = x.attr(HIDDEN).let { it == "1" || it == "true" }
                            b.setRowHeight(row, x.attr(HT)?.toFloatOrNull(), hidden)
                            if (x.attr(CUSTOM_HEIGHT).let { it == "1" || it == "true" }) b.markCustomRow(row)
                        }
                        x.isName(IS) -> inlineText = StringBuilder()
                        x.isName(T) -> if (inlineText != null) inIsT = true
                        x.isName(SHEET_FORMAT_PR) -> {
                            x.attr(DEFAULT_ROW_HEIGHT)?.toFloatOrNull()?.let { b.defaultRowHeightPt = it }
                            val dcw = x.attr(DEFAULT_COL_WIDTH)?.toFloatOrNull()
                            if (dcw != null) {
                                b.defaultColWidthPt = SheetBuilder.charsToPt(dcw)
                            } else {
                                x.attr(BASE_COL_WIDTH)?.toFloatOrNull()?.let {
                                    b.defaultColWidthPt = SheetBuilder.charsToPt(it + 0.43f + 5f / 7f)
                                }
                            }
                        }
                        x.isName(SHEET_VIEW) -> {
                            if (x.attr(SHOW_GRID_LINES).let { it == "0" || it == "false" }) b.showGridLines = false
                            views++
                        }
                        x.isName(PANE) -> if (views == 1) frozenPane(b, x.attr(STATE), x.attr(X_SPLIT), x.attr(Y_SPLIT))
                        x.isName(COL) -> {
                            val min = x.attr(MIN)?.toIntOrNull() ?: 1
                            val max = (x.attr(MAX)?.toIntOrNull() ?: min).coerceAtMost(min + 2000)
                            val w = x.attr(WIDTH)?.toFloatOrNull()
                            val hidden = x.attr(HIDDEN).let { it == "1" || it == "true" }
                            val pt = if (w != null) SheetBuilder.charsToPt(w) else b.defaultColWidthPt
                            for (c in min..max) b.setColumnWidth(c - 1, pt, hidden)
                            // Wide ranges set the look of all the rest of the sheet, not of columns in use.
                            if (max - min < 8 && x.attr(CUSTOM_WIDTH).let { it == "1" || it == "true" }) for (c in min..max) b.markCustomColumn(c - 1)
                        }
                        x.isName(MERGE_CELL) -> x.attr(REF)?.let { SheetBuilder.parseRange(it) }?.let { b.addMerge(it) }
                        x.isName(DRAWING) -> drawingId = x.prefixedAttr(ID)
                        x.isName(HYPERLINK) -> x.attr(REF)?.let { links.add(PendingLink(it, x.prefixedAttr(ID), x.attr(LOCATION))) }
                        x.isName(CONDITIONAL_FORMATTING) -> cfs.add(x.element())
                        x.isName(EXT_LST) -> ext.add(x.element())
                    }
                    ByteXmlReader.TEXT -> {
                        if (inV) value = value?.let { it + x.text() } ?: x.text()
                        if (inIsT) inlineText?.append(x.text())
                        if (inF) formulaText?.append(x.text())
                    }
                    ByteXmlReader.END -> when {
                        x.isName(V) -> inV = false
                        x.isName(T) -> inIsT = false
                        x.isName(F) -> inF = false
                        x.isName(ROW) -> if (++rowsRead == PREVIEW_ROWS && preview != null) preview(b.build())
                        x.isName(C) -> {
                            if (cellRow >= 0) {
                                b.addCell(cellRow, cellCol, makeCell(cellType, cellStyle, value, inlineText?.toString()))
                                editCapture?.recordCell(cellRow, cellCol, cellStyle, formulaText?.toString(), sharedSi, sharedRef, cellMeta)
                                nextCol = cellCol + 1
                            }
                            cellRow = -1
                        }
                    }
                    ByteXmlReader.EOF -> break@loop
                }
            }
        }
        drawingId?.let { readDrawing(pkg.relTarget(part, it), b) }
        addLinks(part, links, b)
        addComments(part, b)
        addConditionalFormats(cfs, ext, b)
        return b.build()
    }

    private fun addConditionalFormats(cfs: List<XElement>, ext: List<XElement>, b: SheetBuilder) {
        if (cfs.isEmpty()) return
        b.date1904 = date1904
        // Formatting that cannot be read leaves the sheet as it is rather than failing it.
        runCatching { b.conditionalFormats.addAll(conditionalFormats(cfs, ext)) }
    }

    /** Threaded comments (Excel 365) and classic cell notes; threaded comments replace Excel's fallback note on the same cell. */
    private fun addComments(part: String, b: SheetBuilder) {
        runCatching {
            val threadedCells = HashSet<Long>()
            pkg.xml(pkg.relByType(part, "/threadedComment"))?.children("threadedComment")?.forEach { c ->
                val (row, col) = c.attr("ref")?.let { SheetBuilder.parseRef(it) } ?: return@forEach
                val author = c.attr("personId")?.let { persons[it] }.orEmpty().trim()
                val text = unescape(c.child("text")?.text.orEmpty()).trim()
                val date = c.attr("dT")?.takeIf { it.isNotBlank() }
                b.addComment(SheetComment(row, col, author, text, date))
                threadedCells.add((row.toLong() shl 16) or col.toLong())
            }
            val root = pkg.xml(pkg.relByType(part, "/comments")) ?: return@runCatching
            val authors = root.child("authors")?.children("author")?.map { unescape(it.text).trim() } ?: emptyList()
            root.child("commentList")?.children("comment")?.forEach { c ->
                val (row, col) = c.attr("ref")?.let { SheetBuilder.parseRef(it) } ?: return@forEach
                if (((row.toLong() shl 16) or col.toLong()) in threadedCells) return@forEach
                val author = c.intAttr("authorId")?.let { authors.getOrNull(it) }.orEmpty()
                val raw = c.child("text")?.let { extractRichText(it) }.orEmpty()
                b.addComment(SheetComment(row, col, author, stripAuthorPrefix(raw, author)))
            }
        }
    }

    private fun extractRichText(el: XElement): String {
        val sb = StringBuilder()
        for (c in el.children) {
            when (c.name) {
                "t" -> sb.append(c.text)
                "r" -> c.child("t")?.let { sb.append(it.text) }
            }
        }
        return unescape(sb.toString())
    }

    /** A <hyperlink> of a sheet: its cells, its relationship (an address) and its place in the workbook. */
    private class PendingLink(val ref: String, val relId: String?, val location: String?)

    private fun addLinks(part: String, links: List<PendingLink>, b: SheetBuilder) {
        if (links.isEmpty()) return
        val rels = pkg.rels(part)
        for (l in links) {
            val range = SheetBuilder.parseRange(l.ref) ?: continue
            val url = l.relId?.let { rels[it]?.target }?.takeIf { it.isNotBlank() }
            val location = l.location?.takeIf { it.isNotBlank() }
            val target = when {
                url != null -> LinkTarget.Url(if (location == null) url else "$url#$location")
                location != null -> LinkTarget.Cell(location)
                else -> continue
            }
            b.addLink(range, target)
        }
    }

    /** The XmlPullParser reader, for parts the fast reader cannot read (UTF-16). */
    private fun readSheetPull(name: String, part: String, editCapture: SheetEditCapture? = null): Sheet {
        val b = SheetBuilder(name)
        var views = 0 // sheetView elements so far; only the first window counts
        var drawingId: String? = null
        val links = ArrayList<PendingLink>()
        val cfs = ArrayList<XElement>()
        val ext = ArrayList<XElement>()
        pkg.open(part)?.use { input ->
            val p = Xml.newParser(input)
            var row = -1
            var nextCol = 0
            var cellRef: Pair<Int, Int>? = null
            var cellType: String? = null
            var cellStyle = 0
            var cellMeta = 0
            var value: StringBuilder? = null
            var inlineText: StringBuilder? = null
            var formulaText: StringBuilder? = null
            var sharedSi: String? = null
            var sharedRef: String? = null
            var inV = false
            var inIsT = false
            var inF = false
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
                        "sheetView" -> {
                            if (p.attr("showGridLines").let { it == "0" || it == "false" }) b.showGridLines = false
                            views++
                        }
                        "pane" -> if (views == 1) frozenPane(b, p.attr("state"), p.attr("xSplit"), p.attr("ySplit"))
                        "col" -> {
                            val min = p.attr("min")?.toIntOrNull() ?: 1
                            val max = (p.attr("max")?.toIntOrNull() ?: min).coerceAtMost(min + 2000)
                            val w = p.attr("width")?.toFloatOrNull()
                            val hidden = p.attr("hidden").let { it == "1" || it == "true" }
                            val pt = if (w != null) SheetBuilder.charsToPt(w) else b.defaultColWidthPt
                            for (c in min..max) b.setColumnWidth(c - 1, pt, hidden)
                            if (max - min < 8 && p.attr("customWidth").let { it == "1" || it == "true" }) for (c in min..max) b.markCustomColumn(c - 1)
                        }
                        "row" -> {
                            row = (p.attr("r")?.toIntOrNull() ?: (row + 2)) - 1
                            nextCol = 0
                            val hidden = p.attr("hidden").let { it == "1" || it == "true" }
                            b.setRowHeight(row, p.attr("ht")?.toFloatOrNull(), hidden)
                            if (p.attr("customHeight").let { it == "1" || it == "true" }) b.markCustomRow(row)
                        }
                        "c" -> {
                            cellRef = p.attr("r")?.let { SheetBuilder.parseRef(it) } ?: (row to nextCol)
                            cellType = p.attr("t")
                            cellStyle = p.attr("s")?.toIntOrNull() ?: 0
                            cellMeta = p.attr("cm")?.toIntOrNull() ?: 0
                            value = null
                            inlineText = null
                            formulaText = null
                            sharedSi = null
                            sharedRef = null
                        }
                        "v" -> { inV = true; value = StringBuilder() }
                        "f" -> if (editCapture != null && cellRef != null) {
                            inF = true
                            formulaText = StringBuilder()
                            if (p.attr("t") == "shared") {
                                sharedSi = p.attr("si")
                                sharedRef = p.attr("ref")
                            } else if (p.attr("t") == "array") {
                                sharedRef = p.attr("ref")
                            }
                        }
                        "is" -> inlineText = StringBuilder()
                        "t" -> if (inlineText != null) inIsT = true
                        "mergeCell" -> p.attr("ref")?.let { SheetBuilder.parseRange(it) }?.let { b.addMerge(it) }
                        "drawing" -> drawingId = p.relAttr("id")
                        "hyperlink" -> p.attr("ref")?.let { links.add(PendingLink(it, p.relAttr("id"), p.attr("location"))) }
                        "conditionalFormatting" -> cfs.add(Xml.element(p))
                        "extLst" -> ext.add(Xml.element(p))
                    }
                    XmlPullParser.TEXT -> {
                        if (inV) value?.append(p.text)
                        if (inIsT) inlineText?.append(p.text)
                        if (inF) formulaText?.append(p.text)
                    }
                    XmlPullParser.END_TAG -> when (p.name) {
                        "v" -> inV = false
                        "t" -> inIsT = false
                        "f" -> inF = false
                        "c" -> {
                            val ref = cellRef
                            if (ref != null) {
                                val cell = makeCell(cellType, cellStyle, value?.toString(), inlineText?.toString())
                                b.addCell(ref.first, ref.second, cell)
                                editCapture?.recordCell(ref.first, ref.second, cellStyle, formulaText?.toString(), sharedSi, sharedRef, cellMeta)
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
        addLinks(part, links, b)
        addComments(part, b)
        addConditionalFormats(cfs, ext, b)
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
                val d = NumberFormatter.parseNumber(v)
                if (d == null) {
                    SheetCell("", CellKind.EMPTY, style)
                } else {
                    val r = NumberFormatter.format(d, fmt, date1904)
                    SheetCell(r.text, CellKind.NUMBER, style, r.color, d)
                }
            }
        }
    }

    // ---------------------------------------------------------------- drawings

    private fun readDrawing(part: String?, b: SheetBuilder) {
        val root = pkg.xml(part ?: return) ?: return
        for (anchor in root.children) {
            if (anchor.name !in setOf("twoCellAnchor", "oneCellAnchor", "absoluteAnchor")) continue
            val from = anchor.child("from")
            val to = anchor.child("to")
            val ext = anchor.child("ext")
            fun cell(e: XElement?, n: String) = e?.child(n)?.text?.trim()?.toIntOrNull()
            fun off(e: XElement?, n: String) = (e?.child(n)?.text?.trim()?.toFloatOrNull() ?: 0f) / EMU_PER_PT
            val extW = (ext?.floatAttr("cx") ?: 0f) / EMU_PER_PT
            val extH = (ext?.floatAttr("cy") ?: 0f) / EMU_PER_PT
            // A chart (c:chart), a SmartArt diagram (dgm:relIds), else a picture.
            val frame = anchor.descendants("graphicFrame").firstOrNull()
            val chart = frame?.descendants("chart")?.firstOrNull()
                ?.relAttr("id")?.let { id -> readChart(pkg.relTarget(part, id)) }
            val diagram = if (chart == null) {
                frame?.descendants("relIds")?.firstOrNull()?.let { relIds ->
                    PptxParser.parseDiagram(pkg, part, relIds, theme, extW * EMU_PER_PT, extH * EMU_PER_PT)
                }
            } else {
                null
            }
            val img = if (chart != null || diagram != null) {
                null
            } else {
                val blip = anchor.descendants("blip").firstOrNull() ?: continue
                pkg.image(part, blip.relAttr("embed")) ?: continue
            }
            if (anchor.name == "absoluteAnchor") {
                val pos = anchor.child("pos")
                val x = (pos?.floatAttr("x") ?: 0f) / EMU_PER_PT
                val y = (pos?.floatAttr("y") ?: 0f) / EMU_PER_PT
                b.addImage(SheetBuilder.Anchor(img, 0, 0, x, y, null, null, 0f, 0f, extW, extH, chart, diagram))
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
                    diagram = diagram,
                ),
            )
        }
    }

    /**
     * The chart of a frame. One of the kinds without values of its own waits, as an empty chart, in [waiting]
     * until all sheets are read: its cells may be on any of them.
     */
    private fun readChart(part: String?): Chart? {
        val root = pkg.xml(part ?: return null) ?: return null
        if (!ChartExParser.isChartEx(root)) return ChartParts.read(pkg, part, ColorResolver(theme))
        return Chart(null, emptyList(), emptyList(), null).also { waiting[it] = part }
    }

    private val waiting = IdentityHashMap<Chart, String>()

    /** [sheets] with the charts that were [waiting] for the cells [cells] finds. */
    private fun withCharts(sheets: List<Sheet>, cells: ChartCells): List<Sheet> {
        if (waiting.isEmpty()) return sheets
        return sheets.map { s ->
            if (s.charts.none { it.chart in waiting }) return@map s
            val charts = s.charts.mapNotNull { c ->
                val part = waiting[c.chart] ?: return@mapNotNull c
                ChartParts.read(pkg, part, ColorResolver(theme), cells = cells)
                    ?.let { SheetChart(it, c.row, c.col, c.offsetXPt, c.offsetYPt, c.widthPt, c.heightPt, c.end) }
            }
            Sheet(
                s.name, s.rows, s.columnWidthsPt, s.rowHeightsPt, s.merges, s.showGridLines, s.images, charts, s.diagrams, s.links,
                s.comments, s.frozenRows, s.frozenCols,
            )
        }
    }

    companion object {
        private val TYPES = arrayOf("s", "n", "inlineStr", "str", "b", "e", "d")
        private val TYPE_BYTES = Array(TYPES.size) { ByteXmlReader.name(TYPES[it]) }
        private val C = ByteXmlReader.name("c")
        private val V = ByteXmlReader.name("v")
        private val R = ByteXmlReader.name("r")
        private val S = ByteXmlReader.name("s")
        private val T = ByteXmlReader.name("t")
        private val ROW = ByteXmlReader.name("row")
        private val IS = ByteXmlReader.name("is")
        private val SI = ByteXmlReader.name("si")
        private val RPH = ByteXmlReader.name("rPh")
        private val PHONETIC_PR = ByteXmlReader.name("phoneticPr")
        private val HT = ByteXmlReader.name("ht")
        private val CUSTOM_HEIGHT = ByteXmlReader.name("customHeight")
        private val CUSTOM_WIDTH = ByteXmlReader.name("customWidth")
        private val HIDDEN = ByteXmlReader.name("hidden")
        private val SHEET_FORMAT_PR = ByteXmlReader.name("sheetFormatPr")
        private val DEFAULT_ROW_HEIGHT = ByteXmlReader.name("defaultRowHeight")
        private val DEFAULT_COL_WIDTH = ByteXmlReader.name("defaultColWidth")
        private val BASE_COL_WIDTH = ByteXmlReader.name("baseColWidth")
        private val SHEET_VIEW = ByteXmlReader.name("sheetView")
        private val SHOW_GRID_LINES = ByteXmlReader.name("showGridLines")
        private val CONDITIONAL_FORMATTING = ByteXmlReader.name("conditionalFormatting")
        private val EXT_LST = ByteXmlReader.name("extLst")

        /** Excel's default data bar blue, and the red of negative bars. */
        private const val DEFAULT_BAR = 0xFF638EC6.toInt()
        private const val NEGATIVE_BAR = 0xFFFF0000.toInt()
        private val PANE = ByteXmlReader.name("pane")
        private val STATE = ByteXmlReader.name("state")
        private val X_SPLIT = ByteXmlReader.name("xSplit")
        private val Y_SPLIT = ByteXmlReader.name("ySplit")
        private val COL = ByteXmlReader.name("col")
        private val MIN = ByteXmlReader.name("min")
        private val MAX = ByteXmlReader.name("max")
        private val WIDTH = ByteXmlReader.name("width")
        private val MERGE_CELL = ByteXmlReader.name("mergeCell")
        private val REF = ByteXmlReader.name("ref")
        private val CM = ByteXmlReader.name("cm")
        private val F = ByteXmlReader.name("f")
        private val DRAWING = ByteXmlReader.name("drawing")
        private val HYPERLINK = ByteXmlReader.name("hyperlink")
        private val LOCATION = ByteXmlReader.name("location")
        private val ID = ByteXmlReader.name("id")

        /** A worksheet part this large is shown after its first [PREVIEW_ROWS] rows are read. */
        private const val PREVIEW_MIN_BYTES = 2L shl 20
        private const val PREVIEW_ROWS = 200

        private const val EMU_PER_PT = 12700f
        private val ESCAPE = Regex("_x([0-9A-Fa-f]{4})_")

        /** Decodes the _xHHHH_ escapes SpreadsheetML uses for control characters. */
        fun unescape(s: String): String =
            if (!s.contains("_x")) s else ESCAPE.replace(s) { it.groupValues[1].toInt(16).toChar().toString() }

        /** Strips Excel's default "Author:\n" prefix from classic cell notes so the author name is not shown twice. */
        internal fun stripAuthorPrefix(raw: String, author: String): String {
            val t = raw.replace("\r\n", "\n").replace('\r', '\n')
            val stripped = if (author.isNotEmpty() && t.startsWith("$author:")) {
                val rest = t.substring(author.length + 1)
                if (rest.startsWith('\n')) rest.substring(1) else t
            } else {
                t
            }
            return stripped.trim()
        }
    }
}
