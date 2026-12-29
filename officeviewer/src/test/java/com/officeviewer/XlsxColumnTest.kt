package com.officeviewer

import com.officeviewer.internal.edit.CellStylePatch
import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.SheetBuilder
import com.officeviewer.internal.formula.FormulaText
import com.officeviewer.internal.xlsx.XlsxEditSession
import com.officeviewer.internal.xlsx.XlsxParser
import com.officeviewer.model.CellRange
import com.officeviewer.model.Sheet
import com.officeviewer.model.Workbook
import com.officeviewer.ui.OfficeEditState
import com.officeviewer.ui.SaveResult
import kotlinx.coroutines.runBlocking
import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertTrue
import org.junit.Rule
import org.junit.Test
import org.junit.rules.TemporaryFolder
import java.io.File
import java.util.zip.ZipEntry
import java.util.zip.ZipFile
import java.util.zip.ZipOutputStream
import kotlin.math.roundToInt

/** Columns inserted and deleted in XLSX files, and what of rows works the same way. */
class XlsxColumnTest {
    @get:Rule
    val tmp = TemporaryFolder()

    private val ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    private val rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    private val pkgRel = "http://schemas.openxmlformats.org/package/2006/relationships"
    private val types = "application/vnd.openxmlformats-officedocument.spreadsheetml"

    /** Two sheets, "Data" and "Other", of the XML in their `worksheet`; [parts] are added as they are. */
    private fun book(data: String, other: String = "<sheetData/>", names: String = "", overrides: String = "", parts: Map<String, String> = emptyMap()): File {
        val file = tmp.newFile("b${System.nanoTime()}.xlsx")
        ZipOutputStream(file.outputStream()).use { z ->
            fun put(name: String, text: String) {
                z.putNextEntry(ZipEntry(name))
                z.write(text.toByteArray())
                z.closeEntry()
            }
            put(
                "[Content_Types].xml",
                """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/><Override PartName="/xl/workbook.xml" ContentType="$types.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="$types.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="$types.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="$types.styles+xml"/>$overrides</Types>""",
            )
            put("_rels/.rels", """<Relationships xmlns="$pkgRel"><Relationship Id="r1" Type="$rel/officeDocument" Target="xl/workbook.xml"/></Relationships>""")
            put("xl/_rels/workbook.xml.rels", """<Relationships xmlns="$pkgRel"><Relationship Id="s1" Type="$rel/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="s2" Type="$rel/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="st" Type="$rel/styles" Target="styles.xml"/></Relationships>""")
            put("xl/workbook.xml", """<workbook xmlns="$ns" xmlns:r="$rel"><sheets><sheet name="Data" sheetId="1" r:id="s1"/><sheet name="Other" sheetId="2" r:id="s2"/></sheets>${if (names.isEmpty()) "" else "<definedNames>$names</definedNames>"}</workbook>""")
            put("xl/styles.xml", """<styleSheet xmlns="$ns"><fonts count="2"><font><sz val="11"/></font><font><b/><sz val="11"/></font></fonts><fills count="2"><fill/><fill><patternFill patternType="solid"><fgColor rgb="FFFFCC00"/></patternFill></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="3"><xf fontId="0"/><xf fontId="1" applyFont="1"/><xf fontId="1" fillId="1" numFmtId="4" applyFont="1" applyFill="1" applyNumberFormat="1"/></cellXfs></styleSheet>""")
            put("xl/worksheets/sheet1.xml", """<worksheet xmlns="$ns" xmlns:r="$rel">$data</worksheet>""")
            put("xl/worksheets/sheet2.xml", """<worksheet xmlns="$ns" xmlns:r="$rel">$other</worksheet>""")
            for ((name, text) in parts) put(name, text)
        }
        return file
    }

    /** `A1=1 B1==A1*2|2 C1=text`: numbers, formulas with their value and texts; `!` after the reference makes it bold. */
    private fun cells(text: String): String = "<sheetData>" + text.split(' ').map { it.substringBefore('=') to it.substringAfter('=') }
        .groupBy { (ref, _) -> ref.filter { it.isDigit() }.toInt() }.toSortedMap().entries.joinToString("") { (r, list) ->
            """<row r="$r" spans="1:3">""" + list.joinToString("") { (ref, x) ->
                val open = "<c r=\"${ref.trimEnd('!')}\"${if (ref.endsWith("!")) " s=\"1\"" else ""}"
                when {
                    x.startsWith("=") -> "$open><f>${x.substring(1).substringBefore('|')}</f><v>${x.substringAfter('|')}</v></c>"
                    x.toDoubleOrNull() != null -> "$open><v>$x</v></c>"
                    else -> "$open t=\"inlineStr\"><is><t>$x</t></is></c>"
                }
            } + "</row>"
        } + "</sheetData>"

    private fun open(file: File, streamFrom: Long = Long.MAX_VALUE): OfficeEditState {
        val base = tmp.newFile().also { file.copyTo(it, overwrite = true) }
        val parsed = OpcPackage(file).use { XlsxParser(it, it.mainPart()!!).parseEditable() }
        return OfficeEditState().apply { attach(XlsxEditSession(parsed, base, streamFrom), file, null, file.name, true, tmp.root) }
    }

    private fun at(ref: String): Pair<Int, Int> = FormulaText.part(ref)!!.let { it.row to it.col }
    private fun range(ref: String) = SheetBuilder.parseRange(ref)!!
    private fun OfficeEditState.sheet(i: Int = 0): Sheet = (document as Workbook).sheets[i]
    private fun OfficeEditState.raw(ref: String, sheet: Int = 0) = at(ref).let { (r, c) -> rawCell(sheet, r, c) }
    private fun OfficeEditState.show(ref: String, sheet: Int = 0) = at(ref).let { (r, c) -> sheet(sheet).cell(r, c)?.text ?: "" }
    private fun OfficeEditState.set(ref: String, raw: String, sheet: Int = 0) = at(ref).let { (r, c) -> setCell(sheet, r, c, raw) }
    private fun OfficeEditState.row(r: Int, sheet: Int = 0) = (0 until sheet(sheet).colCount).joinToString("|") { sheet(sheet).cell(r - 1, it)?.text ?: "" }
    private fun save(s: OfficeEditState): File = tmp.newFile().also { runBlocking { assertEquals(SaveResult.Saved, s.saveTo(it)) } }
    private fun part(file: File, name: String) = ZipFile(file).use { z -> z.getInputStream(z.getEntry(name)).readBytes().decodeToString() }
    private fun sheetXml(file: File, sheet: Int = 1) = part(file, "xl/worksheets/sheet$sheet.xml")
    private fun attributes(xml: String, tag: String, name: String) = Regex("<(?:\\w+:)?$tag(?: [^>]*?)? $name=\"([^\"]*)\"").findAll(xml).map { it.groupValues[1] }.toList()
    private fun texts(xml: String, tag: String) = Regex("<(?:\\w+:)?$tag(?: [^>]*)?>([^<]*)</").findAll(xml).map { it.groupValues[1] }.toList()

    /** Runs [check] on the state after [change], after undo and redo, and on what was saved. */
    private fun changed(file: File, change: OfficeEditState.() -> Boolean, check: (OfficeEditState) -> Unit): File {
        val before = open(file)
        val state = open(file)
        assertTrue(state.change())
        check(state)
        state.undo()
        for (i in 0..1) for (r in 1..9) assertEquals(before.row(r, i), state.row(r, i))
        assertEquals(before.sheet().merges, state.sheet().merges)
        assertEquals(before.sheet().columnWidthsPt.toList(), state.sheet().columnWidthsPt.toList())
        state.redo()
        check(state)
        val saved = save(state)
        check(open(saved))
        return saved
    }

    @Test
    fun insertsAColumn() {
        val file = book(cells("A1=1 B1!=2 C1==A1+B1|3 A2=x C2==SUM(A1:B1)|3"), cells("A1==Data!B1*10|20"), names = "<definedName name=\"Both\">Data!\$A\$1:\$B\$1</definedName>")
        val saved = changed(file, { insertCol(0, 1) }) {
            assertEquals("1||2|3", it.row(1))
            assertEquals("x|||3", it.row(2))
            assertEquals("=A1+C1", it.raw("D1"))
            assertEquals("=SUM(A1:C1)", it.raw("D2"))
            assertEquals("=Data!C1*10", it.raw("A1", 1))
            assertTrue(it.sheet().cell(0, 2)!!.style.bold)
        }
        assertTrue("Data!\$A\$1:\$C\$1" in part(saved, "xl/workbook.xml"))
        assertFalse("spans" in sheetXml(saved))
        // What is typed in the new column counts, and stays when more columns move it.
        val state = open(file)
        state.insertCol(0, 1)
        state.set("B1", "5")
        assertEquals("8", state.show("D2"))
        state.insertCol(0, 0)
        assertEquals("|1|5|2|3", state.row(1))
        assertEquals("8", state.show("E2"))
        assertEquals("|1|5|2|3", open(save(state)).row(1))
    }

    private val yellow = 0xFFFFCC00.toInt()
    private fun OfficeEditState.fill(ref: String) = at(ref).let { (r, c) -> sheet().cell(r, c)?.style?.fill }

    /** `!` of [cells] makes bold ones yellow with two decimals too. */
    private fun yellow(cells: String) = cells.replace("s=\"1\"", "s=\"2\"")

    @Test
    fun newRowsAndColumnsAreFormattedLikeTheOneBefore() {
        val file = book(yellow(cells("A1=1 B1!=2 A2!=3 B2=4 A3=5 B3=6")))
        val row = changed(file, { insertRow(0, 1) }) {
            assertEquals(listOf(null, yellow, yellow, null), listOf("A2", "B2", "A3", "B3").map { ref -> it.fill(ref) })
            assertEquals("|", it.row(2))
        }
        val column = changed(file, { insertCol(0, 1) }) {
            assertEquals(listOf(null, null, yellow), listOf("A1", "B1", "C1").map { ref -> it.fill(ref) })
            assertEquals(listOf(yellow, yellow, null), listOf("A2", "B2", "C2").map { ref -> it.fill(ref) })
        }
        // What is typed there has the number format too, also after it was saved.
        for (state in listOf(open(file).apply { insertRow(0, 1) }, open(row))) {
            state.set("B2", "1234.5")
            assertEquals("1,234.50", open(save(state)).show("B2"))
        }
        open(column).apply { set("B2", "7") }.let { assertEquals("7.00", it.show("B2")) }
        // The first ones have none to be like.
        changed(file, { insertRow(0, 0) }) { assertEquals(listOf(null, null, yellow), listOf("A1", "B1", "B2").map { ref -> it.fill(ref) }) }
        changed(file, { insertCol(0, 0) }) { assertEquals(listOf(null, null, yellow), listOf("A1", "A2", "B2").map { ref -> it.fill(ref) }) }
    }

    @Test
    fun formatsOfNewRowsAndColumnsComeFromEditsAndOtherNewOnes() {
        val file = book(yellow(cells("A1=1 B1!=2 C1=3 A2=4 B2=5 C2=6")))
        val state = open(file)
        val green = 0xFF00FF00.toInt()
        assertTrue(state.updateCellStyle(0, 0, 0, CellStylePatch(fill = green)))
        state.insertRow(0, 1)
        state.insertRow(0, 2)
        state.insertCol(0, 2)
        state.insertCol(0, 1)
        fun check(s: OfficeEditState) {
            for (r in 1..3) assertEquals("row $r", listOf(green, green, yellow, yellow, null), listOf("A", "B", "C", "D", "E").map { s.fill("$it$r") })
            assertEquals(null, s.fill("C4"))
        }
        check(state)
        check(open(save(state)))
        // The row they are like may be gone, and the changes undone and done again.
        state.deleteRow(0, 0)
        assertEquals(listOf(green, yellow), listOf(state.fill("A1"), state.fill("C1")))
        open(save(state)).let { assertEquals(listOf(green, yellow), listOf(it.fill("A1"), it.fill("C1"))) }
        repeat(5) { state.undo() }
        assertEquals(listOf(green, yellow, null), listOf("A1", "B1", "A2").map { ref -> state.fill(ref) })
        repeat(4) { state.redo() }
        check(state)
    }

    @Test
    fun theFirstRowOfATableIsNotFormattedLikeItsHeader() {
        val file = tableBook { yellow(cells(it.replace("B1=", "B1!=").replace("C1=", "C1!=").replace("C2=", "C2!="))) }
        changed(file, { insertRow(0, 1) }) { assertEquals(listOf(null, yellow, yellow), listOf("B2", "C2", "C3").map { ref -> it.fill(ref) }) }
        changed(file, { insertRow(0, 2) }) { assertEquals(listOf(null, yellow), listOf("B3", "C3").map { ref -> it.fill(ref) }) }
    }

    @Test
    fun deletesAColumn() {
        val file = book(cells("A1=1 B1=2 C1=3 D1==A1+B1|3 E1==SUM(A1:C1)|6"), cells("A1==Data!B1|2 B1==Data!C1|3"))
        changed(file, { deleteCol(0, 1) }) {
            assertEquals("=A1+#REF!", it.raw("C1"))
            assertEquals("#REF!", it.show("C1"))
            assertEquals("1|3|#REF!|4", it.row(1))
            assertEquals("=SUM(A1:B1)", it.raw("D1"))
            assertEquals("=#REF!", it.raw("A1", 1).replace("Data!", ""))
            assertEquals("3", it.show("B1", 1))
        }
        // Columns there are none of are not deleted.
        assertFalse(open(file).deleteCol(0, 9))
    }

    @Test
    fun layoutMovesWithColumns() {
        val file = book(
            """<sheetViews><sheetView workbookViewId="0"><pane xSplit="2" ySplit="1" topLeftCell="C2" activePane="bottomRight" state="frozen"/></sheetView></sheetViews><cols><col min="1" max="1" width="20" customWidth="1"/><col min="2" max="2" width="30" hidden="1" customWidth="1"/><col min="3" max="4" width="40" customWidth="1"/></cols>""" +
                cells("A1=1 B1=2 C1=3 D1=4 E1=5") + """<mergeCells count="2"><mergeCell ref="A3:C3"/><mergeCell ref="D3:E3"/></mergeCells><hyperlinks><hyperlink ref="D1" location="A1"/></hyperlinks><colBreaks count="1" manualBreakCount="1"><brk id="3" max="1048575" man="1"/></colBreaks>""",
        )
        val old = open(file).sheet().columnWidthsPt
        val saved = changed(file, { insertCol(0, 1) }) {
            // As wide as the one on the left.
            assertEquals(listOf(old[0], old[0], old[1], old[2], old[3]), it.sheet().columnWidthsPt.take(5))
            assertEquals(setOf(range("A3:D3"), range("E3:F3")), it.sheet().merges.toSet())
            assertEquals(3 to 1, it.sheet().frozenCols to it.sheet().frozenRows)
            assertEquals(range("E1:E1"), it.sheet().links.single().range)
        }
        assertEquals(listOf("4"), attributes(sheetXml(saved), "brk", "id"))
        assertEquals(listOf("D2"), attributes(sheetXml(saved), "pane", "topLeftCell"))
        // Not hidden like the one on its left.
        changed(file, { insertCol(0, 2) }) {
            assertTrue(it.sheet().columnWidthsPt[2] > 0f)
            assertEquals(listOf(old[0], old[1]), it.sheet().columnWidthsPt.take(2))
            assertEquals(old[2], it.sheet().columnWidthsPt[3], 0.01f)
            assertEquals(2, it.sheet().frozenCols)
        }
        changed(file, { deleteCol(0, 3) }) {
            assertEquals(listOf(range("A3:C3")), it.sheet().merges)
            assertEquals(old.take(3), it.sheet().columnWidthsPt.take(3))
            assertEquals(emptyList<Any>(), it.sheet().links)
        }
        // A width that was set goes along.
        val state = open(file)
        state.setColumnWidth(0, 4, 90f)
        state.insertCol(0, 0)
        assertEquals(90f, state.sheet().columnWidthsPt[5], 0.01f)
        assertEquals(90f, open(save(state)).sheet().columnWidthsPt[5], 0.01f)
        state.deleteCol(0, 5)
        assertFalse(90f in state.sheet().columnWidthsPt.toList())
        assertFalse(90f in open(save(state)).sheet().columnWidthsPt.toList())
    }

    private val x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
    private val rules = """<protectedRanges><protectedRange sqref="B1:C2" name="p"/></protectedRanges><autoFilter ref="A1:D4"><filterColumn colId="2"><filters><filter val="3"/></filters></filterColumn><sortState ref="A2:D4"><sortCondition ref="C2:C4"/></sortState></autoFilter>""" +
        """<conditionalFormatting sqref="C2:C4"><cfRule type="expression" dxfId="0" priority="1"><formula>C2&gt;${'$'}B${'$'}2</formula></cfRule></conditionalFormatting>""" +
        """<dataValidations count="2"><dataValidation type="list" sqref="B2"><formula1>${'$'}C${'$'}2:${'$'}C${'$'}4</formula1></dataValidation><dataValidation type="whole" sqref="C3"><formula1>C2</formula1><formula2>9</formula2></dataValidation></dataValidations>""" +
        """<ignoredErrors><ignoredError sqref="C2:C4" numberStoredAsText="1"/></ignoredErrors>""" +
        """<extLst><ext xmlns:x14="$x14" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" uri="{1}"><x14:sparklineGroups><x14:sparklineGroup><x14:colorSeries rgb="FF000000"/><x14:sparklines><x14:sparkline><xm:f>Data!A2:C2</xm:f><xm:sqref>D2</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext>""" +
        """<ext xmlns:x14="$x14" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" uri="{2}"><x14:dataValidations count="1"><x14:dataValidation type="list"><x14:formula1><xm:f>Other!C1:C3</xm:f></x14:formula1><xm:sqref>C4</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>"""

    @Test
    fun rulesMoveWithColumns() {
        val other = cells("A1=1") + """<conditionalFormatting sqref="A1"><cfRule type="expression" dxfId="0" priority="1"><formula>Data!C1=A1</formula></cfRule></conditionalFormatting>"""
        val file = book(cells("A1=1 B1=2 C1=3 D1=4") + rules, other)
        val state = open(file)
        assertTrue(state.insertCol(0, 1))
        var saved = save(state)
        var xml = sheetXml(saved)
        assertEquals(listOf("C1:D2"), attributes(xml, "protectedRange", "sqref"))
        assertEquals("A1:E4", attributes(xml, "autoFilter", "ref").single())
        assertEquals("3", attributes(xml, "filterColumn", "colId").single())
        assertEquals("A2:E4" to "D2:D4", attributes(xml, "sortState", "ref").single() to attributes(xml, "sortCondition", "ref").single())
        assertEquals("D2:D4", attributes(xml, "conditionalFormatting", "sqref").single())
        assertEquals("D2&gt;\$C\$2", texts(xml, "formula").single())
        assertEquals(listOf("C2", "D3"), attributes(xml, "dataValidation", "sqref"))
        assertEquals(listOf("\$D\$2:\$D\$4", "D2"), texts(xml, "formula1"))
        assertEquals("D2:D4", attributes(xml, "ignoredError", "sqref").single())
        assertEquals(listOf("Data!A2:D2", "Other!C1:C3"), texts(xml, "f"))
        assertEquals(listOf("E2", "D4"), texts(xml, "sqref"))
        assertEquals("Data!D1=A1", texts(sheetXml(saved, 2), "formula").single())
        // Without their column rules go, and with them lists that would be empty.
        state.undo()
        assertTrue(state.deleteCol(0, 2))
        saved = save(state)
        xml = sheetXml(saved)
        assertFalse("conditionalFormatting" in xml || "filterColumn" in xml || "sortState" in xml || "ignoredError" in xml || "Other!" in xml)
        assertEquals("1", attributes(xml, "dataValidations", "count").single())
        assertEquals("#REF!", texts(xml, "formula1").single())
        assertEquals(listOf("Data!A2:B2") to listOf("C2"), texts(xml, "f") to texts(xml, "sqref"))
        assertEquals("Data!#REF!=A1", texts(sheetXml(saved, 2), "formula").single().replace("=#REF!", "=Data!#REF!").let { if (it.startsWith("#REF!")) "Data!$it" else it })
        state.undo()
        assertEquals(sheetXml(file), sheetXml(save(state)))
    }

    @Test
    fun rulesMoveWithRows() {
        val file = book(cells("A1=1 B1=2 C1=3 D1=4") + rules)
        val state = open(file)
        assertTrue(state.insertRow(0, 1))
        val xml = sheetXml(save(state))
        assertEquals("A1:D5", attributes(xml, "autoFilter", "ref").single())
        assertEquals("2", attributes(xml, "filterColumn", "colId").single())
        assertEquals("C3:C5", attributes(xml, "sortCondition", "ref").single())
        assertEquals(listOf("B3", "C4"), attributes(xml, "dataValidation", "sqref"))
        assertEquals(listOf("\$C\$3:\$C\$5", "C3"), texts(xml, "formula1"))
        assertEquals("C3&gt;\$B\$3", texts(xml, "formula").single())
        assertEquals(listOf("Data!A3:C3", "Other!C1:C3"), texts(xml, "f"))
        assertEquals(listOf("D3", "C5"), texts(xml, "sqref"))
    }

    @Test
    fun aRuleWhoseFirstColumnGoesStaysWithItsCells() {
        val file = book(cells("A1=1 B1=2 C1=3") + """<conditionalFormatting sqref="B1:C1"><cfRule type="expression" dxfId="0" priority="1"><formula>B2&gt;1</formula></cfRule></conditionalFormatting>""")
        val state = open(file)
        assertTrue(state.deleteCol(0, 1))
        val xml = sheetXml(save(state))
        assertEquals("B1:B1".substringBefore(':'), attributes(xml, "conditionalFormatting", "sqref").single().substringBefore(':'))
        assertEquals("B2&gt;1", texts(xml, "formula").single())
    }

    private val drawingNs = "http://schemas.openxmlformats.org/drawingml/2006"

    @Test
    fun chartsAndCommentsMoveWithColumns() {
        fun anchor(c1: Int, c2: Int) = """<xdr:from><xdr:col>$c1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>$c2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"""
        val file = book(
            cells("A1=1 B1=2 C1=3") + """<drawing r:id="d"/><legacyDrawing r:id="v"/>""",
            overrides = """<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/><Override PartName="/xl/comments1.xml" ContentType="$types.comments+xml"/>""",
            parts = mapOf(
                "xl/worksheets/_rels/sheet1.xml.rels" to """<Relationships xmlns="$pkgRel"><Relationship Id="d" Type="$rel/drawing" Target="../drawings/drawing1.xml"/><Relationship Id="v" Type="$rel/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/><Relationship Id="c" Type="$rel/comments" Target="../comments1.xml"/></Relationships>""",
                "xl/drawings/drawing1.xml" to """<xdr:wsDr xmlns:xdr="$drawingNs/spreadsheetDrawing" xmlns:a="$drawingNs/main"><xdr:twoCellAnchor>${anchor(1, 3)}<xdr:graphicFrame><a:graphic><a:graphicData uri="$drawingNs/chart"><c:chart xmlns:c="$drawingNs/chart" xmlns:r="$rel" r:id="c1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>""",
                "xl/drawings/_rels/drawing1.xml.rels" to """<Relationships xmlns="$pkgRel"><Relationship Id="c1" Type="$rel/chart" Target="../charts/chart1.xml"/></Relationships>""",
                "xl/charts/chart1.xml" to """<c:chartSpace xmlns:c="$drawingNs/chart"><c:chart><c:plotArea><c:barChart><c:ser><c:idx val="0"/><c:val><c:numRef><c:f>Data!${'$'}A${'$'}1:${'$'}C${'$'}1</c:f><c:numCache><c:ptCount val="3"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser><c:ser><c:idx val="1"/><c:val><c:numRef><c:f>Other!${'$'}B${'$'}1</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>""",
                "xl/comments1.xml" to """<comments xmlns="$ns"><authors><author>An</author></authors><commentList><comment ref="B1" authorId="0"><text><t>note</t></text></comment><comment ref="C1" authorId="0"><text><t>gone</t></text></comment></commentList></comments>""",
                "xl/drawings/vmlDrawing1.vml" to """<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape id="s1" type="#t"><x:ClientData ObjectType="Note"><x:Anchor>2, 15, 0, 2, 4, 15, 3, 1</x:Anchor><x:Row>0</x:Row><x:Column>1</x:Column></x:ClientData></v:shape></xml>""",
            ),
        )
        val saved = changed(file, { insertCol(0, 1) }) {
            assertEquals(2, it.sheet().charts.single().col)
            assertEquals(listOf(2 to "note", 3 to "gone"), it.sheet().comments.map { c -> c.col to c.text })
        }
        assertEquals(listOf("2", "4"), texts(part(saved, "xl/drawings/drawing1.xml"), "col"))
        assertEquals(listOf("Data!\$A\$1:\$D\$1", "Other!\$B\$1"), texts(part(saved, "xl/charts/chart1.xml"), "f"))
        val vml = part(saved, "xl/drawings/vmlDrawing1.vml")
        assertEquals("2", texts(vml, "Column").single())
        assertEquals(listOf("3", "5"), texts(vml, "Anchor").single().split(',').map { it.trim() }.let { listOf(it[0], it[4]) })
        changed(file, { deleteCol(0, 2) }) { assertEquals(listOf("note"), it.sheet().comments.map { c -> c.text }) }
        val rows = open(file).also { assertTrue(it.insertRow(0, 0)) }
        assertEquals("Data!\$A\$2:\$C\$2", texts(part(save(rows), "xl/charts/chart1.xml"), "f").first())
    }

    /** What is not to be sized with the cells under it keeps its size, and what is not to be moved its place too. */
    @Test
    fun objectsKeepTheirSizeWhenAskedTo() {
        // Columns of 48 points but C, which has twice the width; EMU to a point: 12700.
        fun corner(name: String, col: Int, off: Int, row: Int) = "<xdr:$name><xdr:col>$col</xdr:col><xdr:colOff>$off</xdr:colOff><xdr:row>$row</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:$name>"
        fun anchor(editAs: String) = """<xdr:twoCellAnchor$editAs>${corner("from", 1, 127000, 2)}${corner("to", 3, 254000, 9)}<xdr:graphicFrame><a:graphic><a:graphicData uri="$drawingNs/chart"><c:chart xmlns:c="$drawingNs/chart" xmlns:r="$rel" r:id="c1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>"""
        val file = book(
            """<sheetFormatPr defaultRowHeight="15"/>""" + cells("A1=1 B1=2 C1=3 F12=4") + """<drawing r:id="d"/>""",
            overrides = """<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>""",
            parts = mapOf(
                "xl/worksheets/_rels/sheet1.xml.rels" to """<Relationships xmlns="$pkgRel"><Relationship Id="d" Type="$rel/drawing" Target="../drawings/drawing1.xml"/></Relationships>""",
                "xl/drawings/drawing1.xml" to """<xdr:wsDr xmlns:xdr="$drawingNs/spreadsheetDrawing" xmlns:a="$drawingNs/main">${anchor("")}${anchor(" editAs=\"oneCell\"")}${anchor(" editAs=\"absolute\"")}</xdr:wsDr>""",
                "xl/drawings/_rels/drawing1.xml.rels" to """<Relationships xmlns="$pkgRel"><Relationship Id="c1" Type="$rel/chart" Target="../charts/chart1.xml"/></Relationships>""",
                "xl/charts/chart1.xml" to """<c:chartSpace xmlns:c="$drawingNs/chart"><c:chart><c:plotArea><c:barChart><c:ser><c:idx val="0"/></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>""",
            ),
        )
        /** Where each object starts and how wide and high it is, in points. */
        fun boxes(s: OfficeEditState) = s.sheet().run {
            charts.map { c ->
                listOf(columnWidthsPt.take(c.col).sum() + c.offsetXPt, c.widthPt, rowHeightsPt.take(c.row).sum() + c.offsetYPt, c.heightPt).map { it.roundToInt() }
            }
        }
        val before = boxes(open(file))
        val (x, w, y, h) = before.first()
        assertEquals(List(3) { listOf(x, w, y, h) }, before)
        // Each change, and by how much it moves and widens what goes with the cells.
        val wide = 96
        for ((name, change, result) in listOf<Triple<String, OfficeEditState.() -> Boolean, Pair<Int, Int>>>(
            Triple("inside", { insertCol(0, 2) }, 0 to 48),
            Triple("before", { insertCol(0, 0) }, 48 to 0),
            Triple("deleted inside", { deleteCol(0, 2) }, 0 to -48),
            Triple("wider", { setColumnWidth(0, 2, wide.toFloat()) }, 0 to 48),
        )) {
            val expected = listOf(listOf(x + result.first, w + result.second, y, h), listOf(x + result.first, w, y, h), listOf(x, w, y, h))
            val state = open(file)
            assertTrue(name, state.change())
            assertEquals(name, expected, boxes(state))
            assertEquals("$name, saved", expected, boxes(open(save(state))))
            state.undo()
            assertEquals("$name, undone", before, boxes(state))
        }
        val rows = open(file).also { assertTrue(it.insertRow(0, 4)) }
        val high = listOf(listOf(x, w, y, h + 15), listOf(x, w, y, h), listOf(x, w, y, h))
        assertEquals(high, boxes(rows))
        assertEquals(high, boxes(open(save(rows))))
    }

    @Test
    fun columnsThatCannotBeInserted() {
        val full = open(book(cells("A1=1 XFD1=2")))
        assertFalse(full.insertCol(0, 0))
        assertEquals("2", full.show("XFD1"))
        assertTrue(full.deleteCol(0, 1))
        assertTrue(full.insertCol(0, 0))
        assertEquals("2", full.show("XFD1"))
        // An array formula of a given range is not cut.
        val array = open(book("""<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="array" ref="B1:D1">A1*{1,2,3}</f><v>1</v></c><c r="C1"><v>2</v></c><c r="D1"><v>3</v></c></row></sheetData>"""))
        assertFalse(array.insertCol(0, 2))
        assertFalse(array.deleteCol(0, 2))
        assertTrue(array.insertCol(0, 1))
        assertEquals("1||1|2|3", array.row(1))
        array.set("A1", "2")
        assertEquals("2||2|4|6", array.row(1))
        val saved = save(array)
        assertEquals(listOf("C1:E1"), attributes(sheetXml(saved), "f", "ref"))
        assertEquals("2||2|4|6", open(saved).row(1))
        assertTrue(array.deleteCol(0, 0))
        assertEquals("|#REF!|#REF!|#REF!", array.row(1))
    }

    @Test
    fun wholeRowsAndTheLastColumnStayOnTheSheet() {
        val state = open(book(cells("A1=1 B1=2 A3==SUM(1:1)|3 A4==SUM(B1:XFD1)|2")))
        assertTrue(state.insertCol(0, 1))
        assertEquals("=SUM(1:1)", state.raw("A3"))
        assertEquals("=SUM(C1:XFD1)", state.raw("A4"))
        assertEquals("3" to "2", state.show("A3") to state.show("A4"))
    }

    @Test
    fun manyChangesCanBeUndone() {
        for (seed in 1..150) {
            val random = java.util.Random(seed.toLong())
            val streamFrom = if (seed % 3 == 0) 0L else Long.MAX_VALUE
            val file = book(cells("A1=1 B1!=2 C1=3 D1==SUM(A1:C1)|6 E1==B1*2|4 A2=4 B2==A2+C1|7 C2=6 D2==\$B2|7") + "<mergeCells><mergeCell ref=\"B4:D5\"/></mergeCells>", cells("A1==Data!C1|3 B1==SUM(Data!A1:C2)|23"))
            val state = open(file, streamFrom)
            fun view(s: OfficeEditState) = (0..1).joinToString("\n") { i -> (1..12).joinToString("\n") { s.row(it, i).trimEnd('|') } } + s.sheet().merges.toSet() + (0..4).map { s.sheet().columnWidthsPt.getOrElse(it) { 48f } }
            val views = arrayListOf(view(state))
            repeat(20) {
                val done = when (random.nextInt(9)) {
                    0, 1 -> state.insertCol(0, random.nextInt(7))
                    2, 3 -> state.deleteCol(0, random.nextInt(6))
                    4 -> state.insertRow(0, random.nextInt(4))
                    5 -> state.deleteRow(0, random.nextInt(4))
                    6 -> state.setCell(0, random.nextInt(4), random.nextInt(7), "=SUM(A1:C2)")
                    7 -> state.setCell(0, random.nextInt(4), random.nextInt(7), "=SEQUENCE(2,2,3)")
                    else -> state.setCell(0, random.nextInt(4), random.nextInt(7), "${random.nextInt(9)}")
                }
                if (done) views.add(view(state))
            }
            fun plain(x: String) = x.replace("#SPILL!", "#VALUE!").replace("#CALC!", "#VALUE!")
            assertEquals("seed $seed", plain(views.last()), plain(view(open(save(state), streamFrom))))
            for (i in views.size - 2 downTo 0) {
                state.undo()
                assertEquals("seed $seed, undo to $i", views[i], view(state))
            }
            for (i in 1 until views.size) {
                state.redo()
                assertEquals("seed $seed, redo to $i", views[i], view(state))
            }
        }
    }

    @Test
    fun largeSheets() {
        val rows = 40_000
        val xml = buildString {
            append("<sheetData>")
            for (r in 1..rows) append("<row r=\"$r\"><c r=\"A$r\"><v>$r</v></c><c r=\"B$r\"><v>2</v></c><c r=\"C$r\" s=\"1\"><f>A$r*B$r</f><v>${r * 2}</v></c></row>")
            append("</sheetData>")
        }
        val state = open(book(xml, cells("A1==SUM(Data!C:C)|${rows.toLong() * (rows + 1)}")), streamFrom = 0)
        val start = System.nanoTime()
        assertTrue(state.insertCol(0, 1))
        state.set("B$rows", "7")
        val again = open(save(state), streamFrom = 0)
        assertTrue((System.nanoTime() - start) / 1e9 < 10)
        assertEquals("$rows|7|2|${rows * 2}", again.row(rows))
        assertEquals("=A$rows*C$rows" to "=SUM(Data!D:D)", again.raw("D$rows") to again.raw("A1", 1))
    }

    // ------------------------------------------------------------------ tables

    /** Items, amounts and prices in B1:D4 with a filter on the prices, a column of formulas and a total row. */
    private fun tableBook(format: (String) -> String = { cells(it) }) = book(
        format("B1=Item C1=Amount D1=Price E1=Cost B2=a C2=2 D2=10 E2==T[[#This_Row],[Amount]]*T[[#This_Row],[Price]]|20 B3=b C3=3 D3=5 E3==T[[#This_Row],[Amount]]*T[[#This_Row],[Price]]|15 B4=Sum E4==SUBTOTAL(109,T[Cost])|35 G1==SUM(T[Price])|15 G2==SUM(T[[Amount]:[Cost]])|55 G3==SUM(T[Amount])|5").replace("This_Row", "This Row") +
            """<tableParts count="1"><tablePart r:id="t"/></tableParts>""",
        cells("A1==SUM(T[Price])|15"),
        overrides = """<Override PartName="/xl/tables/table1.xml" ContentType="$types.table+xml"/>""",
        parts = mapOf(
            "xl/worksheets/_rels/sheet1.xml.rels" to """<Relationships xmlns="$pkgRel"><Relationship Id="t" Type="$rel/table" Target="../tables/table1.xml"/></Relationships>""",
            "xl/tables/table1.xml" to """<table xmlns="$ns" id="1" name="T" displayName="T" ref="B1:E4" totalsRowCount="1"><autoFilter ref="B1:E3"><filterColumn colId="2"><filters><filter val="5"/></filters></filterColumn></autoFilter><sortState ref="B2:E3"><sortCondition ref="D2:D3"/></sortState><tableColumns count="4"><tableColumn id="1" name="Item" totalsRowLabel="Sum"/><tableColumn id="2" name="Amount"/><tableColumn id="3" name="Price"/><tableColumn id="4" name="Cost" totalsRowFunction="sum"><calculatedColumnFormula>T[[#This Row],[Amount]]*T[[#This Row],[Price]]</calculatedColumnFormula></tableColumn></tableColumns></table>""",
        ),
    )

    private fun tableXml(file: File) = part(file, "xl/tables/table1.xml")

    @Test
    fun aTableGetsAColumn() {
        val saved = changed(tableBook(), { insertCol(0, 3) }) {
            assertEquals("|Item|Amount|Column1|Price|Cost||15", it.row(1))
            assertEquals("|a|2||10|20||55", it.row(2))
            assertEquals("|Sum||||35", it.row(4).trimEnd('|'))
            assertEquals("=SUM(T[Price])", it.raw("H1"))
        }
        val xml = tableXml(saved)
        assertEquals("B1:F4", attributes(xml, "table", "ref").single())
        assertEquals(listOf("Item", "Amount", "Column1", "Price", "Cost"), attributes(xml, "tableColumn", "name"))
        assertEquals(listOf("1", "2", "5", "3", "4"), attributes(xml, "tableColumn", "id"))
        assertEquals("5", attributes(xml, "tableColumns", "count").single())
        assertEquals("3", attributes(xml, "filterColumn", "colId").single())
        assertEquals("B1:F3" to "E2:E3", attributes(xml, "autoFilter", "ref").single() to attributes(xml, "sortCondition", "ref").single())
        // Another one gets another name, and what is typed in its header is what it is called.
        val state = open(tableBook())
        state.insertCol(0, 3)
        state.insertCol(0, 3)
        assertEquals("|Item|Amount|Column2|Column1|Price|Cost||15", state.row(1))
        state.set("D1", "Tax")
        state.set("D2", "4")
        state.set("H7", "=SUM(T[Tax])")
        assertEquals("4", state.show("H7"))
        val again = save(state)
        assertEquals(listOf("Item", "Amount", "Tax", "Column1", "Price", "Cost"), attributes(tableXml(again), "tableColumn", "name"))
        assertEquals("4", open(again).show("H7"))
        assertEquals("|Item|Amount|Tax|Column1|Price|Cost||15", open(again).row(1))
    }

    @Test
    fun aTableLosesAColumn() {
        val saved = changed(tableBook(), { deleteCol(0, 3) }) {
            assertEquals("|Item|Amount|Cost||#REF!", it.row(1))
            assertEquals("=SUM(#REF!)", it.raw("F1"))
            assertEquals("=SUM(#REF!)", it.raw("A1", 1))
            assertEquals("=SUM(T[[Amount]:[Cost]])", it.raw("F2"))
            assertEquals("=SUM(T[Amount])", it.raw("F3"))
            assertEquals("5", it.show("F3"))
            assertEquals("#REF!", it.show("D2"))
        }
        val xml = tableXml(saved)
        assertEquals("B1:D4", attributes(xml, "table", "ref").single())
        assertEquals(listOf("Item", "Amount", "Cost"), attributes(xml, "tableColumn", "name"))
        assertFalse("filterColumn" in xml || "sortCondition" in xml || "sortState" in xml)
        assertEquals("T[[#This Row],[Amount]]*#REF!", texts(xml, "calculatedColumnFormula").single())
        // The end of a range of columns: what is left of it stays.
        changed(tableBook(), { deleteCol(0, 2) }) { assertEquals("=SUM(T[[Price]:[Cost]])", it.raw("F2")) }
    }

    @Test
    fun aTableIsMovedAndKeepsItsLastColumn() {
        for (at in 0..1) {
            val saved = changed(tableBook(), { insertCol(0, at) }) {
                assertEquals("||Item|Amount|Price|Cost||15", it.row(1))
                assertEquals("20", it.show("F2"))
            }
            assertEquals("C1:F4", attributes(tableXml(saved), "table", "ref").single())
            }
        val saved = changed(tableBook(), { deleteCol(0, 0) }) { assertEquals("Item|Amount|Price|Cost||15", it.row(1)) }
        assertEquals("A1:D4" to "2", attributes(tableXml(saved), "table", "ref").single() to attributes(tableXml(saved), "filterColumn", "colId").single())
        // Next to it on the right is not in it.
        changed(tableBook(), { insertCol(0, 5) }) { assertEquals("|Item|Amount|Price|Cost|||15", it.row(1)) }
        val state = open(tableBook())
        repeat(3) { assertTrue(state.deleteCol(0, 1)) }
        assertFalse(state.deleteCol(0, 1))
        assertEquals(listOf("Cost"), attributes(tableXml(save(state)), "tableColumn", "name"))
        repeat(3) { state.undo() }
        assertEquals(tableXml(tableBook()), tableXml(save(state)))
    }
}
