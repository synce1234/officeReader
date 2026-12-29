package com.officeviewer

import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.edit.FormulaShifter
import com.officeviewer.internal.formula.FormulaText
import com.officeviewer.internal.xlsx.XlsxEditSession
import com.officeviewer.internal.xlsx.XlsxParser
import com.officeviewer.model.CellKind
import com.officeviewer.model.CellRange
import com.officeviewer.model.Workbook
import com.officeviewer.ui.OfficeEditState
import com.officeviewer.ui.SaveResult
import kotlinx.coroutines.runBlocking
import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertNotEquals
import org.junit.Assert.assertTrue
import org.junit.Rule
import org.junit.Test
import org.junit.rules.TemporaryFolder
import java.io.File
import java.util.zip.ZipEntry
import java.util.zip.ZipFile
import java.util.zip.ZipOutputStream

/** Working out formulas while an XLSX file is edited. A file with all functions is kept in build/formula. */
class FormulaTest {
    @get:Rule
    val tmp = TemporaryFolder()

    private class TestSheet(val name: String, val hidden: Boolean = false, vararg val cells: Pair<String, String>)

    /** Cells are given as XML after `<c r=".."`, such as `><v>1</v>`, or as a number, a text, or a formula with `=` and maybe its value after `|`. */
    private fun book(vararg sheets: TestSheet, names: String = "", calc: String = "", tables: Map<Int, List<String>> = emptyMap(), metadata: String = ""): File {
        val file = tmp.newFile("b${System.nanoTime()}.xlsx")
        ZipOutputStream(file.outputStream()).use { z ->
            fun put(name: String, text: String) {
                z.putNextEntry(ZipEntry(name))
                z.write(text.toByteArray())
                z.closeEntry()
            }
            val ct = "application/vnd.openxmlformats-officedocument.spreadsheetml"
            val rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            val ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
            put(
                "[Content_Types].xml",
                """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="$ct.sheet.main+xml"/>""" +
                    sheets.indices.joinToString("") { """<Override PartName="/xl/worksheets/sheet$it.xml" ContentType="$ct.worksheet+xml"/>""" } +
                    tables.flatMap { (i, l) -> l.indices.map { """<Override PartName="/xl/tables/table${i}_$it.xml" ContentType="$ct.table+xml"/>""" } }.joinToString("") +
                    (if (metadata.isEmpty()) "" else """<Override PartName="/xl/metadata.xml" ContentType="$ct.sheetMetadata+xml"/>""") + "</Types>",
            )
            put("_rels/.rels", """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="$rel/officeDocument" Target="xl/workbook.xml"/></Relationships>""")
            put(
                "xl/_rels/workbook.xml.rels",
                """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">""" +
                    sheets.indices.joinToString("") { """<Relationship Id="s$it" Type="$rel/worksheet" Target="worksheets/sheet$it.xml"/>""" } +
                    (if (metadata.isEmpty()) "" else """<Relationship Id="m" Type="$rel/sheetMetadata" Target="metadata.xml"/>""") + "</Relationships>",
            )
            if (metadata.isNotEmpty()) put("xl/metadata.xml", metadata.replace("<metadata>", "<metadata xmlns=\"$ns\">"))
            put(
                "xl/workbook.xml",
                """<workbook xmlns="$ns" xmlns:r="$rel"><sheets>""" +
                    sheets.withIndex().joinToString("") { (i, s) -> """<sheet name="${esc(s.name)}" sheetId="${i + 1}"${if (s.hidden) " state=\"hidden\"" else ""} r:id="s$i"/>""" } +
                    "</sheets>${if (names.isEmpty()) "" else "<definedNames>$names</definedNames>"}$calc</workbook>",
            )
            for ((i, s) in sheets.withIndex()) {
                val rows = s.cells.groupBy { it.first.trimStart { c -> c.isLetter() }.toInt() }.toSortedMap()
                put(
                    "xl/worksheets/sheet$i.xml",
                    """<worksheet xmlns="$ns" xmlns:r="$rel"><sheetData>""" + rows.entries.joinToString("") { (r, cells) ->
                        """<row r="$r">""" + cells.joinToString("") { (ref, x) -> "<c r=\"$ref\"" + content(x) + "</c>" } + "</row>"
                    } + "</sheetData>" + tables[i]?.let { l -> "<tableParts count=\"${l.size}\">" + l.indices.joinToString("") { "<tablePart r:id=\"t$it\"/>" } + "</tableParts>" }.orEmpty() + "</worksheet>",
                )
                val list = tables[i] ?: continue
                put(
                    "xl/worksheets/_rels/sheet$i.xml.rels",
                    """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">""" +
                        list.indices.joinToString("") { """<Relationship Id="t$it" Type="$rel/table" Target="../tables/table${i}_$it.xml"/>""" } + "</Relationships>",
                )
                list.forEachIndexed { t, x -> put("xl/tables/table${i}_$t.xml", x.replace("<table ", "<table xmlns=\"$ns\" id=\"${i * 10 + t + 1}\" ")) }
            }
        }
        return file
    }

    private fun esc(s: String) = s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace("\"", "&quot;")

    private fun content(x: String): String = when {
        x.startsWith(">") || x.startsWith(" ") -> x
        x.startsWith("=") -> x.substring(1).split('|').let { p -> "><f>${esc(p[0])}</f>" + (p.getOrNull(1)?.let { "<v>$it</v>" } ?: "") }
        x.toDoubleOrNull() != null -> "><v>$x</v>"
        x == "TRUE" || x == "FALSE" -> " t=\"b\"><v>${if (x == "TRUE") 1 else 0}</v>"
        else -> " t=\"inlineStr\"><is><t>${esc(x)}</t></is>"
    }

    private fun open(file: File, streamFrom: Long = Long.MAX_VALUE): OfficeEditState {
        val base = tmp.newFile().also { file.copyTo(it, overwrite = true) }
        val parsed = OpcPackage(file).use { XlsxParser(it, it.mainPart()!!).parseEditable() }
        return OfficeEditState().apply { attach(XlsxEditSession(parsed, base, streamFrom), file, null, file.name, true, tmp.root) }
    }

    private fun at(ref: String): Pair<Int, Int> = FormulaText.part(ref)!!.let { it.row to it.col }
    private fun OfficeEditState.set(ref: String, raw: String, sheet: Int = 0) = at(ref).let { (r, c) -> setCell(sheet, r, c, raw) }
    private fun OfficeEditState.show(ref: String, sheet: Int = 0) = at(ref).let { (r, c) -> (document as Workbook).sheets[sheet].cell(r, c)?.text ?: "" }
    private fun OfficeEditState.raw(ref: String, sheet: Int = 0) = at(ref).let { (r, c) -> rawCell(sheet, r, c) }
    private fun save(s: OfficeEditState, file: File = tmp.newFile()): File = file.also { runBlocking { assertEquals(SaveResult.Saved, s.saveTo(it)) } }
    private fun part(file: File, name: String) = ZipFile(file).use { z -> z.getInputStream(z.getEntry(name)).readBytes().decodeToString() }
    private fun cellXml(file: File, sheet: Int, ref: String) = Regex("""<c (?:cm="\d+" )?r="$ref"[^>]*?(/>|>.*?</c>)""").find(part(file, "xl/worksheets/sheet$sheet.xml"))?.value ?: ""

    // ------------------------------------------------------------------ tables

    private fun table(name: String, ref: String, columns: List<String>, more: String = "", filter: String = "") =
        """<table name="$name" displayName="$name" ref="$ref"$more>$filter<tableColumns count="${columns.size}">""" + columns.withIndex().joinToString("") { (i, c) ->
            if (c.startsWith("<")) c.replace("<tableColumn ", "<tableColumn id=\"${i + 1}\" ") else """<tableColumn id="${i + 1}" name="${esc(c)}"/>"""
        } + "</tableColumns></table>"

    /** The table of the examples in Microsoft's reference, in A1:E8, with a total row. */
    private fun sales(vararg other: Pair<String, String>, second: Array<Pair<String, String>> = emptyArray(), names: String = ""): File {
        val rows = listOf("Joe,North,260,0.1", "Robert,South,660,0.15", "Michelle,East,940,0.15", "Erich,West,410,0.12", "Dafna,North,800,0.15", "Rob,South,900,0.15")
        val head = listOf("Sales Person", "Region", "Sales Amount", "% Commission", "Commission Amount")
        val cells = head.mapIndexed { i, h -> "${'A' + i}1" to h } + rows.flatMapIndexed { r, line ->
            line.split(',').mapIndexed { i, v -> "${'A' + i}${r + 2}" to v } + ("E${r + 2}" to "=DeptSales[[#This Row],[Sales Amount]]*DeptSales[[#This Row],[% Commission]]|0")
        } + listOf("A8" to "Total", "C8" to "=SUBTOTAL(109,DeptSales[Sales Amount])|3970", "E8" to "=SUBTOTAL(109,DeptSales[Commission Amount])|0")
        val columns = listOf(
            """<tableColumn name="Sales Person" totalsRowLabel="Total"/>""", "Region", """<tableColumn name="Sales Amount" totalsRowFunction="sum"/>""", "% Commission",
            """<tableColumn name="Commission Amount" totalsRowFunction="sum"><calculatedColumnFormula>DeptSales[[#This Row],[Sales Amount]]*DeptSales[[#This Row],[% Commission]]</calculatedColumnFormula></tableColumn>""",
        )
        val filter = """<autoFilter ref="A1:E7"/><sortState ref="A2:E7"><sortCondition ref="C2:C7"/></sortState>"""
        return book(
            TestSheet("Bán", false, *cells.toTypedArray(), *other), TestSheet("Khác", false, *second), names = names,
            tables = mapOf(0 to listOf(table("DeptSales", "A1:E8", columns, " totalsRowCount=\"1\"", filter))),
        )
    }

    private fun tableXml(file: File) = part(file, "xl/tables/table0_0.xml")

    @Test
    fun partsOfTables() {
        val state = open(sales())
        val same = listOf(
            "DeptSales" to "A2:E7", "DeptSales[]" to "A2:E7", "DeptSales[#All]" to "A1:E8", "DeptSales[#Data]" to "A2:E7", "DeptSales[#Headers]" to "A1:E1", "DeptSales[#Totals]" to "A8:E8",
            "DeptSales[Sales Amount]" to "C2:C7", "DeptSales[[#All],[Sales Amount]]" to "C1:C8", "DeptSales[[#Headers],[% Commission]]" to "D1", "DeptSales[[#Totals],[Region]]" to "B8",
            "DeptSales[[#All],[Sales Amount]:[% Commission]]" to "C1:D8", "DeptSales[[#Data],[% Commission]:[Commission Amount]]" to "D2:E7", "DeptSales[[Sales Person]:[Region]]" to "A2:B7",
            "DeptSales[ [Sales Person]:[Region] ]" to "A2:B7", "DeptSales[[#Headers], [#Data], [% Commission]]" to "D1:D7", "DeptSales[[#Data],[#Totals],[Region]]" to "B2:B8",
            "deptsales[sales amount]" to "C2:C7", "INDIRECT(\"DeptSales[Region]\")" to "B2:B7", "DeptSales[Region]:DeptSales[% Commission]" to "B2:D7", "INDIRECT(\"DeptSales\")" to "A2:E7",
        )
        for ((part, plain) in same) for (sheet in 0..1) {
            fun place(x: String) = "=MIN(ROW($x))&\"/\"&ROWS($x)&\"/\"&MIN(COLUMN($x))&\"/\"&COLUMNS($x)&\"/\"&COUNTA($x)"
            state.set("K20", place(part), sheet)
            state.set("L20", place(if (sheet == 0) plain else "'Bán'!$plain"), sheet)
            assertEquals(part, state.show("L20", sheet), state.show("K20", sheet))
        }
        // A cell of the formula's own row.
        state.set("G4", "=DeptSales[@[Sales Amount]]")
        state.set("H4", "=SUM(DeptSales[@[Sales Amount]:[% Commission]])")
        state.set("G9", "=DeptSales[@Region]")
        state.set("G8", "=DeptSales[[#This Row],[Region]]")
        state.set("A4", "=DeptSales[@Region]", 1)
        assertEquals(listOf("940", "940.15", "#VALUE!", "#VALUE!", "#VALUE!"), listOf("G4", "H4", "G9", "G8").map { state.show(it) } + state.show("A4", 1))
        state.set("G5", "=INDIRECT(\"DeptSales[Nothing]\")")
        state.set("G6", "=VLOOKUP(\"Erich\",DeptSales,3,FALSE)+SUMIF(DeptSales[Region],\"South\",DeptSales[Sales Amount])")
        assertEquals(listOf("#REF!", "1970"), listOf("G5", "G6").map { state.show(it) })
    }

    @Test
    fun tablesAreWorkedOutAfterAnEdit() {
        val state = open(sales("G1" to "=SUM(DeptSales[Commission Amount])|0", second = arrayOf("A1" to "=MAX(DeptSales[Sales Amount])|0", "A2" to "=T_all|0"), names = "<definedName name=\"T_all\">SUM(DeptSales[[#Data],[Sales Amount]])</definedName>"))
        assertEquals("=DeptSales[@[Sales Amount]]*DeptSales[@[% Commission]]", state.raw("E2"))
        state.set("C2", "2000")
        assertEquals(listOf("200", "5710", "200", "200"), listOf("E2", "C8", "E8", "G1").map { state.show(it) })
        assertEquals(listOf("2000", "5710"), listOf("A1", "A2").map { state.show(it, 1) })
        // Typed in the table without its name.
        state.set("E3", "=[@[sales amount]]*2")
        assertEquals("=DeptSales[@[Sales Amount]]*2", state.raw("E3"))
        assertEquals(listOf("1320", "1520"), listOf("E3", "G1").map { state.show(it) })
        val saved = save(state)
        assertTrue(cellXml(saved, 0, "E3"), "<f>DeptSales[[#This Row],[Sales Amount]]*2</f><v>1320</v>" in cellXml(saved, 0, "E3"))
        // What Excel would call a damaged file is text.
        for (x in listOf("=[@Region]", "=Khongco[Region]", "=DeptSales[Khongco]", "=DeptSales[[#All],[#Data]]")) {
            state.set("J1", x)
            assertEquals(x, state.show("J1"))
            assertFalse(x, "<f>" in cellXml(save(state), 0, "J1"))
        }
        assertEquals(tableXml(sales()), tableXml(saved))
    }

    @Test
    fun columnNamesWithAnyCharacters() {
        val names = listOf("Đơn giá", "Số #1", "a[b]", "It's", "@x", "a,b:c", "2024", "T\nU", "(mở", "nháy\"", " cách ")
        val cells = names.flatMapIndexed { i, _ -> listOf("${'A' + i}1" to "h$i", "${'A' + i}2" to "${i + 1}") }
        val file = book(TestSheet("S", false, *cells.toTypedArray()), tables = mapOf(0 to listOf(table("Bảng_1", "A1:K2", names).replace("T\nU", "T_x000a_U"))))
        val written = listOf("Đơn giá", "Số '#1", "a'[b']", "It''s", "'@x", "a,b:c", "2024", "T\nU", "(mở", "nháy\"", "[ cách ]")
        val state = open(file)
        for ((i, x) in written.withIndex()) {
            state.set("A5", "=Bảng_1[$x]*10")
            assertEquals(x, "${i + 1}0", state.show("A5"))
            assertEquals("=Bảng_1[$x]*10", state.raw("A5"))
            val inner = if (x[0] == '[') x else "[$x]"
            state.set("A6", "=Bảng_1[[#Data],$inner]+1")
            assertEquals(x, "${i + 2}", state.show("A6"))
            val again = open(save(state))
            again.set("${'A' + i}2", "100")
            assertEquals(x, listOf("1000", "101"), listOf(again.show("A5"), again.show("A6")))
        }
    }

    @Test
    fun rowsPutInAndTakenOutOfTables() {
        val file = sales("G1" to "=SUM(DeptSales[Sales Amount])|3970", "G9" to "=COUNTA(DeptSales[[#All],[Region]])|0")
        val state = open(file)
        // A row in the middle gets the column's formula.
        state.insertRow(0, 3)
        assertEquals("=DeptSales[@[Sales Amount]]*DeptSales[@[% Commission]]", state.raw("E4"))
        state.set("C4", "1000")
        state.set("D4", "0.5")
        assertEquals(listOf("500", "4970", "4970"), listOf("E4", "G1", "C9").map { state.show(it) })
        // So does one before the total row, but not one above the table.
        state.insertRow(0, 8)
        state.set("C9", "30")
        assertEquals("5000", state.show("G1"))
        state.insertRow(0, 0)
        assertEquals(listOf("", "5000"), listOf("E1", "G2").map { state.show(it) })
        val saved = save(state)
        val xml = tableXml(saved)
        for (x in listOf("ref=\"A2:E11\"", "<autoFilter ref=\"A2:E10\"", "<sortState ref=\"A3:E10\"", "<sortCondition ref=\"C3:C10\"", "totalsRowCount=\"1\"")) assertTrue("$x in $xml", x in xml)
        val again = open(saved)
        again.set("C3", "1260")
        assertEquals("6000", again.show("G2"))
        // The last row with data.
        again.deleteRow(0, 9)
        assertEquals("5970", again.show("G2"))
        // The total row may go.
        assertTrue(again.deleteRow(0, 9))
        assertEquals("5970", again.show("G2"))
        again.set("J1", "=DeptSales[[#Totals],[Region]]")
        assertEquals("#REF!", again.show("J1"))
        tableXml(save(again)).let { assertTrue(it, "ref=\"A2:E9\"" in it && "<autoFilter ref=\"A2:E9\"" in it && "totalsRowCount" !in it) }
        // The header and the last of the others may not.
        assertFalse(again.deleteRow(0, 1))
        repeat(6) { assertTrue(again.deleteRow(0, 2)) }
        assertFalse(again.deleteRow(0, 2))
        // All undone, all is as it was.
        while (state.canUndo) state.undo()
        assertEquals(tableXml(file), tableXml(save(state)))
        assertEquals("3970", state.show("G1"))
        while (state.canRedo) state.redo()
        assertEquals(xml, tableXml(save(state)))
    }

    @Test
    fun headersNameColumns() {
        val file = sales("G1" to "=SUM(DeptSales[Sales Amount])|3970", second = arrayOf("A1" to "=T_all|0", "A2" to "=SUM(DeptSales[[#All],[Sales Amount]:[% Commission]])|0"), names = "<definedName name=\"T_all\">SUM(DeptSales[Sales Amount])</definedName>")
        val state = open(file)
        state.set("C1", "Tiền [đ]")
        assertEquals("=SUM(DeptSales[Tiền '[đ']])", state.raw("G1"))
        assertEquals("=DeptSales[@[Tiền '[đ']]]*DeptSales[@[% Commission]]", state.raw("E2"))
        assertEquals("=SUM(DeptSales[[#All],[Tiền '[đ']]:[% Commission]])", state.raw("A2", 1))
        state.set("C2", "1260")
        assertEquals(listOf("4970", "126", "4970"), listOf("G1", "E2", "C8").map { state.show(it) })
        assertEquals("4970", state.show("A1", 1))
        // A number is text there, no two are the same, and none is blank.
        state.set("D1", "2024")
        state.set("B1", "tiền [đ]")
        state.set("A1", "")
        assertEquals(listOf("Column1", "tiền [đ]2", "2024"), listOf("A1", "B1", "D1").map { state.show(it) })
        val saved = save(state)
        assertTrue(cellXml(saved, 0, "D1"), "<v>" !in cellXml(saved, 0, "D1") || "t=\"s" in cellXml(saved, 0, "D1"))
        val xml = tableXml(saved)
        assertEquals(listOf("Column1", "tiền [đ]2", "Tiền [đ]", "2024", "Commission Amount"), Regex("<tableColumn [^>]*?name=\"([^\"]*)\"").findAll(xml).map { it.groupValues[1] }.toList())
        assertTrue(xml, "<calculatedColumnFormula>DeptSales[[#This Row],[Tiền '[đ']]]*DeptSales[[#This Row],[2024]]</calculatedColumnFormula>" in xml)
        assertTrue("SUM(DeptSales[Tiền '[đ']])</definedName>" in part(saved, "xl/workbook.xml"))
        assertTrue(cellXml(saved, 0, "E3"), "DeptSales[[#This Row],[Tiền '[đ']]]*DeptSales[[#This Row],[2024]]" in cellXml(saved, 0, "E3"))
        val again = open(saved)
        again.set("C3", "1660")
        assertEquals(listOf("5970", "249"), listOf("G1", "E3").map { again.show(it) })
        while (state.canUndo) state.undo()
        assertEquals("=SUM(DeptSales[Sales Amount])", state.raw("G1"))
        assertEquals(tableXml(file), tableXml(save(state)))
    }

    @Test
    fun totalRowsSayWhatTheirCellsHave() {
        val state = open(sales())
        state.set("A8", "Tổng")
        state.set("C8", "=MAX([Sales Amount])")
        state.set("E8", "")
        assertEquals("940", state.show("C8"))
        val xml = tableXml(save(state))
        assertTrue(xml, "totalsRowLabel=\"Tổng\"" in xml && "totalsRowFunction=\"custom\"" in xml && "<totalsRowFormula>MAX(DeptSales[Sales Amount])</totalsRowFormula>" in xml && "\"sum\"" !in xml)
    }

    @Test
    fun tablesStayRightThroughManyChanges() {
        val random = java.util.Random(7)
        repeat(15) {
            var state = open(sales("G1" to "=SUM(DeptSales[Sales Amount])|3970", "G2" to "=ROWS(DeptSales)|6", "H1" to "x"))
            repeat(25) { step ->
                val sheet = (state.document as Workbook).sheets[0]
                fun find(text: String) = (0 until sheet.rowCount).first { r -> sheet.cell(r, 0)?.text == text }
                val head = find("Sales Person")
                val total = find("Total")
                val at = head + random.nextInt(total - head + 1)
                when (random.nextInt(4)) {
                    0 -> state.insertRow(0, at)
                    1 -> if (at in head + 1 until total) assertEquals(total - head > 2, state.deleteRow(0, at))
                    2 -> if (at in head + 1 until total) state.setCell(0, at, 2, "${random.nextInt(100)}")
                    else -> if (random.nextInt(3) == 0) state.undo() else if (random.nextInt(4) == 0) state = open(save(state))
                }
                if (step == 0) return@repeat
                val now = (state.document as Workbook).sheets[0]
                fun row(text: String) = (0 until now.rowCount).first { r -> now.cell(r, 0)?.text == text }
                val rows = row("Sales Person") + 1 until row("Total")
                // The other formulas may have gone with their rows.
                state.set("J1", "=SUM(DeptSales[Sales Amount])&\"/\"&ROWS(DeptSales)")
                assertEquals("${rows.sumOf { now.cell(it, 2)?.text?.toDoubleOrNull() ?: 0.0 }.toInt()}/${rows.count()}", state.show("J1"))
                assertEquals("${rows.sumOf { now.cell(it, 2)?.text?.toDoubleOrNull() ?: 0.0 }.toInt()}", state.show("C${rows.last + 2}"))
            }
        }
    }

    // ------------------------------------------------------------------ functions

    private val data = arrayOf(
        "A1" to "Táo", "B1" to "10", "C1" to "1.5", "D1" to "45292", // 1 January 2024
        "A2" to "Cam", "B2" to "20", "C2" to "2.5", "D2" to "45322", // 31 January 2024
        "A3" to "Táo đỏ", "B3" to "30", "C3" to "3.5", "D3" to "45351", // 29 February 2024
        "A4" to "Bưởi", "B4" to "40", "C4" to "4.5", "D4" to "45657", // 31 December 2024
        "A5" to "táo", "B5" to "50", "C5" to "5.5",
        "E1" to "TRUE", "E2" to "12", "E3" to "FALSE",
        "F1" to " t=\"e\"><v>#N/A</v>",
        "G1" to "50", "G2" to "40", "G3" to "30",
    )

    /** Formulas and what Excel shows for them. */
    private val expected = listOf(
        // Operators
        "1+2*3^2" to "19", "-2^2" to "4", "50%*8" to "4", "\"a\"&1/3" to "a0.333333333333333", "0.1+0.2=0.3" to "TRUE", "\"A\"=\"a\"" to "TRUE",
        "1/0" to "#DIV/0!", "\"a\"+1" to "#VALUE!", "\"3\"+1" to "4", "TRUE+1" to "2", "F1+1" to "#N/A", "(-1)^0.5" to "#NUM!", "2<\"a\"" to "TRUE", "1=1=TRUE" to "TRUE",
        "0.3-0.2-0.1" to "0", "Z99" to "0", "Z99=\"\"" to "TRUE", "SUM({1,2;3,4})" to "10",
        // Numbers
        "ROUND(2.345,2)" to "2.35", "ROUND(-2.5,0)" to "-3", "ROUND(1234,-2)" to "1200", "ROUNDUP(2.001,1)" to "2.1", "ROUNDUP(-2.1,0)" to "-3", "ROUNDDOWN(2.99,1)" to "2.9",
        "ROUNDDOWN(-2.9,0)" to "-2", "TRUNC(8.9)" to "8", "INT(-8.9)" to "-9", "MOD(-3,2)" to "1", "MOD(3,-2)" to "-1", "MOD(1,0)" to "#DIV/0!", "ABS(-4)" to "4", "SQRT(-1)" to "#NUM!",
        "SQRT(16)" to "4", "POWER(2,10)" to "1024", "CEILING(2.1,0.5)" to "2.5", "FLOOR(2.9,0.5)" to "2.5", "MROUND(10,3)" to "9", "EVEN(3)" to "4", "ODD(2)" to "3",
        "FACT(5)" to "120", "SIGN(-3)" to "-1", "QUOTIENT(7,2)" to "3", "LOG(8,2)" to "3", "LOG10(1000)" to "3", "LN(1)" to "0", "EXP(0)" to "1",
        "ROUND(SIN(PI()/2),6)" to "1", "ROUND(DEGREES(PI()),6)" to "180",
        // Totals
        "SUM(B1:B5)" to "150", "SUM(B:B)" to "150", "SUM(1:1)" to "#N/A", "SUM(E1:E3)" to "12", "SUM(TRUE,\"2\",3)" to "6", "AVERAGE(B1:B5)" to "30", "AVERAGE(Z1:Z9)" to "#DIV/0!",
        "MIN(B1:C5)" to "1.5", "MAX(B1:C5)" to "50", "COUNT(A1:E5)" to "15", "COUNTA(A1:E5)" to "22", "COUNTBLANK(A1:E5)" to "3", "PRODUCT(C1:C2)" to "3.75", "MEDIAN(B1:B4)" to "25",
        "LARGE(B1:B5,2)" to "40", "SMALL(B1:B5,9)" to "#NUM!", "RANK(20,B1:B5)" to "4", "RANK(20,B1:B5,1)" to "2", "STDEV(B1:B5)" to "15.8113883", "VARP(B1:B5)" to "200",
        "SUBTOTAL(9,B1:B5)" to "150", "SUBTOTAL(103,A1:A5)" to "5", "SUMSQ(3,4)" to "25",
        "SUMPRODUCT(B1:B3,C1:C3)" to "170", "SUMPRODUCT((A1:A5=\"táo\")*(B1:B5>5)*C1:C5)" to "7", "SUMPRODUCT(--(MONTH(D1:D4)=1))" to "2",
        // Conditions
        "SUMIF(A1:A5,\"táo\",B1:B5)" to "60", "SUMIF(A1:A5,\"Táo*\",B1)" to "90", "SUMIF(B1:B5,\">=30\")" to "120", "SUMIFS(B1:B5,A1:A5,\"táo*\",C1:C5,\">2\")" to "80",
        "COUNTIF(A:A,\"*o*\")" to "3", "COUNTIF(B1:B5,\"<>10\")" to "4", "COUNTIF(B1:B5,20)" to "1", "COUNTIFS(B1:B5,\">10\",B1:B5,\"<50\")" to "3", "COUNTIF(A1:A9,\"\")" to "4",
        "AVERAGEIF(A1:A5,\"Táo\",B1:B5)" to "30", "AVERAGEIFS(B1:B5,A1:A5,\"x\")" to "#DIV/0!", "MAXIFS(B1:B5,A1:A5,\"táo\")" to "50", "MINIFS(B1:B5,A1:A5,\"táo*\")" to "10",
        // Lookups
        "VLOOKUP(\"cam\",A1:C5,3,FALSE)" to "2.5", "VLOOKUP(\"xoài\",A1:C5,2,0)" to "#N/A", "VLOOKUP(\"Bư*\",A1:C5,2,0)" to "40", "VLOOKUP(35,B1:C5,2)" to "3.5", "VLOOKUP(5,B1:C5,2)" to "#N/A",
        "VLOOKUP(\"cam\",A1:C5,4,0)" to "#REF!", "HLOOKUP(10,B1:C5,3,FALSE)" to "30", "MATCH(30,B1:B5,0)" to "3", "MATCH(35,B1:B5)" to "3", "MATCH(35,G1:G3,-1)" to "2",
        "INDEX(A1:C5,2,3)" to "2.5", "INDEX(A1:A5,9)" to "#REF!", "SUM(INDEX(A1:C5,0,2))" to "150", "INDEX(B1:B5,MATCH(\"Cam\",A1:A5,0))" to "20",
        "LOOKUP(25,B1:B5,C1:C5)" to "2.5", "LOOKUP(2,1/(A1:A5=\"táo\"),B1:B5)" to "50", "XLOOKUP(\"Cam\",A1:A5,C1:C5)" to "2.5", "XLOOKUP(\"x\",A1:A5,C1:C5,\"không có\")" to "không có",
        "XLOOKUP(35,B1:B5,C1:C5,,-1)" to "3.5", "XLOOKUP(\"táo\",A1:A5,B1:B5,,0,-1)" to "50", "CHOOSE(2,\"a\",\"b\")" to "b", "ROWS(A1:C5)" to "5", "COLUMNS(A1:C5)" to "3", "COLUMN(C1)" to "3", "ROW(A7)" to "7",
        "SUMPRODUCT(ROW(A2:A4))" to "9", "SUMPRODUCT(COLUMN(B1:D1)*1)" to "9",
        // References found while working out; compared with Apache POI, which differs for heights below zero and arrays
        "OFFSET(A1,1,1)" to "20", "OFFSET(A1,1.9,1)" to "20", "SUM(OFFSET(B1,0,0,3,1))" to "60", "SUM(OFFSET(B1:B2,1,1))" to "6", "SUM(OFFSET(B5,0,0,-3,1))" to "120", "SUM(OFFSET(B5,0,1,-2,-2))" to "100",
        "SUM(OFFSET(B1,,,2))" to "30", "OFFSET(A1,-1,0)" to "#REF!", "OFFSET(B1,0,0,0,1)" to "#REF!", "OFFSET(5,1,1)" to "#VALUE!", "OFFSET(A1,\"x\",0)" to "#VALUE!", "OFFSET(A1,F1,0)" to "#N/A",
        "ROWS(OFFSET(A1:C5,2,0))" to "5", "SUM(OFFSET(OFFSET(B1,1,0),1,0,2,1))" to "70", "SUM(OFFSET(B1,0,0,COUNT(B1:B9),1))" to "150", "VLOOKUP(\"cam\",OFFSET(A1,0,0,5,3),3,FALSE)" to "2.5",
        "SUMIF(OFFSET(A1,0,0,5,1),\"táo\",B1)" to "60", "SUMIF(A1:A5,\"táo\",OFFSET(A1,0,1))" to "60", "MATCH(30,OFFSET(B1,0,0,5,1),0)" to "3", "INDEX(OFFSET(A1,0,0,5,3),2,2)" to "20",
        "INDIRECT(\"B2\")" to "20", "INDIRECT(\"\$B\$\"&2+1)" to "30", "SUM(INDIRECT(\"B1:B3\"))" to "60", "SUM(INDIRECT(\"b:b\"))" to "150", "SUM(INDIRECT(\"2:2\"))" to "45400.5", "INDIRECT(\"'Dữ liệu'!C1\")" to "1.5",
        "INDIRECT(\"Khongco!A1\")" to "#REF!", "INDIRECT(\"\")" to "#REF!", "INDIRECT(\"A1+1\")" to "#REF!", "INDIRECT(\"5\")" to "#REF!", "INDIRECT(\"XFE1\")" to "#REF!", "INDIRECT(\"khongten\")" to "#REF!", "INDIRECT(F1)" to "#N/A",
        "IFERROR(INDIRECT(\"#REF!\"),\"lỗi\")" to "lỗi", "VLOOKUP(\"cam\",INDIRECT(\"A1:C5\"),2,0)" to "20", "COUNTIF(INDIRECT(\"A1:A5\"),\"táo*\")" to "3", "SUMPRODUCT(INDIRECT(\"B1:B3\")*INDIRECT(\"C1:C3\"))" to "170",
        "INDIRECT(\"R2C2\",FALSE)" to "20", "INDIRECT(\"r2c2\",0)" to "20", "SUM(INDIRECT(\"R1C2:R3C2\",FALSE))" to "60", "SUM(INDIRECT(\"C2\",FALSE))" to "150", "INDIRECT(\"RC[-1000]\",FALSE)" to "#REF!",
        "INDIRECT(\"'Dữ liệu'!R3C\"&3,FALSE)" to "3.5", "INDIRECT(\"B2\",FALSE)" to "#REF!", "INDIRECT(\"R2C2\")" to "#REF!", "INDIRECT(\"R1C1:R2\",FALSE)" to "#REF!", "ROW(INDIRECT(\"R[3]C\",FALSE))-ROW()" to "3",
        "SUMPRODUCT(ROW(INDIRECT(\"1:\"&4)))" to "10", "SUM(B1:OFFSET(B1,2,0))" to "60", "SUM(B2:INDEX(B:B,4))" to "90", "SUM(INDEX(B:B,2):INDEX(C:C,3))" to "56", "SUM(INDIRECT(\"B4\"):B5)" to "90", "SUM(OFFSET(B1,1,0):C3)" to "56",
        // Logic
        "IF(B1>5,\"có\",\"không\")" to "có", "IF(B1>50,1)" to "FALSE", "IF(FALSE,1/0,2)" to "2", "IF(\"x\",1,2)" to "#VALUE!", "IFERROR(1/0,\"lỗi\")" to "lỗi", "IFNA(F1,0)" to "0", "IFNA(1/0,0)" to "#DIV/0!",
        "IFS(B1>50,\"a\",B1>5,\"b\")" to "b", "IFS(FALSE,1)" to "#N/A", "SWITCH(2,1,\"a\",2,\"b\",\"c\")" to "b", "SWITCH(9,1,\"a\",\"c\")" to "c", "AND(B1>5,C1>5)" to "FALSE", "OR(B1>5,C1>5)" to "TRUE",
        "XOR(TRUE,TRUE)" to "FALSE", "NOT(0)" to "TRUE", "ISERROR(F1)" to "TRUE", "ISERR(F1)" to "FALSE", "ISNA(F1)" to "TRUE", "ISBLANK(Z1)" to "TRUE", "ISNUMBER(A1)" to "FALSE", "ISTEXT(A1)" to "TRUE",
        // Text
        "LEN(A3)" to "6", "LEFT(A3,3)" to "Táo", "RIGHT(A3,2)" to "đỏ", "MID(A3,2,2)" to "áo", "UPPER(A3)" to "TÁO ĐỎ", "PROPER(\"nguyễn văn a\")" to "Nguyễn Văn A", "TRIM(\"  a   b \")" to "a b",
        "SUBSTITUTE(\"a-b-c\",\"-\",\"+\")" to "a+b+c", "SUBSTITUTE(\"a-b-c\",\"-\",\"+\",2)" to "a-b+c", "REPLACE(\"abcdef\",2,3,\"X\")" to "aXef", "REPT(\"ab\",3)" to "ababab",
        "FIND(\"o\",A3)" to "3", "FIND(\"O\",A3)" to "#VALUE!", "SEARCH(\"O\",A3)" to "3", "SEARCH(\"đ?\",A3)" to "5", "EXACT(\"a\",\"A\")" to "FALSE", "CONCATENATE(A1,\"-\",B1)" to "Táo-10",
        "CONCAT(A1:B2)" to "Táo10Cam20", "TEXTJOIN(\", \",TRUE,A1:A2,\"\",\"x\")" to "Táo, Cam, x", "VALUE(\"12.5\")" to "12.5", "VALUE(\"x\")" to "#VALUE!", "CODE(\"A\")" to "65", "CHAR(66)" to "B",
        "TEXT(1234.5,\"#,##0.00\")" to "1,234.50", "TEXT(0.256,\"0.0%\")" to "25.6%", "TEXT(D1,\"dd/mm/yyyy\")" to "01/01/2024", "TEXT(\"abc\",\"0\")" to "abc",
        // Dates
        "DATE(2024,2,29)" to "45351", "DATE(2024,13,1)" to "45658", "DATE(2024,3,0)" to "45351", "DATE(1900,1,1)" to "1", "DATE(1900,3,1)" to "61", "YEAR(D3)" to "2024", "MONTH(D3)" to "2", "DAY(D3)" to "29",
        "DAY(60)" to "29", "WEEKDAY(D1)" to "2", "WEEKDAY(D1,2)" to "1", "EDATE(D2,1)" to "45351", "EOMONTH(D1,1)" to "45351", "DAYS(D2,D1)" to "30", "DATEDIF(D1,D4,\"M\")" to "11", "DATEDIF(D2,D3,\"MD\")" to "29",
        "HOUR(0.75)" to "18", "MINUTE(0.51)" to "14", "SECOND(TIME(1,2,3))" to "3", "NETWORKDAYS(D1,D2)" to "23", "WORKDAY(D1,5)" to "45299", "YEAR(-1)" to "#NUM!",
        // Money
        "ROUND(PMT(0.01,12,1000),4)" to "-88.8488", "ROUND(FV(0.01,12,-100),2)" to "1268.25", "ROUND(PV(0.01,12,-100),2)" to "1125.51", "PMT(0,10,1000)" to "-100",
        // Not known
        "KHONGCO(1)" to "#NAME?", "tenla+1" to "#NAME?", "Sheet9!A1" to "#REF!", "#REF!+1" to "#REF!", "NA()" to "#N/A",
    )

    @Test
    fun functionsGiveWhatExcelDoes() {
        val state = open(book(TestSheet("Dữ liệu", false, *data)))
        val wrong = ArrayList<String>()
        expected.forEachIndexed { i, (formula, text) ->
            state.setCell(0, i, 30, "=$formula")
            // Row 1 as a whole has the error in F1, and this column.
            val shown = (state.document as Workbook).sheets[0].cell(i, 30)?.text
            if (shown != text) wrong.add("$formula: $shown, not $text")
        }
        assertEquals("", wrong.joinToString("\n"))
        val out = File("build/formula").apply { mkdirs() }
        save(state, File(out, "functions.xlsx"))
    }

    private val money = arrayOf(
        "A1" to "-70000", "B1" to "-120000", "C1" to "-10000", "D1" to "39448", "E1" to "8000", "F1" to "-100", "G1" to "-100",
        "A2" to "12000", "B2" to "39000", "C2" to "2750", "D2" to "39508", "E2" to "9200", "F2" to "230", "G2" to "chữ",
        "A3" to "15000", "B3" to "30000", "C3" to "4250", "D3" to "39751", "E3" to "10000", "F3" to "-132", "G3" to "60",
        "A4" to "18000", "B4" to "21000", "C4" to "3250", "D4" to "39859", "E4" to "12000", "G5" to "70",
        "A5" to "21000", "B5" to "37000", "C5" to "2750", "D5" to "39904", "E5" to "14500",
        "A6" to "26000", "B6" to "46000",
    )

    private val moneyExpected = listOf(
        // The examples in Microsoft's reference
        "ROUND(IRR(A1:A5),3)" to "-0.021", "ROUND(IRR(A1:A6),3)" to "0.087", "ROUND(IRR(A1:A3,-10%),3)" to "-0.444", "ROUND(NPV(IRR(A1:A6),A1:A6),6)" to "0",
        "ROUND(XIRR(C1:C5,D1:D5,0.1),8)" to "0.37336253", "ROUND(XNPV(0.09,C1:C5,D1:D5),2)" to "2086.65",
        "ROUND(MIRR(B1:B6,0.1,0.12),2)" to "0.13", "ROUND(MIRR(B1:B4,0.1,0.12),2)" to "-0.05", "ROUND(MIRR(B1:B6,0.1,14%),2)" to "0.13",
        "ROUND(NPV(0.1,-10000,3000,4200,6800),2)" to "1188.44", "ROUND(NPV(0.08,E1:E5)-40000,2)" to "1922.06", "ROUND(NPV(0.08,E1:E5,-9000)-40000,2)" to "-3749.47",
        "ROUND(RATE(4*12,-200,8000),2)" to "0.01", "ROUND(RATE(4*12,-200,8000)*12,4)" to "0.0924",
        "ROUND(NPER(0.12/12,-100,-1000,10000,1),7)" to "59.6738657", "ROUND(NPER(0.12/12,-100,-1000,10000),7)" to "60.0821229", "ROUND(NPER(0.12/12,-100,-1000),8)" to "-9.57859404",
        "ROUND(IPMT(0.1/12,1,3*12,8000),2)" to "-66.67", "ROUND(IPMT(0.1,3,3,8000),2)" to "-292.45", "ROUND(PPMT(0.1/12,1,2*12,2000),2)" to "-75.62", "ROUND(PPMT(0.08,10,10,200000),2)" to "-27598.05",
        "ROUND(CUMIPMT(0.09/12,30*12,125000,13,24,0),5)" to "-11135.23213", "ROUND(CUMIPMT(0.09/12,30*12,125000,1,1,0),1)" to "-937.5",
        "ROUND(CUMPRINC(0.09/12,30*12,125000,13,24,0),7)" to "-934.1071234", "ROUND(CUMPRINC(0.09/12,30*12,125000,1,1,0),8)" to "-68.27827118",
        "SLN(30000,7500,10)" to "2250", "ROUND(SYD(30000,7500,10,1),2)" to "4090.91", "ROUND(SYD(30000,7500,10,10),2)" to "409.09",
        "ROUND(DB(1000000,100000,6,1,7),2)" to "186083.33", "ROUND(DB(1000000,100000,6,2,7),2)" to "259639.42", "ROUND(DB(1000000,100000,6,3,7),2)" to "176814.44", "ROUND(DB(1000000,100000,6,4,7),2)" to "120410.64",
        "ROUND(DB(1000000,100000,6,5,7),2)" to "81999.64", "ROUND(DB(1000000,100000,6,6,7),2)" to "55841.76", "ROUND(DB(1000000,100000,6,7,7),2)" to "15845.1",
        "ROUND(DDB(2400,300,10*365,1),2)" to "1.32", "ROUND(DDB(2400,300,10*12,1,2),2)" to "40", "ROUND(DDB(2400,300,10,1,2),2)" to "480", "ROUND(DDB(2400,300,10,2,1.5),2)" to "306", "ROUND(DDB(2400,300,10,10),2)" to "22.12",
        "ROUND(EFFECT(0.0525,4),7)" to "0.0535427", "ROUND(NOMINAL(0.053543,4),8)" to "0.05250032",
        // The guess chooses between two rates; no rate; both signs are needed
        "ROUND(IRR(F1:F3),6)" to "0.1", "ROUND(IRR(F1:F3,0.3),6)" to "0.2", "IRR({10,-30,25})" to "#NUM!", "IRR(E1:E5)" to "#NUM!", "IRR(A1:A6,-1)" to "#NUM!", "ROUND(IRR({-1,3,10}),4)" to "4", "ROUND(IRR({-100,1}),6)" to "-0.99",
        "XIRR(E1:E5,D1:D5)" to "#NUM!", "XIRR(C1:C5,D1:D4)" to "#NUM!", "XNPV(0.1,C1:C2,D4:D5)-XNPV(0.1,C1:C2,D4:D5)" to "0", "XNPV(0.1,C1:C2,{39859,39448})" to "#NUM!", "XNPV(0.1,G1:G2,D1:D2)" to "#VALUE!", "MIRR(E1:E5,0.1,0.1)" to "#DIV/0!",
        // Text and blank cells in a range are passed over, as if the flows were next to each other
        "ROUND(IRR(G1:G5)-IRR({-100,60,70}),9)" to "0", "ROUND(NPV(0.1,G1:G5)-NPV(0.1,-100,60,70),9)" to "0", "NPV(-1,1)" to "#DIV/0!", "NPV(0.1,\"x\")" to "#VALUE!",
        // Arguments left out, a rate of zero, payments as periods begin
        "RATE(10,-100,1000)" to "0", "ROUND(RATE(10,-100,900,,1),6)" to "0.024227", "RATE(0,-100,1000)" to "#NUM!", "RATE(10,100,1000)" to "#NUM!", "NPER(0,-100,1000)" to "10", "NPER(0.01,-5,1000)" to "#NUM!", "NPER(0,0,1000)" to "#NUM!",
        "IPMT(0,1,10,1000)" to "0", "PPMT(0,1,10,1000)" to "-100", "IPMT(0.1,4,3,8000)" to "#NUM!", "IPMT(0.1,0,3,8000)" to "#NUM!", "IPMT(0.1,1,3,8000,0,1)" to "0", "ROUND(IPMT(0.1,2,3,8000,500,1),4)" to "-493.8204",
        "ROUND(IPMT(0.1,2,3,8000,500)+PPMT(0.1,2,3,8000,500)-PMT(0.1,3,8000,500),9)" to "0", "ROUND(CUMPRINC(0.1,3,8000,1,3,0),6)" to "-8000", "ROUND(CUMPRINC(0.1,3,8000,1,3,1),6)" to "-8000", "CUMIPMT(0.1,3,8000,1,4,0)" to "#NUM!", "CUMIPMT(0.1,3,8000,1,3,2)" to "#NUM!",
        "SLN(1,0,0)" to "#DIV/0!", "SYD(30000,7500,10,11)" to "#NUM!", "DB(1000,100,5,6)" to "#NUM!", "DDB(2400,300,10,11)" to "#NUM!", "DDB(2400,2000,3,1)" to "400", "DDB(2400,2000,3,2)" to "0", "DDB(2400,0,1,1)" to "2400",
        "EFFECT(0,4)" to "#NUM!", "ROUND(EFFECT(0.0525,4.9),7)" to "0.0535427", "NOMINAL(0.05,0)" to "#NUM!",
    )

    @Test
    fun functionsOfMoney() {
        val state = open(book(TestSheet("S", false, *money)))
        val wrong = moneyExpected.mapIndexedNotNull { i, (formula, text) ->
            state.setCell(0, i, 30, "=$formula")
            val shown = (state.document as Workbook).sheets[0].cell(i, 30)?.text
            if (shown == text) null else "$formula: $shown, not $text"
        }
        assertEquals("", wrong.joinToString("\n"))
        save(state, File(File("build/formula").apply { mkdirs() }, "money.xlsx"))
        // Worked out again after a change.
        state.set("H1", "=IRR(F1:F2)")
        assertEquals("1.3", state.show("H1"))
        state.set("F2", "150")
        assertEquals("0.5", state.show("H1"))
    }

    /** Dates counted in ways of their own, and what goes by them. Values are of Microsoft's reference and of the tests of Apache POI, LibreOffice and excelize. */
    private val countedExpected = listOf(
        // Microsoft's examples
        "DAYS360(DATE(2011,1,30),DATE(2011,2,1))" to "1", "DAYS360(DATE(2011,1,1),DATE(2011,12,31))" to "360", "DAYS360(DATE(2011,1,1),DATE(2011,2,1))" to "30",
        "ROUND(YEARFRAC(DATE(2012,1,1),DATE(2012,7,30)),8)" to "0.58055556", "ROUND(YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),1),8)" to "0.57650273", "ROUND(YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),3),8)" to "0.57808219",
        "ROUND(PRICE(DATE(2008,2,15),DATE(2017,11,15),5.75%,6.5%,100,2,0),5)" to "94.63436",
        "ROUND(VDB(2400,300,10*365,0,1),2)" to "1.32", "ROUND(VDB(2400,300,10*12,0,1),2)" to "40", "VDB(2400,300,10,0,1)" to "480",
        "ROUND(VDB(2400,300,10*12,6,18),2)" to "396.31", "ROUND(VDB(2400,300,10*12,6,18,1.5),2)" to "311.81", "VDB(2400,300,10,0,0.875,1.5)" to "315",
        // Apache POI
        "DAYS360(DATE(2008,8,11),DATE(2010,3,3))" to "562", "DAYS360(DATE(2010,3,3),DATE(2008,8,11))" to "-562", "DAYS360(DATE(1993,2,28),DATE(1993,3,1))" to "1", "DAYS360(DATE(1996,2,29),DATE(1996,3,1))" to "1",
        "DAYS360(DATE(1993,2,28),DATE(1993,2,28))" to "-2", "DAYS360(DATE(1993,2,28),DATE(1993,3,1),TRUE)" to "3", "DAYS360(DATE(1996,2,29),DATE(1996,3,1),TRUE)" to "2",
        "DAYS360(0,31)" to "31", "DAYS360(0,31,TRUE)" to "30", "DAYS360(28,59)" to "30", "DAYS360(59,61)" to "3", "DAYS360(60,60)" to "-1", "DAYS360(60,426)" to "361", "DAYS360(31,0)" to "-30",
        "ROUND(YEARFRAC(DATE(1999,1,1),DATE(1999,4,5),1),9)" to "0.257534247", "ROUND(YEARFRAC(DATE(2000,2,5),DATE(2000,6,1),0),9)" to "0.322222222",
        // excelize
        "DAYS360(DATE(1999,1,31),DATE(1999,2,28))" to "28", "DAYS360(DATE(1999,12,12),DATE(1999,8,31))" to "-101", "DAYS360(DATE(1999,1,31),DATE(1999,3,31),TRUE)" to "60", "DAYS360(DATE(1999,1,31),DATE(2000,3,31),FALSE)" to "420",
        "ROUND(YEARFRAC(42005,42094,1),9)" to "0.243835616", "ROUND(YEARFRAC(42005,42094,2),9)" to "0.247222222", "ROUND(YEARFRAC(42094,42005,4),9)" to "0.247222222", "YEARFRAC(42094,42005)" to "0.25", "YEARFRAC(42005,42005)" to "0",
        "ROUND(YEARFRAC(DATE(2000,2,29),DATE(2008,2,29),1),9)" to "7.998175182", "ROUND(YEARFRAC(DATE(2000,2,29),DATE(2001,1,29),1),9)" to "0.915300546", "ROUND(YEARFRAC(DATE(2000,1,31),DATE(2000,3,29),4),9)" to "0.163888889",
        "ROUND(PRICE(DATE(2012,4,1),DATE(2020,2,1),12%,10%,100,2),6)" to "110.655105", "ROUND(PRICE(DATE(2012,4,1),DATE(2020,3,31),12%,10%,100,2),6)" to "110.834484", "ROUND(PRICE(DATE(2010,1,1),DATE(2010,6,30),0.5,1,1,1,4),9)" to "8.924190888",
        "VDB(10000,1000,5,1,3)" to "3840", "VDB(10000,1000,5,3,5)" to "1160", "VDB(10000,1000,5,3,5,0.2,FALSE)" to "3600", "ROUND(VDB(10000,1000,5,3,5,0.2,TRUE),6)" to "693.633024",
        "ROUND(VDB(24000,3000,100,50,100,1),4)" to "10377.2944", "ROUND(VDB(24000,3000,100,50,100,2),6)" to "5740.072322",
        // LibreOffice: each way of counting, one payment a year, no interest or yield
        "ROUND(PRICE(DATE(1999,2,15),DATE(2007,11,15),5.75%,6.5%,100,2,0),7)" to "95.0428744", "ROUND(PRICE(DATE(1999,2,15),DATE(2007,11,15),5.75%,6.5%,100,2,1),7)" to "95.0446242",
        "ROUND(PRICE(DATE(1999,2,15),DATE(2007,11,15),5.75%,6.5%,100,2,2),7)" to "95.0280745", "ROUND(PRICE(DATE(1999,2,15),DATE(2007,11,15),5.75%,6.5%,100,2,3),7)" to "95.0691102",
        "ROUND(PRICE(DATE(1999,2,15),DATE(2007,11,15),5.75%,6.5%,100,2,4),7)" to "95.0428744", "ROUND(PRICE(DATE(1999,2,15),DATE(2007,11,15),5.75%,6.5%,100,1),9)" to "95.07803462",
        "PRICE(DATE(1999,2,15),DATE(2007,11,15),5.75%,0,100,2,0)" to "150.3125", "ROUND(PRICE(DATE(1999,2,15),DATE(2007,11,15),0,6.5%,100,2,0),7)" to "57.1378565",
        "ROUND(VDB(35000,7500,36,10,20,2),6)" to "8603.802454", "ROUND(VDB(10000,5000,5*12,18,24,1,1),6)" to "708.833929", "ROUND(VDB(100000,20000,10,7,8),6)" to "971.52", "ROUND(VDB(100000,20000,10,4,5,1),6)" to "7557.142857", "ROUND(VDB(100000,20000,10,4,5,1,1),6)" to "6561",
        // With one payment left Microsoft has a formula of its own, 102.21875/(1+16/90*0.020625)-2.21875*74/90 here; LibreOffice keeps to the other
        "ROUND(PRICE(DATE(2004,10,8),DATE(2004,10,24),8.875%,8.25%,100,4,0),7)" to "100.0210116",
        "ROUND(PRICE(DATE(2004,1,8),DATE(2004,10,24),8.875%,8.25%,100,4,0),7)" to "100.4725559",
        "ROUND(PRICE(DATE(2004,7,8),DATE(2004,10,24),8.875%,8.25%,100,4,0),7)" to "100.1766654",
        "ROUND(PRICE(DATE(2004,1,8),DATE(2004,10,24),8.875%,8.25%,100,2,0),7)" to "100.4495782",
        "ROUND(PRICE(DATE(2004,4,8),DATE(2004,10,24),8.875%,8.25%,100,2,0),7)" to "100.3189113",
        // What cannot be
        "DAYS360(-1,5)" to "#NUM!", "DAYS360(\"x\",5)" to "#VALUE!", "YEARFRAC(1,2,5)" to "#NUM!", "YEARFRAC(1,2,-1)" to "#NUM!", "YEARFRAC(1,\"x\")" to "#VALUE!",
        "PRICE(40000,39999,0.1,0.1,100,2)" to "#NUM!", "PRICE(40000,40000,0.1,0.1,100,2)" to "#NUM!", "PRICE(40000,41000,0.1,0.1,100,3)" to "#NUM!", "PRICE(40000,41000,0.1,0.1,100,2,5)" to "#NUM!",
        "PRICE(40000,41000,-0.1,0.1,100,2)" to "#NUM!", "PRICE(40000,41000,0.1,-0.1,100,2)" to "#NUM!", "PRICE(40000,41000,0.1,0.1,0,2)" to "#NUM!",
        "VDB(100,10,5,3,2)" to "#NUM!", "VDB(100,10,5,-1,2)" to "#NUM!", "VDB(100,10,5,1,6)" to "#NUM!", "VDB(100,10,0,0,0)" to "#NUM!", "VDB(100,10,5,0,1,-1)" to "#NUM!",
    )

    private val bondExpected = listOf(
        // Microsoft; the year in its example for DISC, 2048, is taken for a misprint, as its 0.001038 is right for 2038
        "ROUND(YIELD(DATE(2008,2,15),DATE(2016,11,15),5.75%,95.04287,100,2,0),6)" to "0.065", "ROUND(DURATION(DATE(2018,7,1),DATE(2048,1,1),8%,9%,2,1),7)" to "10.9191453",
        "ROUND(MDURATION(DATE(2008,1,1),DATE(2016,1,1),8%,9%,2,1),3)" to "5.736", "ROUND(DISC(DATE(2018,7,1),DATE(2038,1,1),97.975,100,1),6)" to "0.001038",
        "ROUND(TBILLPRICE(DATE(2008,3,31),DATE(2008,6,1),9%),2)" to "98.45", "ROUND(TBILLYIELD(DATE(2008,3,31),DATE(2008,6,1),98.45),4)" to "0.0914",
        // LibreOffice: each way of counting, no interest
        "ROUND(YIELD(BB,5.75%,95.04287,100,2,0),9)" to "0.065000007", "ROUND(YIELD(BB,5.75%,95.04287,100,2,1),9)" to "0.065002745", "ROUND(YIELD(BB,5.75%,95.04287,100,2,2),9)" to "0.064976856",
        "ROUND(YIELD(BB,5.75%,95.04287,100,2,3),9)" to "0.065041068", "ROUND(YIELD(BB,5.75%,95.04287,100,2,4),9)" to "0.065000007", "ROUND(YIELD(BB,5.75%,95.04287,100,2,),9)" to "0.065000007",
        "ROUND(YIELD(BB,0,95.04287,100,2,0),9)" to "0.005818978",
        // excelize: four payments a year, one left, none of interest, one a year with a yield of 6400 %
        "ROUND(YIELD(DATE(2010,1,1),DATE(2015,6,30),10%,101,100,4),9)" to "0.097626936", "ROUND(YIELD(DATE(2010,1,1),DATE(2015,6,30),10%,101,100,4,4),9)" to "0.097626936",
        "ROUND(YIELD(DATE(2010,1,1),DATE(2010,6,30),0.5,1,1,1,4),9)" to "1.912858661", "YIELD(DATE(2010,1,1),DATE(2010,6,30),0,1,1,1,4)" to "0", "ROUND(YIELD(DATE(2010,1,1),DATE(2020,1,2),100,68.15518653988686,1,1,1),9)" to "64",
        // Here excelize takes 90 days to go of 90 when one is over; Microsoft's formula and the F# library made to match Excel take 89, as these do
        "ROUND(DURATION(DATE(2015,4,1),DATE(2025,3,31),10%,8%,4),9)" to "6.671645021", "ROUND(MDURATION(DATE(2015,4,1),DATE(2025,3,31),10%,8%,4),9)" to "6.540828452",
        "DISC(DATE(2016,4,1),DATE(2021,3,31),95,100)" to "0.01", "ROUND(TBILLPRICE(DATE(2017,2,1),DATE(2017,6,30),2.75%),8)" to "98.86180556", "ROUND(TBILLYIELD(DATE(2017,2,1),DATE(2017,6,30),99),9)" to "0.024405125",
        // By hand: 141 days of 365, then of 360; half a year of 30-day months; a bill of a whole year
        "ROUND(DISC(DATE(2007,1,25),DATE(2007,6,15),97.975,100,1),6)" to "0.05242", "ROUND(DISC(DATE(2007,1,25),DATE(2007,6,15),97.975,100,2),6)" to "0.051702", "ROUND(DISC(DATE(2007,1,25),DATE(2007,6,15),97.975,100,3),6)" to "0.05242",
        "ROUND(DISC(DATE(2007,1,1),DATE(2007,7,1),98,100,4),9)" to "0.04", "TBILLPRICE(DATE(2007,1,1),DATE(2008,1,1),36%)" to "63.5", "TBILLPRICE(40000,40000,5%)" to "100", "DURATION(DATE(2007,1,1),DATE(2008,1,1),5%,5%,1)" to "1",
        // Turned around it is PRICE again
        "ROUND(PRICE(BB,5.75%,YIELD(BB,5.75%,80,100,4,1),100,4,1),9)" to "80", "ROUND(YIELD(BB,5.75%,PRICE(BB,5.75%,30%,100,1,3),100,1,3),9)" to "0.3",
        "ROUND(YIELD(DATE(2007,6,20),DATE(2007,11,15),5.75%,PRICE(DATE(2007,6,20),DATE(2007,11,15),5.75%,4%,100,2),100,2),9)" to "0.04",
        // Days without their hours
        "TBILLPRICE(DATE(2007,1,1)+0.9,DATE(2008,1,1)+0.1,36%)" to "63.5",
        // What cannot be
        "YIELD(40000,40000,0.1,95,100,2)" to "#NUM!", "YIELD(40000,41000,-0.1,95,100,2)" to "#NUM!", "YIELD(40000,41000,0.1,0,100,2)" to "#NUM!", "YIELD(40000,41000,0.1,95,0,2)" to "#NUM!", "YIELD(40000,41000,0.1,95,100,3)" to "#NUM!",
        "YIELD(40000,41000,0.1,95,100,2,5)" to "#NUM!", "YIELD(40000,41000,0.1,95,100,2,-1)" to "#NUM!", "YIELD(\"x\",41000,0.1,95,100,2)" to "#VALUE!", "DURATION(40000,41000,-1,0.1,2)" to "#NUM!", "DURATION(40000,41000,0.1,-1,2)" to "#NUM!",
        "DURATION(41000,40000,0.1,0.1,2)" to "#NUM!", "DURATION(40000,41000,0.1,0.1,3)" to "#NUM!", "MDURATION(40000,41000,0.1,0.1,2,5)" to "#NUM!", "MDURATION(40000,\"x\",0.1,0.1,2)" to "#VALUE!",
        "DISC(41000,40000,95,100)" to "#NUM!", "DISC(40000,41000,0,100)" to "#NUM!", "DISC(40000,41000,95,0)" to "#NUM!", "DISC(40000,41000,95,100,5)" to "#NUM!", "DISC(40000,\"x\",95,100)" to "#VALUE!",
        "TBILLPRICE(DATE(2017,1,1),DATE(2018,1,2),2.5%)" to "#NUM!", "TBILLPRICE(DATE(2017,6,30),DATE(2017,1,1),2.5%)" to "#NUM!", "TBILLPRICE(40000,40100,0)" to "#NUM!", "TBILLPRICE(\"x\",40100,1%)" to "#VALUE!",
        "TBILLYIELD(DATE(2017,1,1),DATE(2018,1,2),99)" to "#NUM!", "TBILLYIELD(40000,40000,99)" to "#NUM!", "TBILLYIELD(40000,40100,0)" to "#NUM!",
    ).map { (formula, text) -> formula.replace("BB", "DATE(1999,2,15),DATE(2007,11,15)") to text }

    @Test
    fun functionsOfBonds() {
        val state = open(book(TestSheet("S", false, "A1" to "95.04287", "B1" to "=ROUND(YIELD(39583,42689,0.0575,A1,100,2),6)|0.5")))
        state.check(*bondExpected.toTypedArray())
        // The last of a month's 30 days: none is left to count.
        state.set("C1", "=YIELD(DATE(2023,8,30),DATE(2023,8,31),0.05,100,100,2,0)")
        assertEquals("=YIELD(DATE(2023,8,30),DATE(2023,8,31),0.05,100,100,2,0)", state.show("C1"))
        // On a day of payment what costs 100 yields its interest.
        state.set("A1", "100")
        assertEquals("0.0575", state.show("B1"))
        save(state).copyTo(File(File("build/formula").apply { mkdirs() }, "bonds.xlsx"), overwrite = true)
    }

    @Test
    fun functionsOfCountedDays() {
        val state = open(book(TestSheet("S", false, "A1" to "39493")))
        val wrong = countedExpected.mapIndexedNotNull { i, (formula, text) ->
            state.setCell(0, i, 30, "=$formula")
            val shown = (state.document as Workbook).sheets[0].cell(i, 30)?.text
            if (shown == text) null else "$formula: $shown, not $text"
        }
        assertEquals("", wrong.joinToString("\n"))
        state.set("B1", "=DAYS360(A1,39523)")
        assertEquals("31", state.show("B1"))
        state.set("A1", "39494")
        assertEquals("30", state.show("B1"))
        // Other programs do not agree on these, and Microsoft does not say.
        val unsure = open(book(TestSheet("S", false, "A1" to "0.5", "B1" to "=VDB(100,10,5,A1,2)|77", "C1" to "=VDB(100,A1*400,5,0,1)|88")))
        unsure.set("A1", "0.6")
        assertEquals(listOf("77", "88"), listOf("B1", "C1").map { unsure.show(it) })
    }

    @Test
    fun newerFunctionsAreSavedWithTheirPrefix() {
        val state = open(book(TestSheet("S", false, "A1" to "5", "A2" to "=_xlfn.CONCAT(A1,\"_xlfn.IFS(\")|x")))
        assertEquals("=CONCAT(A1,\"_xlfn.IFS(\")", state.raw("A2"))
        state.set("B1", "=ifs(A1>1,\"IFS(\",TRUE,SUM(A1))")
        val saved = save(state)
        assertTrue(cellXml(saved, 0, "B1"), "<f>_xlfn.IFS(A1&gt;1,\"IFS(\",TRUE,SUM(A1))</f>" in cellXml(saved, 0, "B1").replace("&quot;", "\""))
        assertEquals("=IFS(A1>1,\"IFS(\",TRUE,SUM(A1))", open(saved).raw("B1"))
    }

    // ------------------------------------------------------------------ LET

    private val letCells = arrayOf("A1" to "2", "A2" to "3", "A3" to "5", "C1" to "Fred", "C2" to "Amy", "C3" to "Fred", "D1" to "10", "D3" to "30")
    private val tenName = "<definedName name=\"ten\">99</definedName>"

    @Test
    fun letNamesValues() {
        val state = open(book(TestSheet("S", false, *letCells), names = tenName))
        val doubled = (1..100).joinToString("") { "v_$it,v_${it - 1}+v_${it - 1}," }
        val wrong = listOf(
            "LET(x,5,SUM(x,1))" to "6", // Microsoft's example
            "LET(x,A1,y,x+1,x*y)" to "6", "LET(X,4,x+X)" to "8", "LET( x , 1 , x + 1 )" to "2", "1+LET(x,1,x)*2" to "3", "LET(v,,v+1)" to "1", "LET(p,3,p%)" to "0.03",
            // One within another
            "LET(x,1,LET(x,x+1,x*10)+x)" to "21", "LET(x,LET(y,2,y*y),y_,x+1,x*y_)" to "20",
            // Text, errors, ranges and arrays
            "LET(t,\"a,x\",t&\"x\")" to "a,xx", "LET(e,1/0,5)" to "5", "LET(e,1/0,IFERROR(e,7))" to "7", "LET(e,1/0,e+1)" to "#DIV/0!",
            "LET(v,A1:A3,SUM(v)+ROWS(v))" to "13", "LET(v,A1:A3*2,SUM(v))" to "20", "LET(v,{1,2,3},SUM(v*v))" to "14", "LET(v,A1:A3*2,SUMPRODUCT(v))" to "20", "SUMPRODUCT(LET(v,A1:A3*2,v))" to "20",
            // A name of a range is as good as the range
            "LET(v,A3,ROW(v))" to "3", "LET(v,A1,SUM(v:A3))" to "10", "LET(v,A1:A3,INDEX(v,2))" to "3", "LET(v,A1:A2,SUMIF(A1:A3,\">0\",v))" to "10", "LET(v,INDEX(A1:A3,2),SUM(v:A3))" to "8",
            // Names are not mixed up with functions, columns and defined names
            "LET(sum,2,SUM(A1:A3)+sum)" to "12", "LET(a,A1,SUM(A:A)+a)" to "12", "LET(ten,7,ten)" to "7", "LET(q,ten,q+1)" to "100", "LET(x,1,ten)+ten" to "198", "LET(x,1,x)+x" to "#NAME?",
            // Worked out once
            "LET(v,RAND(),v-v)" to "0", "LET(v_0,0,${doubled}v_100)" to "0",
        ).mapIndexedNotNull { i, (formula, text) ->
            state.setCell(0, i, 30, "=$formula")
            val shown = (state.document as Workbook).sheets[0].cell(i, 30)?.text
            if (shown == text) null else "$formula: $shown, not $text"
        }
        assertEquals("", wrong.joinToString("\n"))
    }

    @Test
    fun letFillsCells() {
        val state = open(book(TestSheet("S", false, *letCells)))
        // Microsoft's second example
        state.set("F1", "=LET(who,\"Fred\",range,FILTER(C1:D3,C1:C3=who),IF(ISBLANK(range),\"-\",range))")
        assertEquals("Fred,10;Fred,30", state.all("F1"))
        state.set("D1", "")
        assertEquals("Fred,-;Fred,30", state.all("F1"))
        state.set("I1", "=LET(v,A1:A3,v*2)")
        assertEquals("4;6;10", state.all("I1"))
        state.set("K1", "=LET(v,I1,SUM(v#))")
        assertEquals("20", state.show("K1"))
        val saved = save(state)
        assertTrue(cellXml(saved, 0, "I1"), "ref=\"I1:I3\"" in cellXml(saved, 0, "I1") && ">_xlfn.LET(_xlpm.v,A1:A3,_xlpm.v*2)<" in cellXml(saved, 0, "I1"))
        assertTrue(cellXml(saved, 0, "K1"), ">_xlfn.LET(_xlpm.v,I1,SUM(_xlfn.ANCHORARRAY(_xlpm.v)))<" in cellXml(saved, 0, "K1"))
        val again = open(saved)
        assertEquals("=LET(v,I1,SUM(v#))", again.raw("K1"))
        saved.copyTo(File(File("build/formula").apply { mkdirs() }, "let.xlsx"), overwrite = true)
        again.set("A1", "3")
        assertEquals("6;6;10", again.all("I1"))
        assertEquals("22", again.show("K1"))
    }

    @Test
    fun letFollowsItsCells() {
        val state = open(book(TestSheet("S", false, "A1" to "2", "A2" to "3", "B1" to "=_xlfn.LET(_xlpm.x,A1,_xlpm.y,_xlpm.x+A2,_xlpm.x*_xlpm.y)|10", "C1" to "=B1+1|11")))
        assertEquals("=LET(x,A1,y,x+A2,x*y)", state.raw("B1"))
        state.set("A2", "4")
        assertEquals(listOf("12", "13"), listOf("B1", "C1").map { state.show(it) })
        state.set("A1", "=LET(x,B1,x+1)")
        assertEquals("#REF!", state.show("B1"))
        state.set("A1", "=LET(x,A1:A5,5)")
        state.set("A1", "1")
        assertEquals("5", state.show("B1"))
    }

    @Test
    fun letIsSavedAsExcelDoes() {
        val kept = listOf(
            "_xlfn.LET(_xlpm.x,1,_xlfn.LET(_xlpm.y,_xlpm.x,_xlpm.x+_xlpm.y))", "_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1),_xlpm.f(2))",
            "_xlfn.LET(_xlpm.a,A1,_xlpm.b,A2,SUM(_xlpm.a:_xlpm.b))", "_xlfn.LET(_xlpm.a,A1,SUM(A:A)+_xlpm.a)", "_xlfn.LET(_xlpm.x,1,\"_xlpm.x,x\"&S!x)",
        )
        val state = open(book(TestSheet("S", false, "A1" to "1", "A2" to "2", *kept.mapIndexed { i, f -> "B${i + 1}" to "=$f|3" }.toTypedArray())))
        assertEquals("=LET(x,1,LET(y,x,x+y))", state.raw("B1"))
        assertEquals("=LET(a,A1,SUM(A:A)+a)", state.raw("B4"))
        kept.indices.forEach { state.set("C${it + 1}", state.raw("B${it + 1}")) }
        state.set("D1", "=LET(Giá,A1,sum,2,giá*SUM(sum,x))+LET(x,3,x)")
        // Where a range of two names cannot be told from columns the file's own names stay.
        assertEquals("3", state.show("C3"))
        val saved = save(state)
        fun formula(ref: String) = Regex("<f[^>]*>(.*?)</f>").find(cellXml(saved, 0, ref))?.groupValues?.get(1)?.replace("&quot;", "\"")?.replace("&amp;", "&")
        assertEquals(kept, kept.indices.map { formula("C${it + 1}") })
        assertEquals("_xlfn.LET(_xlpm.Giá,A1,_xlpm.sum,2,_xlpm.Giá*SUM(_xlpm.sum,x))+_xlfn.LET(_xlpm.x,3,_xlpm.x)", formula("D1"))
    }

    @Test
    fun letThatExcelRefusesIsText() {
        val state = open(book(TestSheet("S", false, "A1" to "1")))
        val bad = listOf("LET(x,1)", "LET(1,2,3)", "LET(c,1,c)", "LET(R,1,R)", "LET(A1,1,A1)", "LET(x,1,y,2)", "LET(x,1,x+1,2,x)", "LET(TRUE,1,2)", "LET(5)", "LET()", "LET(x,1,x,2,x)", "LET(x y,1,2)", "1+LET(S!x,1,2)", "LET(x,1,)")
        bad.forEachIndexed { i, f -> state.set("B${i + 1}", "=$f") }
        bad.forEachIndexed { i, f -> assertEquals("=$f", state.show("B${i + 1}")) }
        assertFalse("<f" in part(save(state), "xl/worksheets/sheet0.xml"))
        // In a file such a formula keeps its value.
        val file = open(book(TestSheet("S", false, "A1" to "1", "B1" to "=_xlfn.LET(_xlpm.x,A1)|8")))
        file.set("A1", "2")
        assertEquals("8", file.show("B1"))
    }

    @Test
    fun rowsAndColumnsMoveWhatLetRefersTo() {
        val state = open(book(TestSheet("S", false, "A1" to "2", "B1" to "3", "C5" to "=_xlfn.LET(_xlpm.b,A1:B1,_xlpm.ab,B1,SUM(_xlpm.b)+_xlpm.ab)|8")))
        state.insertRow(0, 0)
        assertEquals("=LET(b,A2:B2,ab,B2,SUM(b)+ab)", state.raw("C6"))
        state.set("B2", "4")
        assertEquals("10", state.show("C6"))
        assertTrue("_xlfn.LET(_xlpm.b,A2:B2,_xlpm.ab,B2,SUM(_xlpm.b)+_xlpm.ab)" in cellXml(save(state), 0, "C6"))
        // Sheets have no way to put in columns yet; what moves references knows of them.
        assertEquals("=LET(b,A2:C2,ab,C2,SUM(b)+ab)", FormulaShifter.shift(state.raw("C6"), isRow = false, at = 1, delta = 1))
        state.deleteRow(0, 1)
        assertEquals("=LET(b,#REF!,ab,#REF!,SUM(b)+ab)", state.raw("C5"))
        assertEquals("#REF!", state.show("C5"))
    }

    // ------------------------------------------------------------------ LAMBDA

    /** The LAMBDAs of Microsoft's page, and some more. */
    private val lambdaNames = listOf(
        "ToCelsius" to "(_xlpm.temp,(5/9)*(_xlpm.temp-32))",
        "HYPOTENUSE" to "(_xlpm.a,_xlpm.b,SQRT((_xlpm.a^2+_xlpm.b^2)))",
        "CountWords" to "(_xlpm.text,LEN(TRIM(_xlpm.text))-LEN(SUBSTITUTE(TRIM(_xlpm.text),\" \",\"\"))+1)",
        "ThanksgivingDate" to "(_xlpm.year,TEXT(DATE(_xlpm.year,11,CHOOSE(WEEKDAY(DATE(_xlpm.year,11,1)),26,25,24,23,22,28,27)),\"mm/dd/yyyy\"))",
        "Fact2" to "(_xlpm.n,IF(_xlpm.n<2,1,_xlpm.n*Fact2(_xlpm.n-1)))",
        "Fib" to "(_xlpm.n,IF(_xlpm.n<2,_xlpm.n,Fib(_xlpm.n-1)+Fib(_xlpm.n-2)))",
        "Count.Down" to "(_xlpm.n,IF(_xlpm.n<=0,0,1+Count.Down(_xlpm.n-1)))",
        "IsEven2" to "(_xlpm.n,IF(_xlpm.n=0,TRUE,IsOdd2(_xlpm.n-1)))",
        "IsOdd2" to "(_xlpm.n,IF(_xlpm.n=0,FALSE,IsEven2(_xlpm.n-1)))",
        "Forever" to "(_xlpm.n,Forever(_xlpm.n)+Forever(_xlpm.n))",
        "Grow" to "(_xlpm.t,Grow(_xlpm.t&_xlpm.t))",
        "AddA1" to "(_xlpm.n,_xlpm.n+S!\$A\$1)",
        "Opt" to "(_xlpm.x,_xlop.y,IF(ISOMITTED(_xlpm.y),\"none\",_xlpm.x+_xlpm.y))",
    ).joinToString("") { (name, text) -> "<definedName name=\"$name\">_xlfn.LAMBDA${esc(text)}</definedName>" } +
        "<definedName name=\"Around\">Around+1</definedName><definedName name=\"Two\">2</definedName>"

    private fun OfficeEditState.check(vararg cases: Pair<String, String>) {
        val wrong = cases.mapIndexedNotNull { i, (formula, text) ->
            setCell(0, i, 30, "=$formula")
            val shown = (document as Workbook).sheets[0].cell(i, 30)?.text
            if (shown == text) null else "$formula: $shown, not $text"
        }
        assertEquals("", wrong.joinToString("\n"))
    }

    @Test
    fun lambdaIsWorkedOut() {
        open(book(TestSheet("S", false, "A1" to "2", "A2" to "3", "A3" to "5", "B1" to "I came, I saw, I conquered."), names = lambdaNames)).check(
            // Microsoft's examples
            "LAMBDA(number, number + 1)(1)" to "2", "ToCelsius(104)" to "40", "TOCELSIUS(32)" to "0", "HYPOTENUSE(9,40)" to "41", "CountWords(B1)" to "6",
            "THANKSGIVINGDATE(2024)" to "11/28/2024", "LAMBDA(x,y, IF(ISOMITTED(y),\"Missing second argument\",x+y))(1,)" to "Missing second argument",
            // Called in place, by a name of LET, or as what another function gives
            "LAMBDA(x,x+1)(2)" to "3", "LAMBDA(5)()" to "5", "1+LAMBDA(x,x*2)(A2)^2" to "37", "LET(f,LAMBDA(x,x+1),f(f(2)))" to "4", "LET(f,LAMBDA(x,x+1),g,LAMBDA(x,f(x)*2),g(A1))" to "6",
            "IF(A1>1,LAMBDA(x,x+1),LAMBDA(x,x-1))(10)" to "11", "CHOOSE(2,LAMBDA(x,1),LAMBDA(x,x*3))(5)" to "15", "LAMBDA(x,LAMBDA(y,x-y))(10)(3)" to "7",
            "LAMBDA(f,f(4))(LAMBDA(x,x*x))" to "16", "LAMBDA(f,f(9,40))(HYPOTENUSE)" to "41", "S!Fact2(4)" to "24",
            // Names around it, and the same name inside
            "LET(a,10,f,LAMBDA(x,x+a),f(1))" to "11", "LET(x,10,LAMBDA(x,x+1)(2)+x)" to "13", "LET(x,1,f,LAMBDA(y,x+y),LET(x,100,f(1)))" to "2", "LAMBDA(x,LET(x,x*2,x+1))(5)" to "11",
            "LAMBDA(x,LAMBDA(x,x*2)(x+1)+x)(3)" to "11", "LAMBDA(sum,SUM(sum,1))(2)" to "3",
            // Ranges stay ranges, arrays arrays
            "LAMBDA(r,SUM(r)+ROWS(r))(A1:A3)" to "13", "LAMBDA(r,ROW(r))(A3)" to "3", "LAMBDA(r,SUM(r:A3))(A2)" to "8", "LAMBDA(r,SUM(r*2))(A1:A3)" to "20", "SUM(LAMBDA(r,r*2)(A1:A3))" to "20",
            "LAMBDA(r,SUMIF(r,\">2\"))(A1:A3)" to "8", "LAMBDA(t,t&\"x,\")(\"a\")" to "ax,",
            // Calls to itself
            "Fact2(10)" to "3628800", "Fib(15)" to "610", "Count.Down(1000)" to "1000", "Count.Down(4000)" to "4000", "IsEven2(10)" to "TRUE", "AddA1(1)" to "3",
            "LET(f,LAMBDA(self,n,IF(n=0,0,n+self(self,n-1))),f(f,100))" to "5050",
            // Errors
            "LAMBDA(x,x+1)" to "#CALC!", "LET(f,LAMBDA(x,x),f)" to "#CALC!", "LAMBDA(x,x)()" to "#VALUE!", "LAMBDA(x,x)(1,2)" to "#VALUE!", "HYPOTENUSE(1)" to "#VALUE!", "Forever(1)" to "#NUM!", "Grow(\"ab\")" to "#NUM!",
            "LAMBDA(x,x)(1/0)" to "#DIV/0!", "LAMBDA(x,5)(1/0)" to "5", "IFERROR(LAMBDA(x,1/x)(0),\"e\")" to "e", "nobody(1)" to "#NAME?",
            // Parameters left out
            "LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(1)" to "1", "LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(1,5)" to "6", "LAMBDA(x,y,x+y)(1,)" to "1", "Opt(1)" to "none", "Opt(1,2)" to "3", "Opt()" to "#VALUE!",
            "LAMBDA(x,ISOMITTED(x))(C9)" to "FALSE",
        )
    }

    @Test
    fun lambdaFollowsItsCells() {
        val state = open(book(TestSheet("S", false, "A1" to "2", "B1" to "=_xlfn.LAMBDA(_xlpm.x,_xlpm.x+A1)(10)|12", "C1" to "=AddA1(B1)|14", "D1" to "=Two(1)|7"), names = lambdaNames))
        assertEquals("=LAMBDA(x,x+A1)(10)", state.raw("B1"))
        state.set("A1", "3")
        assertEquals(listOf("13", "16", "7"), listOf("B1", "C1", "D1").map { state.show(it) })
        state.set("A1", "=LAMBDA(x,x)(C1)")
        assertEquals("#REF!", state.show("C1"))
        state.set("A1", "=LAMBDA(x,5)(A1:A5)")
        state.set("A1", "1")
        assertEquals(listOf("11", "12"), listOf("B1", "C1").map { state.show(it) })
        state.set("F1", "=LAMBDA(v,v*2)(A1:C1)")
        assertEquals("2,22,24", state.all("F1"))
        // More work than is done for one cell: nothing is said of its value, and the app goes on.
        state.set("E5", "=Fib(60)")
        assertNotEquals("0", state.show("E5"))
        state.set("E6", "=Around")
        assertEquals("a name in a circle has no value", "=Around", state.show("E6"))
    }

    @Test
    fun lambdaIsSavedAsExcelDoes() {
        val kept = listOf(
            "_xlfn.LAMBDA(_xlpm.x,_xlop.y,IF(_xlfn.ISOMITTED(_xlpm.y),_xlpm.x,_xlpm.x+_xlpm.y))(1)", "_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1),_xlpm.f(2))",
            "_xlfn.LAMBDA(_xlpm.x,_xlfn.LAMBDA(_xlpm.y,_xlpm.x+_xlpm.y))(1)(2)+x", "Opt(1,2)",
        )
        val state = open(book(TestSheet("S", false, "A1" to "1", *kept.mapIndexed { i, f -> "B${i + 1}" to "=$f|3" }.toTypedArray()), names = lambdaNames))
        assertEquals("=LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(1)", state.raw("B1"))
        assertEquals("=LET(f,LAMBDA(x,x+1),f(2))", state.raw("B2"))
        kept.indices.forEach { state.set("C${it + 1}", state.raw("B${it + 1}")) }
        state.set("D1", "=lambda( [Giá] , sum, giá+SUM(sum,x))(1,2)")
        val saved = save(state)
        fun formula(ref: String) = Regex("<f[^>]*>(.*?)</f>").find(cellXml(saved, 0, ref))?.groupValues?.get(1)
        assertEquals(kept, kept.indices.map { formula("C${it + 1}") })
        assertEquals("_xlfn.LAMBDA( _xlop.Giá , _xlpm.sum, _xlpm.Giá+SUM(_xlpm.sum,x))(1,2)", formula("D1"))
        assertTrue(cellXml(saved, 0, "C2"), "t=\"array\"" in cellXml(saved, 0, "C2"))
        assertEquals("=LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(1)", open(saved).raw("C1"))
        saved.copyTo(File(File("build/formula").apply { mkdirs() }, "lambda.xlsx"), overwrite = true)
    }

    @Test
    fun lambdaThatExcelRefusesIsText() {
        val state = open(book(TestSheet("S", false, "A1" to "1")))
        val bad = listOf("LAMBDA()", "LAMBDA(x,)", "LAMBDA(1,2)", "LAMBDA(A1,1)", "LAMBDA(x,x,1)", "LAMBDA(x.y,1)", "LAMBDA([x+1],1)(1)", "LAMBDA(x,x+1,2)")
        bad.forEachIndexed { i, f -> state.set("B${i + 1}", "=$f") }
        bad.forEachIndexed { i, f -> assertEquals("=$f", state.show("B${i + 1}")) }
        assertFalse("<f" in part(save(state), "xl/worksheets/sheet0.xml"))
    }

    @Test
    fun chancesAreExact() {
        val state = open(book(TestSheet("S", false, "A1" to "1")))
        // By mpmath with 80 digits, far out on both sides too
        val off = listOf(
            "NORMSDIST(-37)" to "5.7255712225245768E-300", "NORMSDIST(-20.5)" to "1.076467325879096E-93", "NORMSDIST(-8)" to "6.2209605742717841E-16", "NORMSDIST(-3)" to "1.3498980316300945E-3",
            "NORMSDIST(-0.001)" to "0.49960105778608894", "NORMSDIST(0.4)" to "0.65542174161032417", "NORMSDIST(2.5)" to "0.99379033467422386", "NORMSDIST(7)" to "0.99999999999872019",
            "NORMSINV(1E-300)" to "-37.047096299361199", "NORMSINV(1E-20)" to "-9.2623400897984076", "NORMSINV(0.001)" to "-3.0902323061678135", "NORMSINV(0.3)" to "-0.52440051270804082",
            "NORMSINV(0.500001)" to "2.5066282747057052E-6", "NORMSINV(0.975)" to "1.9599639845400539", "NORMSINV(0.999999)" to "4.7534243088170878", "T.DIST.RT(0.5,1)" to "0.35241638234956673",
            "TDIST(0.5,1,2)" to "0.70483276469913345", "T.DIST.RT(3,2)" to "0.047732983133354566", "TDIST(3,2,2)" to "0.095465966266709132", "T.DIST.RT(40,5)" to "9.2059810858864772E-8",
            "TDIST(40,5,2)" to "1.8411962171772954E-7", "T.DIST.RT(1000,5)" to "9.4900655659898573E-15", "TDIST(1000,5,2)" to "1.8980131131979715E-14", "T.DIST.RT(0.001,7)" to "0.49961500862249942",
            "TDIST(0.001,7,2)" to "0.99923001724499884", "T.DIST.RT(12.7,60)" to "5.9131219187725007E-19", "TDIST(12.7,60,2)" to "1.1826243837545001E-18",
            "T.DIST.RT(1E+10,3)" to "1.1026577908435841E-30", "TDIST(1E+10,3,2)" to "2.2053155816871682E-30", "T.DIST.RT(2,1000)" to "0.02288517324662582", "TDIST(2,1000,2)" to "0.04577034649325164",
            "T.DIST.RT(8,100000)" to "6.2869599381281868E-16", "TDIST(8,100000,2)" to "1.2573919876256374E-15", "T.DIST(0.5,1,FALSE)" to "0.25464790894703254",
            "T.DIST(-3,4,FALSE)" to "0.019693498090836537", "T.DIST(50,7,FALSE)" to "2.340054163627784E-11", "T.DIST(1.5,100000,FALSE)" to "0.12951745399790309",
            "CHISQ.DIST(0.0001,1,TRUE)" to "7.9787126292632076E-3", "CHIDIST(0.0001,1)" to "0.99202128737073679", "CHISQ.DIST(0.0001,1,FALSE)" to "39.892233378608214",
            "CHISQ.DIST(3,2,TRUE)" to "0.77686983985157017", "CHIDIST(3,2)" to "0.22313016014842983", "CHISQ.DIST(3,2,FALSE)" to "0.11156508007421491", "CHISQ.DIST(700,10,TRUE)" to "1.0",
            "CHIDIST(700,10)" to "6.2801466992359499E-144", "CHISQ.DIST(700,10,FALSE)" to "3.1042899142489864E-144", "CHISQ.DIST(1200,3,TRUE)" to "1.0",
            "CHIDIST(1200,3)" to "7.3316715915506779E-260", "CHISQ.DIST(1200,3,FALSE)" to "3.6627860113679348E-260", "CHISQ.DIST(20,100,TRUE)" to "1.8547268838697993E-19", "CHIDIST(20,100)" to "1.0",
            "CHISQ.DIST(20,100,FALSE)" to "3.7318168144437105E-19", "CHISQ.DIST(100,100,TRUE)" to "0.51880831547204328", "CHIDIST(100,100)" to "0.48119168452795672",
            "CHISQ.DIST(100,100,FALSE)" to "0.028162503162595413", "CHISQ.DIST(180,100,TRUE)" to "0.99999835050149828", "CHIDIST(180,100)" to "1.6494985017178248E-6",
            "CHISQ.DIST(180,100,FALSE)" to "3.8569563814737E-7", "CHISQ.DIST(9800,10000,TRUE)" to "0.077944956226513914", "CHIDIST(9800,10000)" to "0.92205504377348609",
            "CHISQ.DIST(9800,10000,FALSE)" to "1.0446923316185185E-3", "CHISQ.DIST(10500,10000,TRUE)" to "0.99975205263201064", "CHIDIST(10500,10000)" to "2.4794736798936085E-4",
            "CHISQ.DIST(10500,10000,FALSE)" to "6.3397685711866282E-6", "CHISQ.DIST(1E-50,5,TRUE)" to "5.3192304053524358E-127", "CHIDIST(1E-50,5)" to "1.0",
            "CHISQ.DIST(1E-50,5,FALSE)" to "1.3298076013381089E-76", "F.DIST(0.001,1,1,TRUE)" to "0.020124978303644131", "FDIST(0.001,1,1)" to "0.97987502169635587",
            "F.DIST(0.001,1,1,FALSE)" to "10.055786634263144", "F.DIST(3,5,10,TRUE)" to "0.93444243790615589", "FDIST(3,5,10)" to "0.065557562093844113",
            "F.DIST(3,5,10,FALSE)" to "0.05582673114557219", "F.DIST(1,100,200,TRUE)" to "0.5076853868595473", "FDIST(1,100,200)" to "0.4923146131404527",
            "F.DIST(1,100,200,FALSE)" to "2.2988201089185847", "F.DIST(50,3,4,TRUE)" to "0.99874603721334473", "FDIST(50,3,4)" to "1.2539627866552715E-3",
            "F.DIST(50,3,4,FALSE)" to "4.864022908506549E-5", "F.DIST(1000,20,30,TRUE)" to "1.0", "FDIST(1000,20,30)" to "5.5278412829027985E-37",
            "F.DIST(1000,20,30,FALSE)" to "8.2723581779819346E-39", "F.DIST(0.0001,20,30,TRUE)" to "3.3959688423026886E-36", "FDIST(0.0001,20,30)" to "1.0",
            "F.DIST(0.0001,20,30,FALSE)" to "3.3954543395075358E-31", "F.DIST(1.1,5000,7000,TRUE)" to "0.99986888186619268", "FDIST(1.1,5000,7000)" to "1.3111813380731978E-4",
            "F.DIST(1.1,5000,7000,FALSE)" to "0.017804842241606971", "F.DIST(1E-20,3,3,TRUE)" to "1.6976527263135501E-30", "FDIST(1E-20,3,3)" to "1.0",
            "F.DIST(1E-20,3,3,FALSE)" to "2.5464790894703253E-10", "BINOMDIST(3,10,0.3,FALSE)" to "0.266827932", "BINOMDIST(3,10,0.3,TRUE)" to "0.64961071840000003",
            "BINOMDIST(0,50,0.01,FALSE)" to "0.60500606713753664", "BINOMDIST(0,50,0.01,TRUE)" to "0.60500606713753664", "BINOMDIST(900,1000,0.5,FALSE)" to "5.9589359803626458E-162",
            "BINOMDIST(900,1000,0.5,TRUE)" to "1.0", "BINOMDIST(100,1000,0.5,FALSE)" to "5.9589359803626458E-162", "BINOMDIST(100,1000,0.5,TRUE)" to "6.7017177900062963E-162",
            "BINOMDIST(30,1000000,0.00001,FALSE)" to "1.7112551187296584E-7", "BINOMDIST(30,1000000,0.00001,TRUE)" to "0.99999992017916757", "BINOMDIST(500,1000,0.5,FALSE)" to "0.025225018178360802",
            "BINOMDIST(500,1000,0.5,TRUE)" to "0.5126125090891804", "BINOMDIST(2,5,1E-100,FALSE)" to "1.0E-199", "BINOMDIST(2,5,1E-100,TRUE)" to "1.0",
            "POISSON(0,0.5,FALSE)" to "0.60653065971263342", "POISSON(0,0.5,TRUE)" to "0.60653065971263342", "POISSON(3,5,FALSE)" to "0.14037389581428056",
            "POISSON(3,5,TRUE)" to "0.26502591529736171", "POISSON(200,5,FALSE)" to "5.3166713795467384E-238", "POISSON(200,5,TRUE)" to "1.0", "POISSON(10,100,FALSE)" to "1.0251532120868706E-30",
            "POISSON(10,100,TRUE)" to "1.1376879516952979E-30", "POISSON(1000,1000,FALSE)" to "0.0126146113487215", "POISSON(1000,1000,TRUE)" to "0.50840936716850599",
            "POISSON(100000,99000,FALSE)" to "8.2196128448895706E-6", "POISSON(100000,99000,TRUE)" to "0.99925079969167012", "GAMMA(0.1)" to "9.5135076986687313",
            "GAMMA(1.5)" to "0.88622692545275801", "GAMMA(10.3)" to "716430.68906237641", "GAMMA(100.7)" to "2.3417900214543306E+157", "GAMMA(171.5)" to "9.4833675668247993E+307",
            "GAMMA(-0.5)" to "-3.5449077018110321", "GAMMA(-20.3)" to "-6.4354662049893269E-19", "GAMMA(1E-10)" to "9.999999999422784E+9", "GAMMALN(0.001)" to "6.9071788853838537",
            "GAMMALN(1.1)" to "-0.049872441259839762", "GAMMALN(3)" to "0.69314718055994531", "GAMMALN(50.5)" to "146.51925549072063", "GAMMALN(123456)" to "1323892.7688437014",
            "GAMMALN(1E+15)" to "3.3538776394910669E+16", "ERF(1E-10)" to "1.1283791670955126E-10", "ERF(0.3)" to "0.32862675945912742", "ERF(2)" to "0.99532226501895273",
            "ERF(5.5)" to "0.99999999999999264", "ERFC(-1)" to "1.8427007929497149", "ERFC(0.3)" to "0.67137324054087258", "ERFC(3)" to "2.2090496998585441E-5",
            "ERFC(20)" to "5.3958656116079009E-176", "CHIINV(1E-50,4)" to "239.84884075028144", "CHISQ.INV(1E-50,4)" to "2.8284271247461901E-25", "CHIINV(0.05,10)" to "18.307038053275147",
            "CHISQ.INV(0.05,10)" to "3.9402991361190601", "CHIINV(0.7,1)" to "0.1484718618325455", "CHISQ.INV(0.7,1)" to "1.0741941708575851", "CHIINV(0.999,30)" to "11.587951045645057",
            "CHISQ.INV(0.999,30)" to "59.703064304429928", "TINV(1E-12,5)" to "452.53922433340075", "TINV(0.05,12)" to "2.1788128296672288", "TINV(0.9,3)" to "0.13659819935369888",
            "FINV(0.001,3,8)" to "15.829489581520671", "F.INV(0.001,3,8)" to "7.6558535351121321E-3", "FINV(0.6,10,2)" to "0.99440926217082588", "F.INV(0.6,10,2)" to "1.859317644910082",
        ).map { (formula, value) ->
            state.set("A1", "=ROUND(ABS($formula/$value-1)*1E+16,0)")
            formula to (state.show("A1").replace("E+", "E").toDoubleOrNull() ?: Double.MAX_VALUE)
        }
        assertEquals("", off.filter { it.second > 10_000 }.joinToString("\n") { "${it.first}: off by ${it.second}E-16" })
    }

    @Test
    fun distributionsAndTests() {
        // The examples on Microsoft's pages
        val state = open(book(TestSheet("S", false, "A1" to "58", "B1" to "35", "A2" to "11", "B2" to "25", "A3" to "10", "B3" to "23", "D1" to "45.35", "E1" to "47.65", "D2" to "17.56", "E2" to "18.44", "D3" to "16.09", "E3" to "16.91")))
        fun all(formula: String): String {
            state.set("H20", "=$formula")
            return state.all("H20").also { state.set("H20", "") }
        }
        val wrong = listOf(
            "ROUND(NORM.DIST(42,40,1.5,TRUE),7)" to "0.9087888", "ROUND(NORMDIST(42,40,1.5,FALSE),5)" to "0.10934", "ROUND(NORM.INV(0.908789,40,1.5),6)" to "42.000002", "ROUND(NORM.S.DIST(1.333333,TRUE),9)" to "0.908788726", "ROUND(NORM.S.DIST(1.333333,FALSE),9)" to "0.164010148", "ROUND(NORM.S.INV(0.908789),7)" to "1.3333347", "NORMSINV(0.5)" to "0", "NORMSDIST(0)" to "0.5",
            "NORM.INV(0,0,1)" to "#NUM!", "NORM.INV(1,0,1)" to "#NUM!", "NORM.DIST(1,1,0,TRUE)" to "#NUM!", "ROUND(STANDARDIZE(42,40,1.5),8)" to "1.33333333", "STANDARDIZE(1,1,0)" to "#NUM!",
            "ROUND(T.DIST(60,1,TRUE),8)" to "0.99469533", "ROUND(T.DIST(8,3,FALSE),8)" to "0.00073691", "ROUND(T.DIST.2T(1.959999998,60),6)" to "0.054645", "ROUND(TDIST(1.959999998,60,1),6)" to "0.027322", "T.DIST.2T(-1,60)" to "#NUM!", "TDIST(1,60,3)" to "#NUM!", "T.DIST(1,0,TRUE)" to "#NUM!", "T.DIST(0,5,TRUE)" to "0.5",
            "ROUND(T.INV(0.75,2),7)" to "0.8164966", "ROUND(T.INV.2T(0.546449,60),6)" to "0.606533", "TINV(1,5)" to "0", "TINV(0,5)" to "#NUM!", "T.INV(1,5)" to "#NUM!",
            "ROUND(CHISQ.DIST(0.5,1,TRUE),8)" to "0.52049988", "ROUND(CHISQ.DIST(2,3,FALSE),8)" to "0.20755375", "ROUND(CHIDIST(18.307,10),7)" to "0.0500006", "ROUND(CHIINV(0.050001,10),6)" to "18.306973", "ROUND(CHISQ.INV(0.93,1),6)" to "3.28302", "ROUND(CHISQ.INV(0.6,2),6)" to "1.832581", "CHISQ.INV(0,2)" to "0", "CHIINV(1,2)" to "0", "CHIINV(0,2)" to "#NUM!", "CHIDIST(-1,2)" to "#NUM!", "CHISQ.INV(1.1,2)" to "#NUM!",
            "ROUND(FDIST(15.20686486,6,4),9)" to "0.01", "ROUND(F.DIST(15.2068649,6,4,TRUE),9)" to "0.99", "ROUND(F.DIST(15.2068649,6,4,FALSE),7)" to "0.0012238", "ROUND(FINV(0.01,6,4),6)" to "15.206865", "ROUND(F.INV(0.01,6,4),8)" to "0.10930991", "F.DIST(1,0,1,TRUE)" to "#NUM!", "FDIST(-1,1,1)" to "#NUM!",
            "ROUND(BINOM.DIST(6,10,0.5,FALSE),7)" to "0.2050781", "BINOMDIST(11,10,0.5,TRUE)" to "#NUM!", "BINOMDIST(10,10,0.5,TRUE)" to "1", "BINOMDIST(0,10,0,FALSE)" to "1", "BINOM.INV(6,0.5,0.75)" to "4", "CRITBINOM(6,0.5,1.1)" to "#NUM!", "BINOM.INV(10,0.5,0)" to "0",
            "ROUND(POISSON.DIST(2,5,TRUE),6)" to "0.124652", "ROUND(POISSON(2,5,FALSE),6)" to "0.084224", "POISSON(-1,5,TRUE)" to "#NUM!", "ROUND(EXPON.DIST(0.2,10,TRUE),8)" to "0.86466472", "ROUND(EXPONDIST(0.2,10,FALSE),8)" to "1.35335283", "EXPON.DIST(1,0,TRUE)" to "#NUM!",
            "ROUND(CONFIDENCE.NORM(0.05,2.5,50),6)" to "0.692952", "ROUND(CONFIDENCE(0.05,2.5,50),6)" to "0.692952", "ROUND(CONFIDENCE.T(0.05,1,50),9)" to "0.284196855", "CONFIDENCE.T(0.05,1,1)" to "#DIV/0!", "CONFIDENCE(0,1,50)" to "#NUM!",
            "ROUND(ERF(0.745),8)" to "0.70792892", "ROUND(ERF(1),8)" to "0.84270079", "ROUND(ERF(0,1)-ERF.PRECISE(1),12)" to "0", "ROUND(ERFC(1),8)" to "0.15729921", "ROUND(GAMMA(2.5),9)" to "1.329340388", "ROUND(GAMMA(-3.75),9)" to "0.267866129", "GAMMA(0)" to "#NUM!", "GAMMA(-2)" to "#NUM!", "GAMMA(5)" to "24", "GAMMA(172)" to "#NUM!", "ROUND(GAMMALN(4),7)" to "1.7917595", "GAMMALN(0)" to "#NUM!",
            "ROUND(Z.TEST({3,6,7,8,6,5,4,2,1,9},4),6)" to "0.090574", "ROUND(ZTEST({3,6,7,8,6,5,4,2,1,9},6),6)" to "0.863043", "ROUND(F.TEST({6,7,9,15,21},{20,28,31,38,40}),8)" to "0.64831785", "F.TEST({1},{1,2})" to "#DIV/0!",
            "ROUND(T.TEST({3,4,5,8,9,1,2,4,5},{6,19,3,2,14,4,5,17,1},2,1),6)" to "0.196016", "T.TEST({1,2},{1,2,3},2,1)" to "#N/A", "T.TEST({1,2},{1,3},3,1)" to "#NUM!",
            // By hand: t is 0.5^0.5 with 2 degrees
            "ROUND(T.TEST({1,3},{2,4},1,2)-(0.5-0.5*SQRT(0.5)/SQRT(2.5)),9)" to "0", "ROUND(T.TEST({1,3},{2,4},2,3)-T.TEST({1,3},{2,4},2,2),12)" to "0",
            "ROUND(CHISQ.TEST(A1:B3,D1:E3),6)" to "0.000308", "CHITEST(A1:B3,D1:E2)" to "#N/A", "CHITEST(5,5)" to "#N/A", "NORMSDIST({0,0})" to "0.5,0.5",
        ).mapNotNull { (formula, text) -> all(formula).let { if (it == text) null else "$formula: $it, not $text" } }
        assertEquals("", wrong.joinToString("\n"))
        state.set("H1", "=NORM.S.INV(0.5)+T.DIST.2T(1,2)+TDIST(1,2,2)+CHISQ.INV.RT(0.5,2)")
        val saved = save(state)
        assertTrue(cellXml(saved, 0, "H1"), ">_xlfn.NORM.S.INV(0.5)+_xlfn.T.DIST.2T(1,2)+TDIST(1,2,2)+_xlfn.CHISQ.INV.RT(0.5,2)<" in cellXml(saved, 0, "H1"))
    }

    /** What each formula gives in [cell], where it is not what is expected. */
    private fun wrong(state: OfficeEditState, cell: String, vararg cases: Pair<String, String>): String = cases.mapNotNull { (formula, text) ->
        state.set(cell, "=$formula")
        val got = state.all(cell)
        state.set(cell, "")
        if (got == text) null else "$formula: $got, not $text"
    }.joinToString("\n")

    @Test
    fun countingNumeralsAndMatrices() {
        val state = open(
            book(
                TestSheet(
                    "S", false, "A1" to "2", "A2" to "3", "A3" to "9", "A4" to "1", "A5" to "8", "A6" to "7", "A7" to "5",
                    "B1" to "6", "B2" to "5", "B3" to "11", "B4" to "7", "B5" to "5", "B6" to "4", "B7" to "4", "C1" to "x",
                ),
            ),
        )
        assertEquals(
            "",
            wrong(
                state, "H20",
                // The examples on Microsoft's pages; large ones from Python's math
                "COMBIN(8,2)" to "28", "COMBIN(8.9,2.9)" to "28", "COMBIN(2,3)" to "#NUM!", "COMBIN(-1,0)" to "#NUM!", "COMBIN(\"x\",1)" to "#VALUE!", "COMBIN(60,30)-118264581564861424" to "0", "COMBIN(5,0)" to "1",
                "COMBIN(2000,1000)" to "#NUM!", "COMBINA(4,3)" to "20", "COMBINA(10,3)" to "220", "PERMUT(100,3)" to "970200", "PERMUT(3,2)" to "6", "PERMUT(2,3)" to "#NUM!", "PERMUTATIONA(3,2)" to "9",
                "GCD(5,2)" to "1", "GCD(24,36)" to "12", "GCD(7,1)" to "1", "GCD(5,0)" to "5", "GCD(-5,5)" to "#NUM!", "GCD(C1:C2,4)" to "#VALUE!", "GCD(12.9,A3)" to "3",
                "LCM(5,2)" to "10", "LCM(24,36)" to "72", "LCM(A1:A3)" to "18", "LCM(4,0)" to "0",
                "MULTINOMIAL(2,3,4)" to "1260", "MULTINOMIAL(-1,2)" to "#NUM!", "FACTDOUBLE(6)" to "48", "FACTDOUBLE(7)" to "105", "ROUND(SQRTPI(2),6)" to "2.506628",
                "SUMX2MY2(A1:A7,B1:B7)" to "-55", "SUMX2PY2(A1:A7,B1:B7)" to "521", "SUMXMY2(A1:A7,B1:B7)" to "79", "SUMX2MY2(A1:A7,B1:B6)" to "#N/A",
                "ROUND(ATAN2(1,1),9)" to "0.785398163", "ROUND(ATAN2(-1,-1),6)" to "-2.356194", "ATAN2(0,0)" to "#DIV/0!", "ROUND(ATAN2(-1,0),6)" to "3.141593",
                "ROUND(2.868*SINH(0.0342*1.03),7)" to "0.1010491", "ROUND(COSH(4),6)" to "27.308233", "ROUND(TANH(0.5),6)" to "0.462117", "ROUND(ASINH(-2.5),6)" to "-1.647231", "ROUND(ACOSH(10),7)" to "2.9932228", "ACOSH(0.5)" to "#NUM!",
                "ROUND(ATANH(0.76159416),8)" to "1.00000001", "ATANH(1)" to "#NUM!", "ROUND(ACOTH(6),3)" to "0.168", "ACOTH(1)" to "#NUM!", "ROUND(ACOT(2),4)" to "0.4636", "ROUND(ACOT(-1),6)" to "2.356194",
                "ROUND(COT(30),3)" to "-0.156", "COT(0)" to "#DIV/0!", "ROUND(COTH(2),3)" to "1.037", "ROUND(CSC(15),3)" to "1.538", "ROUND(CSCH(1.5),4)" to "0.4696", "ROUND(SEC(45),5)" to "1.90359", "ROUND(SECH(45)*1E20,2)" to "5.73",
                "ROMAN(499,0)" to "CDXCIX", "ROMAN(499,1)" to "LDVLIV", "ROMAN(499,2)" to "XDIX", "ROMAN(499,3)" to "VDIV", "ROMAN(499,4)" to "ID", "ROMAN(499,TRUE)" to "CDXCIX", "ROMAN(499,FALSE)" to "ID", "ROMAN(3999)" to "MMMCMXCIX",
                "ROMAN(4000)" to "#VALUE!", "ROMAN(-1)" to "#VALUE!", "ROMAN(5,5)" to "#VALUE!", "ROMAN(1999,1)" to "MLMVLIV", "ROMAN(1999,4)" to "MIM",
                "ARABIC(\"LVII\")" to "57", "ARABIC(\" mcmxii\")" to "1912", "ARABIC(\"-MMXI\")" to "-2011", "ARABIC(\"\")" to "0", "ARABIC(\"ABC\")" to "#VALUE!", "ARABIC(5)" to "#VALUE!", "ARABIC(\"ID\")" to "499",
                "SUM(ARABIC(ROMAN(SEQUENCE(3999)))-SEQUENCE(3999))" to "0",
                "BASE(7,2)" to "111", "BASE(100,16)" to "64", "BASE(15,2,10)" to "0000001111", "BASE(1,1)" to "#NUM!", "BASE(-1,2)" to "#NUM!", "BASE(35,36)" to "Z",
                "DECIMAL(\"FF\",16)" to "255", "DECIMAL(111,2)" to "7", "DECIMAL(\"zap\",36)" to "45745", "DECIMAL(\"12\",2)" to "#NUM!", "DECIMAL(\"1\",37)" to "#NUM!",
                "CEILING.MATH(24.3,5)" to "25", "CEILING.MATH(6.7)" to "7", "CEILING.MATH(-8.1,2)" to "-8", "CEILING.MATH(-5.5,2,-1)" to "-6", "CEILING.MATH(-6.3,1,1)" to "-7", "CEILING.MATH(5,0)" to "0",
                "FLOOR.MATH(24.3,5)" to "20", "FLOOR.MATH(6.7)" to "6", "FLOOR.MATH(-8.1,2)" to "-10", "FLOOR.MATH(-5.5,2,-1)" to "-4", "CEILING.PRECISE(-4.3)" to "-4", "ISO.CEILING(-4.3,-2)" to "-4", "FLOOR.PRECISE(-3.2,-1)" to "-4",
                "ROUND(MDETERM({1,3,8,5;1,3,6,1;1,1,1,0;7,3,10,2}),9)" to "88", "ROUND(MDETERM({3,6,1;1,1,0;3,10,2}),9)" to "1", "MDETERM({3,6;1,1})" to "-3", "MDETERM({1,3,8,5;1,3,6,1})" to "#VALUE!", "MDETERM(C1:D2)" to "#VALUE!", "MDETERM({1,2;0,0})" to "0",
                "MINVERSE({4,-1;2,0})" to "0,0.5;-1,2", "ROUND(MINVERSE({1,2,1;3,4,-1;0,2,0}),6)" to "0.25,0.25,-0.75;0,0,0.5;0.75,-0.25,-0.25", "MINVERSE({1,2;0,0})" to "#NUM!", "MINVERSE({1,2,3;4,5,6})" to "#VALUE!",
                "MMULT({1,3;7,2},{2,0;0,2})" to "2,6;14,4", "MMULT({3,0;2,0},{2,0;0,2})" to "6,0;4,0", "MMULT({1,2},{1,2})" to "#VALUE!", "SUM(MMULT(TRANSPOSE(A1:A7),B1:B7))" to "221", "MUNIT(2)" to "1,0;0,1", "MUNIT(0)" to "#VALUE!",
            ),
        )
        // Names that ran together in the list of what is not supported were taken for no functions at all.
        for (f in listOf("SERIESSUM(1,1,1,1)", "GAMMAINV(0.5,1,1)", "RIGHTB(1)", "IMPRODUCT(1)", "ODDLYIELD(1)")) {
            state.set("H20", "=$f")
            assertEquals("=$f", state.show("H20"))
        }
    }

    @Test
    fun unitsBasesAndBits() {
        val state = open(book(TestSheet("S", false, "A1" to "6")))
        assertEquals(
            "",
            wrong(
                state, "H20",
                // The examples on Microsoft's pages, but for the gallon: 6 of them are given as 22.71741274 l, and are 22.7124707 by its definition
                "ROUND(CONVERT(1,\"lbm\",\"kg\"),7)" to "0.4535924", "ROUND(CONVERT(68,\"F\",\"C\"),9)" to "20", "CONVERT(2.5,\"ft\",\"sec\")" to "#N/A", "ROUND(CONVERT(CONVERT(100,\"ft\",\"m\"),\"ft\",\"m\"),6)" to "9.290304",
                "ROUND(CONVERT(A1,\"C\",\"F\"),9)" to "42.8", "ROUND(CONVERT(A1,\"tsp\",\"tbs\"),9)" to "2", "ROUND(CONVERT(A1,\"gal\",\"l\"),7)" to "22.7124707", "ROUND(CONVERT(A1,\"mi\",\"km\"),6)" to "9.656064",
                "ROUND(CONVERT(A1,\"km\",\"mi\"),7)" to "3.7282272", "ROUND(CONVERT(A1,\"in\",\"ft\"),9)" to "0.5", "ROUND(CONVERT(A1,\"cm\",\"in\"),7)" to "2.3622047",
                // From NIST's guide to units, SP 811
                "ROUND(CONVERT(1,\"HP\",\"W\"),4)" to "745.6999", "ROUND(CONVERT(1,\"psi\",\"Pa\"),3)" to "6894.757", "ROUND(CONVERT(1,\"BTU\",\"J\"),3)" to "1055.056", "ROUND(CONVERT(1,\"us_acre\",\"m2\"),3)" to "4046.873", "ROUND(CONVERT(1,\"flb\",\"J\"),6)" to "1.355818",
                "ROUND(CONVERT(1,\"parsec\",\"m\")/1E16,6)" to "3.085678", "ROUND(CONVERT(1,\"sg\",\"kg\"),5)" to "14.5939", "ROUND(CONVERT(1,\"bushel\",\"l\"),5)" to "35.23907", "ROUND(CONVERT(1,\"barrel\",\"m3\"),7)" to "0.1589873", "ROUND(CONVERT(1,\"kn\",\"m/s\"),7)" to "0.5144444",
                "ROUND(CONVERT(1,\"ozm\",\"g\"),5)" to "28.34952", "ROUND(CONVERT(1,\"uk_gal\",\"l\"),5)" to "4.54609", "ROUND(CONVERT(1,\"mph\",\"m/s\"),5)" to "0.44704", "ROUND(CONVERT(0,\"K\",\"F\"),2)" to "-459.67", "ROUND(CONVERT(100,\"C\",\"Reau\"),6)" to "80",
                "CONVERT(1,\"km2\",\"m2\")" to "1000000", "CONVERT(1,\"kibyte\",\"bit\")" to "8192", "CONVERT(1,\"km\",\"dam\")" to "100", "CONVERT(1,\"yr\",\"day\")" to "365.25",
                "CONVERT(1,\"kim\",\"m\")" to "#N/A", "CONVERT(1,\"kft\",\"m\")" to "#N/A", "CONVERT(1,\"M\",\"m\")" to "#N/A", "CONVERT(\"x\",\"m\",\"m\")" to "#VALUE!",
                // Its value is measured, and Excel's is not documented.
                "CONVERT(1,\"eV\",\"J\")" to "=CONVERT(1,\"eV\",\"J\")",
                "DEC2BIN(9,4)" to "1001", "DEC2BIN(-100)" to "1110011100", "DEC2BIN(512)" to "#NUM!", "DEC2BIN(9,3)" to "#NUM!", "DEC2BIN(9,0)" to "#NUM!", "DEC2BIN(-1,4)" to "1111111111", "DEC2BIN(TRUE)" to "#VALUE!",
                "DEC2HEX(100,4)" to "0064", "DEC2HEX(-54)" to "FFFFFFFFCA", "DEC2HEX(28)" to "1C", "DEC2HEX(64,1)" to "#NUM!", "DEC2OCT(58,3)" to "072", "DEC2OCT(-100)" to "7777777634",
                "BIN2DEC(1100100)" to "100", "BIN2DEC(1111111111)" to "-1", "BIN2DEC(12)" to "#NUM!", "BIN2DEC(11111111111)" to "#NUM!", "BIN2HEX(11111011,4)" to "00FB", "BIN2HEX(1110)" to "E", "BIN2HEX(1111111111)" to "FFFFFFFFFF",
                "BIN2OCT(1001,3)" to "011", "BIN2OCT(1100100)" to "144", "HEX2BIN(\"F\",8)" to "00001111", "HEX2BIN(\"B7\")" to "10110111", "HEX2BIN(\"FFFFFFFFFF\")" to "1111111111", "HEX2BIN(\"200\")" to "#NUM!",
                "HEX2DEC(\"A5\")" to "165", "HEX2DEC(\"FFFFFFFF5B\")" to "-165", "HEX2DEC(\"3DA408B9\")" to "1034160313", "HEX2DEC(\"G\")" to "#NUM!", "HEX2OCT(\"F\",3)" to "017", "HEX2OCT(\"3B4E\")" to "35516", "HEX2OCT(\"FFFFFFFF00\")" to "7777777400",
                "OCT2BIN(3,3)" to "011", "OCT2BIN(7777777000)" to "1000000000", "OCT2DEC(54)" to "44", "OCT2DEC(7777777533)" to "-165", "OCT2HEX(100,4)" to "0040", "OCT2HEX(7777777533)" to "FFFFFFFF5B", "OCT2DEC(8)" to "#NUM!",
                "BITAND(1,5)" to "1", "BITAND(13,25)" to "9", "BITOR(23,10)" to "31", "BITXOR(5,3)" to "6", "BITLSHIFT(4,2)" to "16", "BITRSHIFT(13,2)" to "3", "BITLSHIFT(13,-2)" to "3",
                "BITAND(-1,1)" to "#NUM!", "BITAND(1.5,1)" to "#NUM!", "BITLSHIFT(1,54)" to "#NUM!", "BITAND(2^48,1)" to "#NUM!", "BITOR(\"x\",1)" to "#VALUE!", "HEX2DEC({\"A\",\"B\"})" to "10,11",
            ),
        )
    }

    @Test
    fun databases() {
        // The list on Microsoft's pages
        val state = open(book(TestSheet("S", false)))
        val rows = listOf(
            "Tree,Height,Age,Yield,Profit,Height", "=\"=Apple\",>10,,,,<16", "=\"=Pear\"", "Tree,Height,Age,Yield,Profit", "Apple,18,20,14,105", "Pear,12,12,10,96",
            "Cherry,13,14,9,105", "Apple,14,n/a,10,75", "Pear,9,8,8,77", "Apple,8,9,6,45", "Apple pie,1,1,1,1000",
        )
        rows.forEachIndexed { r, row -> row.split(',').forEachIndexed { c, v -> if (v.isNotEmpty()) state.set("${'A' + c}${r + 1}", v) } }
        for ((ref, v) in listOf("H1" to "Tree", "H2" to "apple", "I1" to "Profit", "I2" to ">80", "J1" to "Tree", "J2" to "Plum", "K1" to "Tree", "K2" to "=\"=Cherry\"")) state.set(ref, v)
        assertEquals(
            "",
            wrong(
                state, "H20",
                "DSUM(A4:E10,\"Profit\",A1:A2)" to "225", "DSUM(A4:E10,\"Profit\",A1:F3)" to "248", "DSUM(A4:E10,5,A1:F3)" to "248",
                "DCOUNT(A4:E10,\"Age\",A1:F2)" to "0", "DCOUNTA(A4:E10,\"Age\",A1:F2)" to "1", "DCOUNT(A4:E10,,A1:F2)" to "1",
                "DGET(A4:E10,\"Yield\",A1:A3)" to "#NUM!", "DGET(A4:E10,\"Yield\",A1:F2)" to "10", "DGET(A4:E10,\"Yield\",J1:J2)" to "#VALUE!", "DGET(A4:E10,\"tree\",K1:K2)" to "Cherry",
                "DMAX(A4:E10,\"Profit\",A1:F3)" to "96", "DMIN(A4:E10,\"Profit\",A1:F3)" to "75", "DPRODUCT(A4:E10,\"Yield\",A1:F3)" to "800", "DAVERAGE(A4:E10,3,A1:A2)" to "14.5", "DAVERAGE(A4:E10,3,J1:J2)" to "#DIV/0!",
                // Python's statistics of 14, 10, 10, 8 and 6
                "ROUND(DSTDEV(A4:E10,\"Yield\",A1:A3),6)" to "2.966479", "ROUND(DSTDEVP(A4:E10,\"Yield\",A1:A3),6)" to "2.6533", "ROUND(DVAR(A4:E10,\"Yield\",A1:A3),9)" to "8.8", "ROUND(DVARP(A4:E10,\"Yield\",A1:A3),9)" to "7.04",
                // A text without a sign is what others begin with; two conditions in a row both have to be met.
                "DSUM(A4:E11,\"Profit\",H1:H2)" to "1225", "DSUM(A4:E11,\"Profit\",A1:A2)" to "225", "DSUM(A4:E11,\"Profit\",H1:I2)" to "1105",
                // A row without conditions takes all.
                "DSUM(A4:E10,\"Profit\",B1:B3)" to "503", "DSUM(A4:E10,\"Weight\",A1:A2)" to "#VALUE!", "DSUM(A4:E10,6,A1:A2)" to "#VALUE!",
            ),
        )
        state.set("H20", "=DSUM(A4:E10,\"Profit\",A1:F3)")
        state.set("B2", ">15")
        assertEquals("173", state.show("H20"))
    }

    @Test
    fun aboutCells() {
        val file = book(
            TestSheet("S", false, "A1" to "6", "A2" to "=A1*2|12", "A3" to "=1/0", "A4" to "x", "A5" to "=_xlfn.CONCAT(A1,A4)|6x", "D1" to "=_xlfn.FORMULATEXT(A2)|0"),
            TestSheet("Hidden", true, "A1" to "=1+1|2"), TestSheet("Tháng 1", false, "A1" to "1"),
        )
        val state = open(file)
        assertEquals(
            "",
            wrong(
                state, "H20",
                // The examples on Microsoft's pages
                "ADDRESS(2,3)" to "\$C\$2", "ADDRESS(2,3,2)" to "C\$2", "ADDRESS(2,3,3)" to "\$C2", "ADDRESS(2,3,4)" to "C2", "ADDRESS(2,3,2,FALSE)" to "R2C[3]",
                "ADDRESS(2,3,1,FALSE,\"[Book1]Sheet1\")" to "'[Book1]Sheet1'!R2C3", "ADDRESS(2,3,1,FALSE,\"EXCEL SHEET\")" to "'EXCEL SHEET'!R2C3",
                "ADDRESS(1,1,,,\"Sheet2\")" to "Sheet2!\$A\$1", "ADDRESS(1,1,4,TRUE,\"it's\")" to "'it''s'!A1", "ADDRESS(0,1)" to "#VALUE!", "ADDRESS(1,16385)" to "#VALUE!", "ADDRESS(1,1,5)" to "#VALUE!",
                "INDIRECT(ADDRESS(1,1))" to "6", "INDIRECT(ADDRESS(1,1,1,TRUE,\"Tháng 1\"))" to "1",
                "ISFORMULA(A2)" to "TRUE", "ISFORMULA(A1)" to "FALSE", "ISFORMULA(H20)" to "TRUE", "ISFORMULA(\"x\")" to "#VALUE!",
                "FORMULATEXT(A2)" to "=A1*2", "FORMULATEXT(A1)" to "#N/A", "FORMULATEXT(A5)" to "=CONCAT(A1,A4)", "FORMULATEXT(H20)" to "=FORMULATEXT(H20)", "FORMULATEXT(Hidden!A1)" to "=1+1",
                "ISREF(A1)" to "TRUE", "ISREF(5)" to "FALSE", "ISREF(H20)" to "TRUE", "ISREF(A1:B2)" to "TRUE", "ISREF(INDIRECT(\"no\"))" to "FALSE",
                "SHEET()" to "1", "SHEET('Tháng 1'!A1)" to "3", "SHEET(\"tháng 1\")" to "3", "SHEET(Hidden!A1:B2)" to "2", "SHEET(\"bad\")" to "#N/A", "SHEETS()" to "3", "SHEETS(A1)" to "1", "SHEETS(5)" to "#REF!",
                "TYPE(A1)" to "1", "TYPE(A4)" to "2", "TYPE(\"Mr. \"&A4)" to "2", "TYPE(2+A4)" to "16", "TYPE({1,2;3,4})" to "64", "TYPE(TRUE)" to "4", "TYPE(1/0)" to "16", "TYPE(B9)" to "1",
                "ERROR.TYPE(#NULL!)" to "1", "ERROR.TYPE(1/0)" to "2", "ERROR.TYPE(\"x\"+1)" to "3", "ERROR.TYPE(#REF!)" to "4", "ERROR.TYPE(#NAME?)" to "5", "ERROR.TYPE(SQRT(-1))" to "6", "ERROR.TYPE(NA())" to "7", "ERROR.TYPE(A1)" to "#N/A",
            ),
        )
        // It follows the formula, not the value, and knows when there is none any more.
        state.set("A2", "=A1*3")
        assertEquals("=A1*3", state.show("D1"))
        state.set("A2", "5")
        assertEquals("#N/A", state.show("D1"))
        state.set("H1", "=ISFORMULA(D1)&SHEETS()&BASE(5,2)&BITAND(3,1)&GCD(4,6)")
        val saved = save(state)
        assertTrue(cellXml(saved, 0, "H1"), "<f>_xlfn.ISFORMULA(D1)&amp;_xlfn.SHEETS()&amp;_xlfn.BASE(5,2)&amp;_xlfn.BITAND(3,1)&amp;GCD(4,6)</f>" in cellXml(saved, 0, "H1"))
        assertEquals("TRUE310112", open(saved).show("H1"))
    }

    @Test
    fun statisticsOfListsAndPairs() {
        // The examples on Microsoft's pages, and mixed cells: 10, 7, blank, 9, 2, "x", TRUE
        val state = open(
            book(
                TestSheet(
                    "S", false, "A1" to "10", "A2" to "7", "A4" to "9", "A5" to "2", "A6" to "x",
                    "B1" to "1", "B2" to "2", "B3" to "3", "B4" to "4", "B5" to "5", "B6" to "6", "B7" to "7",
                    "D2" to "72", "D3" to "30", "D5" to "31", "D6" to "96", "D7" to "32", "D8" to "81", "D9" to "33", "D10" to "53", "D11" to "34",
                    "E1" to "82", "E2" to "65", "E3" to "95", "E4" to "63", "E5" to "53", "E6" to "71", "E7" to "55", "E8" to "83", "E9" to "100", "E10" to "91", "E11" to "89",
                    "F1" to "1", "F2" to "2",
                ),
            ),
        )
        fun all(formula: String): String {
            state.set("H20", "=$formula")
            return state.all("H20").also { state.set("H20", "") }
        }
        state.set("D1", "=1/0")
        state.set("D4", "=SQRT(-1)")
        state.set("F3", "=SUBTOTAL(9,F1:F2)")
        state.set("F4", "=AGGREGATE(9,4,F1:F2)")
        state.set("A7", "TRUE")
        val list = "{3,4,5,2,3,4,5,6,4,7}"
        val wrong = listOf(
            "ROUND(PERCENTILE({1,2,3,4},0.3),9)" to "1.9", "PERCENTILE.INC({1,2,3,4},1.1)" to "#NUM!", "PERCENTILE.EXC({1,2,3,6,6,6,7,8,9},0.25)" to "2.5", "PERCENTILE.EXC({1,2,3,6,6,6,7,8,9},0)" to "#NUM!", "PERCENTILE.EXC({1,2,3,6,6,6,7,8,9},0.01)" to "#NUM!", "PERCENTILE.EXC({1,2,3,6,6,6,7,8,9},0.1)" to "1",
            "QUARTILE({1,2,4,7,8,9,10,12},1)" to "3.5", "QUARTILE.INC({1,2,4,7,8,9,10,12},4.9)" to "12", "QUARTILE.INC({1,2},5)" to "#NUM!", "QUARTILE.EXC({6,7,15,36,39,40,41,42,43,47,49},1)" to "15", "QUARTILE.EXC({6,7,15,36,39,40,41,42,43,47,49},3)" to "43", "QUARTILE.EXC({1,2,3},4)" to "#NUM!", "PERCENTILE(B1:B7,{0,0.5,1})" to "1,4,7",
            "PERCENTRANK({13,12,11,8,4,3,2,1,1,1},2)" to "0.333", "PERCENTRANK.INC({13,12,11,8,4,3,2,1,1,1},4)" to "0.555", "PERCENTRANK.INC({13,12,11,8,4,3,2,1,1,1},8)" to "0.666", "PERCENTRANK.INC({13,12,11,8,4,3,2,1,1,1},5)" to "0.583", "PERCENTRANK.EXC({1,2,3,6,6,6,7,8,9},7)" to "0.7", "PERCENTRANK.EXC({1,2,3,6,6,6,7,8,9},5.43)" to "0.381", "PERCENTRANK.EXC({1,2,3,6,6,6,7,8,9},5.43,1)" to "0.3", "PERCENTRANK({1,2},3)" to "#N/A", "PERCENTRANK({1,2},1,0)" to "#NUM!",
            "MODE({5.6,4,4,3,2,4})" to "4", "MODE.SNGL(1,2,3)" to "#N/A", "MODE.MULT({1,2,3,4,3,2,1,2,3,5,6,1})" to "1;2;3", "RANK.AVG(94,{89,88,92,101,94,97,95})" to "4", "RANK.AVG(2,{1,2,2,3},1)" to "2.5",
            "FREQUENCY({79,85,78,85,50,81,95,88,97},{70,79,89})" to "1;2;4;2", "FREQUENCY(B1:B7,{5,2,5})" to "3;2;0;2", "ROUND(TRIMMEAN({4,5,6,7,2,3,4,5,1,2,3},0.2),3)" to "3.778", "TRIMMEAN({1},1)" to "#NUM!",
            "AVERAGEA(A1:A5,A6)" to "5.6", "AVERAGE(A1:A7)" to "7", "ROUND(AVERAGEA(A1:A7),4)" to "4.8333", "MAXA({0.2,0.5},TRUE)" to "1", "MINA(A1:A7)" to "0", "MINA(A7,3)" to "1", "AVERAGEA(\"x\")" to "#VALUE!", "ROUND(STDEVA({1345,1301,1368,1322,1310,1370,1318,1350,1303,1299}),5)" to "27.46392", "ROUND(VARA({1345,1301,1368,1322,1310,1370,1318,1350,1303,1299}),4)" to "754.2667", "ROUND(STDEVPA({1345,1301,1368,1322,1310,1370,1318,1350,1303,1299}),4)" to "26.0546", "VARPA(0,TRUE)" to "0.25",
            "ROUND(AVEDEV(4,5,6,7,5,4,3),6)" to "1.020408", "DEVSQ(4,5,8,7,11,4,3)" to "48", "ROUND(GEOMEAN(4,5,8,7,11,4,3),6)" to "5.476987", "GEOMEAN(1,0)" to "#NUM!", "ROUND(HARMEAN(4,5,8,7,11,4,3),6)" to "5.028376", "HARMEAN(-1,2)" to "#NUM!",
            "ROUND(SKEW($list),6)" to "0.359543", "ROUND(SKEW.P($list),6)" to "0.303193", "ROUND(KURT($list),9)" to "-0.151799637", "SKEW(1,2)" to "#DIV/0!", "KURT(1,1,1,1)" to "#DIV/0!",
            "AGGREGATE(4,6,D1:D11)" to "96", "AGGREGATE(14,6,D1:D11,3)" to "72", "AGGREGATE(15,6,D1:D11)" to "#VALUE!", "AGGREGATE(12,6,D1:D11,E1:E11)" to "68", "AGGREGATE(4,4,D1:D11,E1:E11)" to "#DIV/0!", "AGGREGATE(9,0,F1:F4)" to "3", "AGGREGATE(9,4,F1:F4)" to "9", "AGGREGATE(20,4,F1)" to "#VALUE!", "AGGREGATE(9,8,F1)" to "#VALUE!", "AGGREGATE(15,6,B1:B7/(B1:B7>3),1)" to "4", "AGGREGATE(9,6,{1,2})" to "#VALUE!", "AGGREGATE(3,6,D1:D11)" to "9", "AGGREGATE(16,6,D2:D3,0.5)" to "51",
            "ROUND(CORREL({3,2,4,5,6},{9,7,12,15,17}),6)" to "0.997054", "ROUND(PEARSON({9,7,5,3,1},{10,6,1,5,3}),6)" to "0.699379", "ROUND(RSQ({2,3,9,1,8,7,5},{6,5,11,7,5,4,4}),5)" to "0.05795", "ROUND(COVAR({3,2,4,5,6},{9,7,12,15,17}),9)" to "5.2", "COVARIANCE.P({3,2,4,5,6},{9,7,12,15,17})" to "5.2", "ROUND(COVARIANCE.S({2,4,8},{5,11,12}),6)" to "9.666667", "COVARIANCE.S(1,2)" to "#DIV/0!", "CORREL({1,2},{1,2,3})" to "#N/A", "CORREL({1,1},{1,2})" to "#DIV/0!",
            // Only rows 1, 2, 4 and 5 have both.
            "ROUND(SLOPE(A1:A7,B1:B7),9)" to "-1.4", "ROUND(INTERCEPT(A1:A7,B1:B7),9)" to "11.2", "CORREL(D1:D3,E1:E3)" to "#DIV/0!",
            "ROUND(SLOPE({2,3,9,1,8,7,5},{6,5,11,7,5,4,4}),6)" to "0.305556", "ROUND(INTERCEPT({2,3,9,1,8},{6,5,11,7,5}),7)" to "0.0483871", "ROUND(FORECAST(30,{6,7,9,15,21},{20,28,31,38,40}),6)" to "10.607253", "ROUND(FORECAST.LINEAR(30,{6,7,9,15,21},{20,28,31,38,40}),6)" to "10.607253", "FORECAST(1,{1,2},{3,3})" to "#DIV/0!",
        ).mapNotNull { (formula, text) -> all(formula).let { if (it == text) null else "$formula: $it, not $text" } }
        assertEquals("", wrong.joinToString("\n"))
        state.set("H1", "=PERCENTILE.INC(B1:B7,0.5)+AGGREGATE(9,6,B1:B7)+QUARTILE(B1:B7,2)")
        val saved = save(state)
        assertTrue(cellXml(saved, 0, "H1"), ">_xlfn.PERCENTILE.INC(B1:B7,0.5)+_xlfn.AGGREGATE(9,6,B1:B7)+QUARTILE(B1:B7,2)<" in cellXml(saved, 0, "H1"))
    }

    @Test
    fun linesAreFitted() {
        // The offices of Microsoft's page of LINEST, and the sales of that of LOGEST
        val x = listOf("2310,2,2,20,142000", "2333,2,2,12,144000", "2356,3,1.5,33,151000", "2379,3,2,43,150000", "2402,2,3,53,139000", "2425,4,2,23,169000", "2448,2,1.5,99,126000", "2471,2,2,34,142900", "2494,3,3,23,163000", "2517,4,4,55,169000", "2540,2,3,22,149000")
        val offices = x.flatMapIndexed { r, line -> line.split(',').mapIndexed { c, v -> "${"ABCDE"[c]}${r + 1}" to v } }
        val sales = listOf("33100", "47300", "69000", "102000", "150000", "220000").flatMapIndexed { r, v -> listOf("G${r + 1}" to "${r + 11}", "H${r + 1}" to v) }
        val state = open(book(TestSheet("S", false, *(offices + sales).toTypedArray())))
        fun all(formula: String): String {
            state.set("K1", "=$formula")
            return state.all("K1").also { state.set("K1", "") }
        }
        val wrong = listOf(
            "LINEST({1,9,5,7},{0,4,2,3})" to "2,1", "ROUND(LINEST({1;9;5;7},{0;4;2;3}),9)" to "2,1",
            "ROUND(LINEST(E1:E11,A1:D11,TRUE,TRUE),4)" to "-234.2372,2553.2107,12529.7682,27.6414,52317.8305;13.268,530.6692,400.0668,5.4294,12237.3616;0.9967,970.5785,#N/A,#N/A,#N/A;459.7537,6,#N/A,#N/A,#N/A;1732393319,5652135.316,#N/A,#N/A,#N/A",
            // By hand: 17/14, and 21 - 17 * 17 / 14 left over
            "ROUND(LINEST({1,2,4},{1,2,3},FALSE,TRUE),6)" to "1.214286,0;0.112938,#N/A;0.982993,0.422577;115.6,2;20.642857,0.357143",
            "ROUND(LOGEST(H1:H6,G1:G6,TRUE,FALSE),4)" to "1.4633,495.3048", "ROUND(GROWTH(H1:H6,G1:G6,{17;18}),2)" to "320196.72;468536.05",
            "ROUND(TREND({1;9;5;7},{0;4;2;3},{5;6}),9)" to "11;13", "ROUND(TREND({2,4,6}),9)" to "2,4,6", "ROUND(TREND({2,4,6},,{4,5}),9)" to "8,10",
            "ROUND(TREND(E1:E11,A1:D11,{2500,3,2,25}),1)" to "158261.1", "TREND(E1:E11,A1:D11,{1,2})" to "#REF!", "LINEST({1,2,3},{1,2})" to "#REF!", "GROWTH({1,0},{1,2})" to "#NUM!", "LINEST({1,2},{1,\"x\"})" to "#VALUE!",
        ).mapNotNull { (formula, text) -> all(formula).let { if (it == text) null else "$formula: $it, not $text" } }
        assertEquals("", wrong.joinToString("\n"))
        // Which of two columns that say the same is left out is not known.
        assertEquals("=LINEST({1;2;4},{1,2;2,4;3,6})", all("LINEST({1;2;4},{1,2;2,4;3,6})"))
    }

    @Test
    fun functionsOfTextDatesAndInterest() {
        // Mostly the examples on Microsoft's pages
        val state = open(book(TestSheet("S", false, "A1" to "Marcus Aurelius", "A2" to "Little Red Riding Hood's red hood", "A3" to "38733", "A4" to "38719", "B1" to "a-b", "B2" to "c-d")))
        fun all(formula: String): String {
            state.set("A20", "=$formula")
            return state.all("A20").also { state.set("A20", "") }
        }
        val wrong = listOf(
            "NUMBERVALUE(\"2.500,27\",\",\",\".\")" to "2500.27", "NUMBERVALUE(\"3.5%\")" to "0.035", "NUMBERVALUE(\"9%%\")" to "0.0009", "NUMBERVALUE(\"\")" to "0", "NUMBERVALUE(\"1.2.3\")" to "#VALUE!", "NUMBERVALUE(\"1.2,3\")" to "#VALUE!", "NUMBERVALUE(\" 1 234 \")" to "1234",
            "FIXED(1234.567,1)" to "1,234.6", "FIXED(1234.567,-1)" to "1,230", "FIXED(-1234.567,-1,TRUE)" to "-1230", "FIXED(44.332)" to "44.33",
            "DOLLAR(1234.567,2)" to "$1,234.57", "DOLLAR(1234.567,-2)" to "$1,200", "DOLLAR(-1234.567,-2)" to "($1,200)", "DOLLAR(-0.123,4)" to "($0.1230)", "DOLLAR(99.888)" to "$99.89",
            "UNICHAR(66)" to "B", "UNICHAR(32)&\"x\"" to " x", "UNICHAR(0)" to "#VALUE!", "UNICODE(UNICHAR(128512))" to "128512", "UNICODE(\"B\")" to "66", "UNICODE(\"\")" to "#VALUE!",
            "DATEVALUE(\"8/22/2011\")" to "40777", "DATEVALUE(\"22-MAY-2011\")" to "40685", "DATEVALUE(\"2011/02/23\")" to "40597", "DATEVALUE(\"May 22, 2011\")" to "40685", "DATEVALUE(\"2011-02-30\")" to "#VALUE!", "DATEVALUE(\"abc\")" to "#VALUE!", "DATEVALUE(5)" to "#VALUE!",
            "ROUND(TIMEVALUE(\"2:24 AM\"),4)" to "0.1", "ROUND(TIMEVALUE(\"22-Aug-2011 6:35 AM\"),4)" to "0.2743", "TIMEVALUE(\"18:00\")" to "0.75", "TIMEVALUE(\"12:00 am\")" to "0", "TIMEVALUE(\"9:75\")" to "#VALUE!",
            "WEEKNUM(DATE(2012,3,9))" to "10", "WEEKNUM(DATE(2012,3,9),2)" to "11", "ISOWEEKNUM(DATE(2012,3,9))" to "10", "WEEKNUM(DATE(2021,1,1),21)" to "53", "WEEKNUM(DATE(2024,12,30),21)" to "1", "WEEKNUM(1,5)" to "#NUM!",
            "NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,1,31))" to "22", "NETWORKDAYS.INTL(DATE(2006,2,28),DATE(2006,1,31))" to "-21", "NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,2,1),7,{\"2006/1/2\",\"2006/1/16\"})" to "22",
            "NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,2,1),\"0010001\",{\"2006/1/2\",\"2006/1/16\"})" to "20", "NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,1,31),1,A3:A4)" to "20", "NETWORKDAYS.INTL(1,9,\"1111111\")" to "0",
            "WORKDAY.INTL(DATE(2012,1,1),30,0)" to "#NUM!", "WORKDAY.INTL(DATE(2012,1,1),90,11)" to "41013", "TEXT(WORKDAY.INTL(DATE(2012,1,1),30,17),\"m/dd/yyyy\")" to "2/05/2012", "WORKDAY.INTL(1,1,\"1111111\")" to "#VALUE!", "WORKDAY.INTL(1,1,\"x\")" to "#VALUE!",
            "TEXTBEFORE(A2,\"Red\")" to "Little ", "TEXTBEFORE(A2,\"red\",2)" to "#N/A", "TEXTBEFORE(A2,\"red\",-2,1)" to "Little ", "TEXTBEFORE(A2,\"hood\",,1)" to "Little Red Riding ", "TEXTBEFORE(A1,\" \",,,1)" to "Marcus", "TEXTBEFORE(\"Socrates\",\" \",,,0)" to "#N/A", "TEXTBEFORE(\"Socrates\",\" \",,,1)" to "Socrates",
            "TEXTAFTER(A2,\"Red\")" to " Riding Hood's red hood", "TEXTAFTER(A2,\"red\",-2,1)" to " Riding Hood's red hood", "TEXTAFTER(\"Socrates\",\" \",,,1)" to "", "TEXTAFTER(A1,{\"x\",\" \"})" to "Aurelius", "TEXTAFTER(\"a\",\"b\",,,,\"none\")" to "none", "TEXTAFTER(\"a\",\"a\",0)" to "#VALUE!", "TEXTAFTER(\"abc\",\"\")" to "abc", "TEXTBEFORE(\"abc\",\"\")" to "",
            "TEXTBEFORE(B1:B2,\"-\")" to "a;c",
            "TEXTSPLIT(\"Dakota Lennon Sanchez\",\" \")" to "Dakota,Lennon,Sanchez", "TEXTSPLIT(\"1=a;2=b\",\"=\",\";\")" to "1,a;2,b", "TEXTSPLIT(\"Do. Or do not. There is no try. -Anonymous\",\".\")" to "Do, Or do not, There is no try, -Anonymous",
            "TEXTSPLIT(\"a.b-c\",{\".\",\"-\"})" to "a,b,c", "TEXTSPLIT(\"a;b\",,\";\")" to "a;b", "TEXTSPLIT(\"a,b;c\",\",\",\";\")" to "a,b;c,#N/A", "TEXTSPLIT(\"a,b;c\",\",\",\";\",,,\"-\")" to "a,b;c,-", "TEXTSPLIT(\"a,,b\",\",\",,TRUE)" to "a,b", "TEXTSPLIT(\"aXbxc\",\"x\",,,1)" to "a,b,c", "TEXTSPLIT(\"a\",\"\")" to "#VALUE!",
            "ROUND(ACCRINT(39508,39691,39569,0.1,1000,2,0),6)" to "16.666667", "ROUND(ACCRINT(DATE(2008,3,5),39691,39569,0.1,1000,2,0,FALSE),6)" to "15.555556", "ROUND(ACCRINT(DATE(2008,4,5),39691,39569,0.1,1000,2,0,TRUE),6)" to "7.222222",
            // Three whole half years and two months of 30 days
            "ROUND(ACCRINT(DATE(2006,1,15),DATE(2008,1,15),DATE(2007,9,15),0.1,1000,2,0),6)" to "166.666667", "ACCRINT(39508,39691,39508,0.1,1000,2)" to "#NUM!",
            "ROUND(PDURATION(2.5%,2000,2200),2)" to "3.86", "ROUND(PDURATION(0.025/12,1000,1200),1)" to "87.6", "PDURATION(0,1,2)" to "#NUM!", "ROUND(RRI(96,10000,11000),7)" to "0.0009933", "RRI(0,1,2)" to "#NUM!",
        ).mapNotNull { (formula, text) -> all(formula).let { if (it == text) null else "$formula: $it, not $text" } }
        assertEquals("", wrong.joinToString("\n"))
        // In March or in April: that is up to the computer.
        assertEquals("=DATEVALUE(\"3/4/2024\")", all("DATEVALUE(\"3/4/2024\")"))
        state.set("C1", "=TEXTSPLIT(A1,\" \")&UNICHAR(66)")
        val saved = save(state)
        assertTrue(cellXml(saved, 0, "C1"), ">_xlfn.TEXTSPLIT(A1,\" \")&amp;_xlfn.UNICHAR(66)<" in cellXml(saved, 0, "C1"))
    }

    @Test
    fun arraysArePutTogetherAndCut() {
        // As on Microsoft's pages of these functions
        val state = open(
            book(
                TestSheet(
                    "S", false, "A1" to "Ben", "B1" to "Peter", "C1" to "Mary", "D1" to "Sam", "A2" to "John", "B2" to "Hillary", "C2" to "Jenny", "D2" to "James", "A3" to "Agnes", "B3" to "Harry", "C3" to "Felicity",
                    "F1" to "1", "G1" to "2", "H1" to "3", "F2" to "4", "G2" to "5", "H2" to "6", "F3" to "7", "G3" to "8", "H3" to "9",
                ),
            ),
        )
        fun all(formula: String): String {
            state.set("A20", "=$formula")
            return state.all("A20").also { state.set("A20", "") }
        }
        val wrong = listOf(
            "XMATCH(4,{5,4,3,2,1})" to "2", "XMATCH(4.5,{5,4,3,2,1},1)" to "1", "XMATCH(4.5,{5,4,3,2,1},-1)" to "2", "XMATCH(\"h*\",B1:B3,2)" to "2", "XMATCH(\"h*\",B1:B3,2,-1)" to "3", "XMATCH(9,F1:H1)" to "#N/A",
            "XMATCH(1,F1:H3)" to "#VALUE!", "INDEX(F1:H3,XMATCH(4,F1:F3),XMATCH(3,F1:H1))" to "6", "XMATCH({3;1},F1:H1)" to "3;1", "XMATCH(1,F1:H1,5)" to "#VALUE!",
            "TOCOL(A1:D3)" to "Ben;Peter;Mary;Sam;John;Hillary;Jenny;James;Agnes;Harry;Felicity;0", "TOCOL(A1:D3,1)" to "Ben;Peter;Mary;Sam;John;Hillary;Jenny;James;Agnes;Harry;Felicity",
            "TOCOL(A1:D3,1,TRUE)" to "Ben;John;Agnes;Peter;Hillary;Harry;Mary;Jenny;Felicity;Sam;James", "TOROW(F1:G2)" to "1,2,4,5", "TOCOL({1,#N/A,3},2)" to "1;3", "TOCOL(Z1:Z3,1)" to "#CALC!", "TOCOL(F:G,1)" to "1;2;4;5;7;8", "TOROW(F1:G2,4)" to "#VALUE!",
            "TAKE(F1:H3,2)" to "1,2,3;4,5,6", "TAKE(F1:H3,,2)" to "1,2;4,5;7,8", "TAKE(F1:H3,-2)" to "4,5,6;7,8,9", "TAKE(F1:H3,2,2)" to "1,2;4,5", "TAKE(F1:H3,9,-1)" to "3;6;9", "TAKE(F1:H3,0)" to "#CALC!", "ROW(TAKE(F1:H3,-1,1))" to "3",
            "DROP(F1:H3,2)" to "7,8,9", "DROP(F1:H3,,2)" to "3;6;9", "DROP(F1:H3,-2)" to "1,2,3", "DROP(F1:H3,2,2)" to "9", "DROP(F1:H3,3)" to "#CALC!", "DROP(F1:H3*2,1,-1)" to "8,10;14,16", "TAKE(F:F,2)" to "1;4",
            "CHOOSECOLS(F1:H2,1,3,3,1)" to "1,3,3,1;4,6,6,4", "CHOOSECOLS(F1:H2,-1,-2)" to "3,2;6,5", "CHOOSEROWS(F1:H3,{3,1})" to "7,8,9;1,2,3", "CHOOSEROWS(F1:H3,-1)" to "7,8,9", "CHOOSECOLS(F1:H2,4)" to "#VALUE!", "CHOOSEROWS(F1:H2,0)" to "#VALUE!",
            "WRAPROWS({\"A\",\"B\",\"C\",\"D\",\"E\",\"F\",\"G\"},3)" to "A,B,C;D,E,F;G,#N/A,#N/A", "WRAPROWS({1,2,3,4,5},3,\"x\")" to "1,2,3;4,5,x", "WRAPCOLS({\"A\",\"B\",\"C\",\"D\",\"E\",\"F\",\"G\"},3)" to "A,D,G;B,E,#N/A;C,F,#N/A",
            "WRAPROWS(F1:H2,2)" to "#VALUE!", "WRAPROWS(F1:H1,0)" to "#NUM!", "WRAPROWS(F1:H1,4,0)" to "1,2,3,0",
            "EXPAND(F1:G2,3,3)" to "1,2,#N/A;4,5,#N/A;#N/A,#N/A,#N/A", "EXPAND(F1:G2,3,3,\"-\")" to "1,2,-;4,5,-;-,-,-", "EXPAND(F1:G2,,3,0)" to "1,2,0;4,5,0", "EXPAND(F1:G2,1)" to "#VALUE!",
            "VSTACK(F1:H1,F3:H3)" to "1,2,3;7,8,9", "VSTACK(F1:G1,F3:H3,\"x\")" to "1,2,#N/A;7,8,9;x,#N/A,#N/A", "HSTACK(F1:G2,H3)" to "1,2,9;4,5,#N/A", "IFERROR(HSTACK(F1:G2,H3),\"\")" to "1,2,9;4,5,", "VSTACK(1/0,2)" to "#DIV/0!;2",
            "SORT(UNIQUE(VSTACK(F1:F3,F1:F2)),,-1)" to "7;4;1", "SUM(TAKE(SORT(TOCOL(F1:H3),,-1),3))" to "24", "BYROW(F1:H3,TAKE)" to "#VALUE!",
        ).mapNotNull { (formula, text) -> all(formula).let { if (it == text) null else "$formula: $it, not $text" } }
        assertEquals("", wrong.joinToString("\n"))

        state.set("A10", "=VSTACK(F1:H1,TAKE(F1:H3,-1))")
        state.set("F1", "10")
        assertEquals("10,2,3;7,8,9", state.all("A10"))
        val saved = save(state)
        assertTrue(cellXml(saved, 0, "A10"), "ref=\"A10:C11\"" in cellXml(saved, 0, "A10") && ">_xlfn.VSTACK(F1:H1,_xlfn.TAKE(F1:H3,-1))<" in cellXml(saved, 0, "A10"))
        open(saved).let {
            it.set("G3", "0")
            assertEquals("10,2,3;7,0,9", it.all("A10"))
        }
        // Too many values: none is made up.
        state.set("L1", "=VSTACK(A:A,B:B)")
        assertEquals("=VSTACK(A:A,B:B)", state.show("L1"))
    }

    @Test
    fun namesOfFunctionsStandForLambdas() {
        val file = book(
            TestSheet("S", false, "A1" to "1", "B1" to "2", "C1" to "3", "A2" to "4", "B2" to "5", "C2" to "6", "A5" to "=_xlfn.BYROW(A1:C2,_xleta.SUM)|9", "F1" to "x"),
            names = """<definedName name="MAX">S!${'$'}A${'$'}1</definedName>""",
        )
        val state = open(file)
        fun all(formula: String): String {
            state.set("A20", "=$formula")
            return state.all("A20").also { state.set("A20", "") }
        }
        val wrong = listOf(
            // Exceljet and Microsoft: BYROW(A1:C2,SUM) is BYROW(A1:C2,LAMBDA(x,SUM(x)))
            "BYROW(A1:C2,SUM)" to "6;15", "BYCOL(A1:C2,average)" to "2.5,3.5,4.5", "SCAN(0,A1:C1,SUM)" to "1,3,6", "REDUCE(1,A1:C1,PRODUCT)" to "6", "MAP(A1:C1,A2:C2,POWER)" to "1,32,729",
            "LET(f,SUM,f(A1:C2))" to "21", "LET(f,IF(A1=1,MIN,SUM),f(A2:C2))" to "4", "LAMBDA(f,f(A1:C2))(COUNT)" to "6", "SUM(BYROW(A1:C2,SUM))" to "21", "MAP(F1,UPPER)" to "X",
            // As many values as the function does not take, none at all, and a function that is not called
            "BYROW(A1:C2,LARGE)" to "#VALUE!", "SUM" to "#CALC!", "BYROW(A1:C2,SUMX)" to "#NAME?",
            // MAX is a name here, for a cell.
            "BYROW(A1:C2,MAX)" to "#VALUE!",
        ).mapNotNull { (formula, text) -> all(formula).let { if (it == text) null else "$formula: $it, not $text" } }
        assertEquals("", wrong.joinToString("\n"))

        assertEquals("=BYROW(A1:C2,SUM)", state.raw("A5"))
        state.set("A1", "11")
        assertEquals("16", state.show("A5"))
        state.set("D1", "=LET(sum,B1,g,CONCAT,g(sum,C1))&\"SUM\"")
        state.set("D2", "=BYROW(A1:C2,MAX)")
        state.set("D3", "=BYROW(A1:C2,min)")
        state.insertRow(0, 0)
        val saved = save(state)
        fun has(ref: String, text: String) = assertTrue(cellXml(saved, 0, ref), ">$text<" in cellXml(saved, 0, ref))
        has("A6", "_xlfn.BYROW(A2:C3,_xleta.SUM)")
        has("D2", "_xlfn.LET(_xlpm.sum,B2,_xlpm.g,_xleta.CONCAT,_xlpm.g(_xlpm.sum,C2))&amp;\"SUM\"")
        has("D3", "_xlfn.BYROW(A2:C3,MAX)")
        has("D4", "_xlfn.BYROW(A2:C3,_xleta.MIN)")
        val again = open(saved)
        assertEquals("=LET(sum,B2,g,CONCAT,g(sum,C2))&\"SUM\"", again.raw("D2"))
        assertEquals("23SUM", again.show("D2"))
        again.set("A2", "1")
        assertEquals("6", again.show("A6"))
    }

    @Test
    fun lambdaIsCalledForEachValue() {
        // The sample data of Microsoft's pages is 1 to 6 in A1:C2.
        val state = open(
            book(
                TestSheet(
                    "S", false, "A1" to "1", "B1" to "2", "C1" to "3", "A2" to "4", "B2" to "5", "C2" to "6",
                    "E1" to "Large", "F1" to "Red", "E2" to "Large", "F2" to "Blue", "E3" to "Small", "F3" to "Red", "G1" to "a", "H1" to "b", "G2" to "c", "H2" to "d", "J3" to "7",
                ),
                names = lambdaNames,
            ),
        )
        fun all(formula: String): String {
            state.set("A20", "=$formula")
            return state.all("A20").also { state.set("A20", "") }
        }
        val wrong = listOf(
            // Microsoft's examples
            "MAP(A1:C2, LAMBDA(a, IF(a>4,a*a,a)))" to "1,2,3;4,25,36", "REDUCE(, A1:C2, LAMBDA(a,b,a+b^2))" to "91", "REDUCE(1,A1:C2,LAMBDA(a,b,IF(b>4,a*b,a)))" to "30",
            "REDUCE(0,A1:C2,LAMBDA(a,n,IF(ISEVEN(n),1+a, a)))" to "3", "SCAN(1, A1:C2, LAMBDA(a,b,a*b))" to "1,2,6;24,120,720", "SCAN(\"\",G1:H2,LAMBDA(a,b,a&b))" to "a,ab;abc,abcd",
            "BYROW(A1:C2, LAMBDA(array, MAX(array)))" to "3;6", "BYROW(A1:C2, LAMBDA(array, SUMSQ(array)))" to "14;77", "BYCOL(A1:C2, LAMBDA(array, MAX(array)))" to "4,5,6",
            "BYCOL(A1:C2,LAMBDA(array,SUMSQ(array)))" to "17,29,45", "MAKEARRAY(3,3,LAMBDA(r,c,r*c))" to "1,2,3;2,4,6;3,6,9",
            "FILTER(E1:F3,MAP(E1:E3,F1:F3,LAMBDA(s,c,AND(s=\"Large\",c=\"Red\"))))" to "Large,Red",
            // A first value left out, blank or an error
            "SCAN(,A1:C1,LAMBDA(a,b,a+b))" to "1,3,6", "REDUCE(10,A1:C2,LAMBDA(a,b,a+b))" to "31", "REDUCE(I1,A1:C1,LAMBDA(a,b,a+b))" to "6", "REDUCE(1/0,A1:C1,LAMBDA(a,b,b))" to "3",
            // Of several arrays the shorter ones have no more values
            "MAP(A1:C1,A2:B2,LAMBDA(a,b,a+b))" to "5,7,#N/A", "MAP({1,2;3,4},LAMBDA(x,x+0.5))" to "1.5,2.5;3.5,4.5", "MAP(5,LAMBDA(x,x+1))" to "6",
            // What is given stays a reference, a blank cell blank
            "MAP(A1:C2,LAMBDA(x,ROW(x)*10+COLUMN(x)))" to "11,12,13;21,22,23", "BYROW(A1:C2,LAMBDA(x,SUM(INDEX(x,1):INDEX(x,2))))" to "3;9", "MAP(A1:A3,LAMBDA(x,ISBLANK(x)))" to "FALSE;FALSE;TRUE",
            "BYROW(A1:C2*2,LAMBDA(x,SUM(x)))" to "12;30",
            // Named LAMBDAs, and LAMBDAs that call for more
            "MAP(A1:C1,Fact2)" to "1,2,6", "LET(f,LAMBDA(x,x*3),MAP(A1:C1,f))" to "3,6,9", "MAP(A1:B1,LAMBDA(x,SUM(MAP(A2:C2,LAMBDA(y,x*y)))))" to "15,30", "SUM(MAP(A1:C2,LAMBDA(x,x)))" to "21",
            "REDUCE(0,A1:C1,LAMBDA(a,b,A1:C1+a))" to "3,6,9",
            // Errors
            "MAP(A1:C2,LAMBDA(a,b,a))" to "#VALUE!", "MAP(A1:C2,5)" to "#VALUE!", "BYROW(A1:C2,A1)" to "#VALUE!", "MAKEARRAY(0,1,LAMBDA(r,c,1))" to "#VALUE!", "MAKEARRAY(\"x\",1,LAMBDA(r,c,1))" to "#VALUE!",
            "MAKEARRAY(2,2,LAMBDA(r,1))" to "#VALUE!", "BYROW(A1:C2,LAMBDA(x,x))" to "#CALC!;#CALC!", "BYCOL(A1:C2,LAMBDA(x,x*2))" to "#CALC!,#CALC!,#CALC!", "MAP(A1:B1,LAMBDA(x,A1:C1))" to "#CALC!,#CALC!",
            "MAP(A1:B1,LAMBDA(x,LAMBDA(y,y)))" to "#CALC!,#CALC!", "SCAN(0,A1:B1,LAMBDA(a,b,A1:C1))" to "#CALC!,#CALC!", "MAP(A1:C1,LAMBDA(x,1/(x-2)))" to "-1,#DIV/0!,1",
        ).mapNotNull { (formula, text) -> all(formula).let { if (it == text) null else "$formula: $it, not $text" } }
        assertEquals("", wrong.joinToString("\n"))

        state.set("A10", "=BYROW(A1:C2,LAMBDA(x,SUM(x)))")
        state.set("B1", "12")
        assertEquals("16;15", state.all("A10"))
        // Too many calls: no value is made up, and it does not take long.
        val start = System.nanoTime()
        state.set("L1", "=REDUCE(0,A:J,LAMBDA(a,b,a+b))")
        state.set("L2", "=MAKEARRAY(1000,1000,LAMBDA(r,c,r))")
        assertEquals(listOf("=REDUCE(0,A:J,LAMBDA(a,b,a+b))", "=MAKEARRAY(1000,1000,LAMBDA(r,c,r))"), listOf("L1", "L2").map { state.show(it) })
        state.set("L3", "=SUM(MAKEARRAY(400,500,LAMBDA(r,c,1)))")
        assertEquals("200000", state.show("L3"))
        assertTrue((System.nanoTime() - start) / 1e9 < 10)

        val saved = save(state)
        assertTrue(cellXml(saved, 0, "A10"), "ref=\"A10:A11\"" in cellXml(saved, 0, "A10") && ">_xlfn.BYROW(A1:C2,_xlfn.LAMBDA(_xlpm.x,SUM(_xlpm.x)))<" in cellXml(saved, 0, "A10"))
        assertEquals("16;15", open(saved).all("A10"))
        saved.copyTo(File(File("build/formula").apply { mkdirs() }, "map.xlsx"), overwrite = true)
    }

    // ------------------------------------------------------------------ arrays

    /** As Excel writes it, but with another kind of metadata first: formulas that spill have cm="2". */
    private val metadata = """<metadata><metadataTypes count="2"><metadataType name="XLMDX"/><metadataType name="XLDAPR" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk/></futureMetadata><cellMetadata count="2"><bk><rc t="1" v="0"/></bk><bk><rc t="2" v="0"/></bk></cellMetadata></metadata>"""

    /** All that the array formula in or over a cell fills, or the cell itself. */
    private fun OfficeEditState.all(ref: String, sheet: Int = 0): String {
        val (r, c) = at(ref)
        val a = arrayAt(sheet, r, c) ?: return show(ref, sheet)
        return (a.firstRow..a.lastRow).joinToString(";") { row -> (a.firstCol..a.lastCol).joinToString(",") { (document as Workbook).sheets[sheet].cell(row, it)?.text ?: "" } }
    }

    private fun OfficeEditState.sheetText(sheet: Int = 0) = (document as Workbook).sheets[sheet].let { s -> (0 until 30).joinToString("\n") { r -> (0 until 12).joinToString("|") { s.cell(r, it)?.text ?: "" } } }

    @Test
    fun arraysHaveTheValuesExcelGives() {
        val state = open(book(TestSheet("S", false, *data)))
        val wrong = listOf(
            "FILTER(A1:B5,B1:B5>25)" to "Táo đỏ,30;Bưởi,40;táo,50", "FILTER(A1:B5,B1:B5>99,\"không\")" to "không", "FILTER(A1:B5,B1:B5>99)" to "#CALC!", "FILTER(A1:C2,{1,0,1})" to "Táo,1.5;Cam,2.5",
            "FILTER(A1:B5,B1:B4>1)" to "#VALUE!", "FILTER(B:B,B:B>30)" to "40;50", "SUM(FILTER(B1:B5,A1:A5=\"táo\"))" to "60",
            "SORT(A1:A5)" to "Bưởi;Cam;Táo;táo;Táo đỏ", "SORT(A1:B5,2,-1)" to "táo,50;Bưởi,40;Táo đỏ,30;Cam,20;Táo,10", "SORT(E1:E4)" to "12;FALSE;TRUE;0", "SORT(E1:E4,,-1)" to "TRUE;FALSE;12;0",
            "SORT(B1:D1,1,-1,TRUE)" to "45292,10,1.5", "SORT(B1:B5,2)" to "#VALUE!", "SORT(A1:B5,{1,2},{1,-1})" to "Bưởi,40;Cam,20;táo,50;Táo,10;Táo đỏ,30",
            "SORTBY(A1:A5,C1:C5,-1)" to "táo;Bưởi;Táo đỏ;Cam;Táo", "SORTBY(A1:A2,B1:B3)" to "#VALUE!", "SORTBY(A1:B5,A1:A5,1,B1:B5,-1)" to "Bưởi,40;Cam,20;táo,50;Táo,10;Táo đỏ,30",
            "UNIQUE(A1:A5)" to "Táo;Cam;Táo đỏ;Bưởi", "UNIQUE(A1:A5,,TRUE)" to "Cam;Táo đỏ;Bưởi", "UNIQUE({1,1,2},TRUE)" to "1,2", "UNIQUE({1;1},,TRUE)" to "#CALC!",
            "SEQUENCE(2,3)" to "1,2,3;4,5,6", "SEQUENCE(3,,10,-5)" to "10;5;0", "SEQUENCE(0)" to "#CALC!", "SEQUENCE(-1)" to "#VALUE!", "SUM(SEQUENCE(100))" to "5050",
            "TRANSPOSE(A1:B2)" to "Táo,Cam;10,20", "TRANSPOSE(Z1:Z2)" to "0,0", "ROWS(RANDARRAY(3,2))" to "3", "SUM(--(RANDARRAY(5,5,1,3,TRUE)>3))" to "0",
            "A1:A2" to "Táo;Cam", "{1,2;3,4}" to "1,2;3,4", "B1:B3*{1,2}" to "10,20;20,40;30,60", "B1:B3*C1:C2" to "15;50;#N/A", "-B1:B2" to "-10;-20", "@B1:B5" to "10", "SUM(@B1:B5,1)" to "11", "@A1:A5&\"!\"" to "Táo!",
            "IF(B1:B3>15,A1:A3,\"-\")" to "-;Cam;Táo đỏ", "LEN(A1:A3)" to "3;3;6", "MAX(LEN(A1:A5))" to "6", "IFERROR(1/(B1:B3-10),\"x\")" to "x;0.1;0.05", "IFERROR(1/(B1:B2-10),C1:C2)" to "1.5;0.1",
            "COUNTIF(A1:A5,A1:A5)" to "2;1;1;1;2", "SUM(1/COUNTIF(A1:A5,A1:A5))" to "4", "SUMPRODUCT(1/COUNTIF(A1:A5,A1:A5))" to "4", "SUMIF(A1:A5,{\"táo\",\"cam\"},B1:B5)" to "60,20",
            "VLOOKUP({\"cam\";\"x\"},A1:B5,2,0)" to "20;#N/A", "VLOOKUP(\"cam\",A1:C5,{2,3},0)" to "20,2.5", "MATCH({20;30},B1:B5,0)" to "2;3", "XLOOKUP(\"cam\",A1:A5,B1:C5)" to "20,2.5",
            "INDEX(A1:C5,2,0)" to "Cam,20,2.5", "INDEX(A1:C5,{1;3},2)" to "10;30", "INDEX(SORT(B1:B5,,-1),2)" to "40", "LARGE(B1:B5,{1,2})" to "50,40", "SUM(LARGE(B1:B5,{1,2,3}))" to "120",
            "SWITCH(B1:B2,10,\"x\",\"y\")" to "x;y", "CHOOSE({2,1},\"a\",\"b\")" to "b,a", "CHOOSE({1,2},B1:B2,C1:C2)" to "10,1.5;20,2.5", "IFS(B1:B2>15,\"lớn\",TRUE,\"nhỏ\")" to "nhỏ;lớn",
            "ROW(A2:A4)" to "2;3;4", "OFFSET(B1,1,0,2,2)" to "20,2.5;30,3.5", "INDIRECT(\"A1:A2\")" to "Táo;Cam", "TEXTJOIN(\",\",TRUE,SORT(B1:B5,,-1))" to "50,40,30,20,10", "SUM((A1:A5=\"táo\")*B1:B5)" to "60",
        ).mapNotNull { (formula, text) ->
            state.set("K1", "=$formula")
            assertEquals("=$formula", state.raw("K1"))
            state.all("K1").let { if (it == text) null else "$formula: $it, not $text" }
        }
        assertEquals("", wrong.joinToString("\n"))
        state.set("K1", "")
        assertEquals("", state.show("K2"))
    }

    @Test
    fun arraysGrowShrinkAndAreBlocked() {
        val state = open(book(TestSheet("S", false, *data, "J1" to "=SUM(B1:B2)|30"), TestSheet("Khác", false, "A1" to "1")))
        state.set("H1", "=FILTER(A1:B5,B1:B5>=G1)")
        state.set("K1", "=SUM(H1#)")
        state.set("K2", "=ROWS(H1#)&COUNTA(H1:H9)")
        state.set("A2", "=SORT(S!H1#,2,-1)", 1)
        assertEquals("táo,50", state.all("H1"))
        assertEquals(listOf("50", "11"), listOf("K1", "K2").map { state.show(it) })
        state.set("G1", "30")
        assertEquals("Táo đỏ,30;Bưởi,40;táo,50", state.all("I3"))
        assertEquals(listOf("120", "33"), listOf("K1", "K2").map { state.show(it) })
        assertEquals("táo,50;Bưởi,40;Táo đỏ,30", state.all("A2", 1))
        assertEquals(listOf("=FILTER(A1:B5,B1:B5>=G1)", "=SUM(H1#)", "=SORT(S!H1#,2,-1)"), listOf(state.raw("I3"), state.raw("K1"), state.raw("B4", 1)))
        // Only the first cell can be edited.
        for (ref in listOf("I1", "H2", "I3")) for (text in listOf("5", "", "=1")) assertFalse(state.set(ref, text))
        assertFalse(state.mergeCells(0, CellRange(2, 7, 3, 7)))
        state.set("G1", "40")
        assertEquals(listOf("90", "22", ""), listOf("K1", "K2", "H3").map { state.show(it) })
        assertEquals("táo,50;Bưởi,40", state.all("A2", 1))
        // A value in the way, which can be taken out again.
        state.set("H3", "x")
        assertEquals("Bưởi,40;táo,50", state.all("H1"))
        state.set("G1", "20")
        assertEquals(listOf("#SPILL!", "x", "", "#SPILL!", "#SPILL!"), listOf("H1", "H3", "I1", "K1", "A2").mapIndexed { i, x -> state.show(x, if (i == 4) 1 else 0) })
        state.set("H3", "")
        assertEquals("Cam,20;Táo đỏ,30;Bưởi,40;táo,50", state.all("H1"))
        assertEquals("140", state.show("K1"))
        repeat(2) { state.undo() }
        assertEquals("Bưởi,40;táo,50", state.all("H1"))
        state.redo()
        assertEquals("#SPILL!", state.show("H1"))
        state.redo()
        assertEquals("Cam,20;Táo đỏ,30;Bưởi,40;táo,50", state.all("H1"))
        // Merged cells and the edge of the sheet are in the way too.
        state.set("G1", "50")
        assertTrue(state.mergeCells(0, CellRange(1, 7, 2, 7)))
        state.set("G1", "40")
        assertEquals("#SPILL!", state.show("H1"))
        assertTrue(state.unmergeCells(0, CellRange(1, 7, 1, 7)))
        assertEquals("Bưởi,40;táo,50", state.all("H1"))
        state.set("XFD1", "={1,2}")
        assertEquals("#SPILL!", state.show("XFD1"))
        // Two arrays: the later one gives way.
        state.set("G3", "={1,2;3,4}")
        assertEquals("1,2;3,4", state.all("G3"))
        state.set("G1", "30")
        assertEquals("#SPILL!", state.show("H1"))
        state.set("G3", "")
        assertEquals("Táo đỏ,30;Bưởi,40;táo,50", state.all("H1"))
        // Without the formula the cells are free.
        state.set("H1", "")
        assertEquals(listOf("", "", "#REF!"), listOf("H2", "I3", "K1").map { state.show(it) })
        assertTrue(state.set("I3", "5"))
        while (state.canUndo) state.undo()
        assertEquals(listOf("", "", "30"), listOf("H1", "H2", "J1").map { state.show(it) })
    }

    @Test
    fun arraysAreSavedAsExcelDoes() {
        for (streamFrom in listOf(0L, Long.MAX_VALUE)) for (with in listOf("", metadata)) {
            val cm = if (with.isEmpty()) 1 else 2
            val state = open(book(TestSheet("S", false, *data, "H3" to " s=\"0\"><v>7</v>"), metadata = with), streamFrom)
            state.set("H3", "")
            state.set("H1", "=FILTER(A1:B5,B1:B5>25)")
            state.set("K1", "=SUM(H1#)+@B1:B5")
            state.set("K2", "=SUM(B1:B5)")
            state.set("L1", "=SORT(UNIQUE(A1:A5))")
            state.set("H8", "={1;2;3}")
            state.set("H9", "")
            state.set("G9", "={1,2}")
            val saved = save(state)
            assertEquals("""<c r="H1" cm="$cm" t="str"><f ref="H1:I3" t="array">_xlfn._xlws.FILTER(A1:B5,B1:B5&gt;25)</f><v>Táo đỏ</v></c>""", sorted(cellXml(saved, 0, "H1")).replace("""<f t="array" ref="H1:I3">""", """<f ref="H1:I3" t="array">"""))
            assertEquals("""<c r="I3"><v>50</v></c>""", cellXml(saved, 0, "I3").replace(" s=\"0\"", ""))
            assertTrue(cellXml(saved, 0, "H3"), " t=\"str\"" in cellXml(saved, 0, "H3") && "<f" !in cellXml(saved, 0, "H3"))
            assertTrue(cellXml(saved, 0, "K1"), "<f>SUM(_xlfn.ANCHORARRAY(H1))+_xlfn.SINGLE(B1:B5)</f><v>130</v>" in cellXml(saved, 0, "K1"))
            assertTrue(cellXml(saved, 0, "K2"), "<f>SUM(B1:B5)</f>" in cellXml(saved, 0, "K2"))
            assertTrue(cellXml(saved, 0, "L1"), ">_xlfn._xlws.SORT(_xlfn.UNIQUE(A1:A5))<" in cellXml(saved, 0, "L1"))
            assertTrue(cellXml(saved, 0, "G9"), " t=\"e\"" in cellXml(saved, 0, "G9") && "ref=\"G9\"" in cellXml(saved, 0, "G9") && "<v>#VALUE!</v>" in cellXml(saved, 0, "G9"))
            assertEquals(1, Regex("sheetMetadata\"").findAll(part(saved, "xl/_rels/workbook.xml.rels")).count())
            assertEquals(1, Regex("/xl/metadata.xml").findAll(part(saved, "[Content_Types].xml")).count())
            assertEquals(1, Regex("<metadataType [^>]*XLDAPR").findAll(part(saved, "xl/metadata.xml")).count())

            val again = open(saved, streamFrom)
            assertEquals("Táo đỏ,30;Bưởi,40;táo,50", again.all("I2"))
            assertEquals(listOf("=FILTER(A1:B5,B1:B5>25)", "=SUM(H1#)+@B1:B5", "=SORT(UNIQUE(A1:A5))"), listOf("H2", "K1", "L1").map { again.raw(it) })
            assertFalse(again.set("H2", "1"))
            again.set("H10", "")
            again.set("B1", "35")
            assertEquals("Táo,35;Táo đỏ,30;Bưởi,40;táo,50", again.all("H1"))
            assertEquals("190", again.show("K1"))
            again.set("B1", "1")
            again.set("B3", "1")
            assertEquals("Bưởi,40;táo,50", again.all("H1"))
            assertEquals("", again.show("H3"))
            val third = save(again)
            assertTrue(cellXml(third, 0, "H1"), "ref=\"H1:I2\"" in cellXml(third, 0, "H1") && "cm=\"$cm\"" in cellXml(third, 0, "H1"))
            assertFalse(cellXml(third, 0, "H3"), "<v>" in cellXml(third, 0, "H3"))
            assertEquals("Bưởi,40;táo,50", open(third).all("H1"))
            repeat(3) { again.undo() }
            assertEquals("Táo đỏ,30;Bưởi,40;táo,50", again.all("H1"))
        }
    }

    private fun sorted(cell: String): String = Regex("^<c ([^>]*)>").replace(cell) { m -> "<c " + Regex("""(\w+)="[^"]*"""").findAll(m.groupValues[1]).map { it.value }.sortedBy { listOf("r", "cm", "t").indexOf(it.substringBefore('=')) }.joinToString(" ") + ">" }

    @Test
    fun spilledErrorsOfTheFileAreTriedAgain() {
        // Files have #VALUE! for #SPILL!.
        val state = open(
            book(TestSheet("S", false, "A1" to "1", "A2" to "2", "C1" to " cm=\"2\" t=\"e\" vm=\"1\"><f t=\"array\" ref=\"C1\">A1:A2*2</f><v>#VALUE!</v>", "C2" to "x"), metadata = metadata),
        )
        state.set("E1", "1")
        assertEquals("#SPILL!", state.show("C1"))
        state.set("C2", "")
        assertEquals("2;4", state.all("C1"))
        assertFalse("vm=" in cellXml(save(state), 0, "C1"))
    }

    @Test
    fun arraysOfAGivenRangeKeepIt() {
        for (streamFrom in listOf(0L, Long.MAX_VALUE)) {
            val state = open(
                book(
                    TestSheet(
                        "S", false, "A1" to "1", "A2" to "2", "A3" to "3", "A4" to "4", "C1" to "><f t=\"array\" ref=\"C1:C4\">A1:A3*2</f><v>2</v>", "C2" to "4", "C3" to "6", "C4" to " t=\"e\"><v>#N/A</v>",
                        "E1" to "><f t=\"array\" ref=\"E1:F2\">TRANSPOSE(A1:A2)</f><v>1</v>", "F1" to "2", "E2" to "1", "F2" to "2", "H1" to "=SUM(C1:C3)|12", "H2" to "=SUM(E1#)|0",
                    ),
                ),
                streamFrom,
            )
            state.set("A1", "10")
            assertEquals(listOf("20;4;6;#N/A", "10,2;10,2", "30"), listOf("C2", "F2", "H1").map { state.all(it) })
            for ((ref, text) in listOf("C2" to "1", "C2" to "", "C1" to "5", "C1" to "chữ", "F2" to "=1")) assertFalse(state.set(ref, text))
            // Rows cannot come between its cells, but can move them.
            assertFalse(state.insertRow(0, 1))
            assertFalse(state.deleteRow(0, 0))
            assertFalse(state.mergeCells(0, CellRange(0, 1, 0, 2)))
            assertTrue(state.insertRow(0, 0))
            assertEquals(listOf("20;4;6;#N/A", "10,2;10,2", "30"), listOf("C3", "F3", "H2").map { state.all(it) })
            assertTrue(state.set("C2", "=A2:A4+1"))
            assertEquals("11;3;4;#N/A", state.all("C2"))
            val saved = save(state)
            assertTrue(cellXml(saved, 0, "C2"), "ref=\"C2:C5\"" in cellXml(saved, 0, "C2") && " t=\"array\"" in cellXml(saved, 0, "C2") && ">A2:A4+1</f><v>11</v>" in cellXml(saved, 0, "C2") && "cm=" !in cellXml(saved, 0, "C2"))
            assertTrue(cellXml(saved, 0, "E2"), "ref=\"E2:F3\"" in cellXml(saved, 0, "E2") && ">TRANSPOSE(A2:A3)</f><v>10</v>" in cellXml(saved, 0, "E2"))
            assertEquals(listOf("11;3;4;#N/A", "10,2;10,2"), open(saved).let { s -> listOf("C2", "E2").map { s.all(it) } })
            // Clearing the first cell clears all.
            assertTrue(state.set("C2", ""))
            assertEquals(listOf("", "", "", ""), listOf("C2", "C3", "C4", "C5").map { state.show(it) })
            assertTrue(state.set("C3", "9"))
            assertEquals("9", open(save(state)).show("C3"))
            repeat(2) { state.undo() }
            assertEquals("11;3;4;#N/A", state.all("C2"))
            repeat(2) { state.undo() }
            assertEquals("20;4;6;#N/A", state.all("C1"))
            state.undo()
            assertEquals("2;4;6;#N/A", state.all("C1"))
        }
    }

    @Test
    fun rowsMoveSpilledArrays() {
        val state = open(book(TestSheet("S", false, "A1" to "1", "A2" to "2", "A3" to "3", "A6" to "6")))
        state.set("C2", "=A1:A3*10")
        state.set("E1", "=SUM(C2#)")
        assertEquals("10;20;30", state.all("C2"))
        // Inside it: the array stays together, now of four cells.
        state.insertRow(0, 2)
        assertEquals("10;20;0;30", state.all("C2"))
        state.set("A3", "5")
        assertEquals("110", state.show("E1"))
        state.insertRow(0, 0)
        assertEquals("10;20;50;30", state.all("C3"))
        assertEquals("=SUM(C3#)", state.raw("E2"))
        state.deleteRow(0, 3)
        assertEquals("10;20;30", state.all("C3"))
        // The row of the formula itself.
        state.deleteRow(0, 2)
        assertEquals(listOf("", "", ""), listOf("C2", "C3", "C4").map { state.show(it) })
        assertEquals("#REF!", state.show("E2"))
        state.undo()
        assertEquals("10;20;30", state.all("C3"))
        val saved = save(state)
        assertTrue(part(saved, "xl/worksheets/sheet0.xml"), "ref=\"C3:C5\"" in cellXml(saved, 0, "C3"))
        assertEquals("60", open(saved).show("E2"))
        while (state.canUndo) state.undo()
        assertEquals("", state.show("C2"))
        // Past the last row of the sheet.
        state.set("H5", "=SEQUENCE(9)")
        assertEquals("9", state.show("H13"))
        assertEquals("9", open(save(state)).show("H13"))
    }

    @Test
    fun arraysThatGoRoundInCircles() {
        val state = open(book(TestSheet("S", false, "A1" to "1", "A2" to "2", "A3" to "3")))
        state.set("A5", "=A1:A5*2")
        assertEquals("#REF!", state.show("A5"))
        state.set("A5", "")
        state.set("C1", "=A1:A3*SUM(C5:C9)")
        state.set("C4", "=SEQUENCE(3)")
        assertEquals("5,10,15".replace(',', ';'), state.all("C1"))
        // Each fills what the other reads.
        state.set("E1", "=SEQUENCE(IF(G3=\"\",3,2))")
        state.set("G1", "=SEQUENCE(IF(E3=\"\",3,2))")
        val text = state.sheetText()
        assertEquals(text, state.show("E1").let { state.sheetText() })
        state.set("E1", "=SEQUENCE(IF(G3=\"\",3,2))")
        state.set("G1", "=SEQUENCE(IF(E3=\"\",2,3))")
        assertTrue(state.sheetText(), "#REF!" in state.sheetText())
        state.set("G1", "2")
        assertEquals("1;2;3", state.all("E1"))
        // A chain of arrays, each made from the one before.
        val long = open(book(TestSheet("S", false, "A1" to "1")))
        long.set("A1", "=SEQUENCE(3)")
        for (i in 1..60) long.setCell(0, 0, i, "=${FormulaText.columnName(i - 1)}1#+1")
        long.set("A1", "=SEQUENCE(4,,10)")
        assertEquals("73", (long.document as Workbook).sheets[0].cell(3, 60)?.text)
    }

    @Test
    fun arraysStayRightThroughManyChanges() {
        val formulas = listOf("=SORT(A1:A8)", "=FILTER(A1:A8,A1:A8>4)", "=SEQUENCE(A1,2)", "=UNIQUE(A1:A8)", "=TRANSPOSE(A1:A3)", "=SUM(C1#)", "=C1:C4+1", "=A2", "=SUM(C1:F9)", "=ROWS(D3#)", "=A1:A3*{1,2}", "=COUNT(C1:C9)", "=OFFSET(A1,0,0,A2,1)")
        for (seed in 1..150) {
            val random = java.util.Random(seed.toLong())
            val cells = Array(8) { "A${it + 1}" to "${random.nextInt(9)}" }
            // Every other time there is an array of a given range too, and one that spills.
            val (x, y, z) = cells.map { it.second.toInt() }
            val arrays = arrayOf(
                "H2" to "><f t=\"array\" ref=\"H2:I3\">A1:A2*{1,2}</f><v>$x</v>", "I2" to "${x * 2}", "H3" to "$y", "I3" to "${y * 2}",
                "D5" to " cm=\"2\"><f t=\"array\" ref=\"D5:D7\">A1:A3+1</f><v>${x + 1}</v>", "D6" to "${y + 1}", "D7" to "${z + 1}",
            )
            val streamFrom = if (seed % 3 == 0) 0L else Long.MAX_VALUE
            val state = open(book(TestSheet("S", false, *cells, *(if (seed % 2 == 0) emptyArray() else arrays)), metadata = metadata), streamFrom)
            val views = ArrayList<String>().apply { add(state.sheetText()) }
            repeat(25) {
                val done = when (random.nextInt(13)) {
                    0 -> state.insertRow(0, random.nextInt(9))
                    1 -> state.deleteRow(0, random.nextInt(9))
                    2, 3, 4 -> state.setCell(0, random.nextInt(8), 0, "${random.nextInt(9)}")
                    5 -> state.setCell(0, random.nextInt(9), 2 + random.nextInt(4), "")
                    6 -> state.setCell(0, random.nextInt(9), 2 + random.nextInt(4), "7")
                    7 -> random.nextInt(9).let { r -> if (random.nextBoolean()) state.mergeCells(0, CellRange(r, 3, r + 1, 4)) else state.unmergeCells(0, CellRange(0, 0, r, 9)) }
                    else -> state.setCell(0, random.nextInt(9), 2 + random.nextInt(4), formulas[random.nextInt(formulas.size)])
                }
                if (done) views.add(state.sheetText())
            }
            // What is saved is what is shown, but for the errors that files have no name for.
            fun plain(x: String) = x.replace("#SPILL!", "#VALUE!").replace("#CALC!", "#VALUE!")
            val file = save(state)
            val saved = open(file, streamFrom)
            // Worked out from nothing it comes to the same, unless it depends on what came first.
            if (seed % 2 == 0 && "#" !in views.last()) {
                val fresh = open(book(TestSheet("S", false, "L30" to "0")))
                for (r in 0 until 30) for (c in 0 until 12) if (state.arrayAt(0, r, c).let { it == null || (it.firstRow == r && it.firstCol == c) }) state.rawCell(0, r, c).let { if (it.isNotEmpty()) fresh.setCell(0, r, c, it) }
                fresh.set("L30", "")
                assertEquals("seed $seed", fresh.sheetText(), views.last())
            }
            assertEquals("seed $seed", plain(views.last()), plain(saved.sheetText()))
            val xml = part(file, "xl/worksheets/sheet0.xml")
            for (m in Regex("<c [^>]*?\\br=\"([A-Z]+\\d+)\"[^>]*><f ref=\"([^\"]*)\" t=\"array\"").findAll(xml)) assertEquals("seed $seed", m.groupValues[1], m.groupValues[2].substringBefore(':'))
            for (i in views.size - 2 downTo 0) {
                state.undo()
                assertEquals("seed $seed, undo to $i", views[i], state.sheetText())
            }
            for (i in 1 until views.size) {
                state.redo()
                assertEquals("seed $seed, redo to $i", views[i], state.sheetText())
            }
        }
    }

    @Test
    fun bigArrays() {
        val rows = 20_000
        val state = open(book(TestSheet("S", false, *Array(rows) { "A${it + 1}" to "${(it * 7919L) % rows}" })))
        val start = System.nanoTime()
        state.set("C1", "=SORT(A1:A$rows)")
        state.set("D1", "=SUM(C1#)")
        state.set("A5", "-1")
        assertEquals("-1", state.show("C1"))
        assertTrue((System.nanoTime() - start) / 1e9 < 10)
        // More than can be shown.
        state.set("F1", "=SEQUENCE(1000,1000)")
        state.set("G1", "=F1")
        assertFalse(state.show("G1") == "1")
    }

    @Test
    fun formulasThatTakeTheirOwnRowStillDo() {
        val state = open(book(TestSheet("S", false, "A1" to "1", "A2" to "2", "A3" to "3", "C2" to "=A1:A3*2|4", "D2" to "=A1:A3|2")))
        state.set("A2", "5")
        assertEquals(listOf("10", "5"), listOf("C2", "D2").map { state.all(it) })
        state.set("C2", "=A1:A3*3")
        assertEquals("15", state.all("C2"))
        state.set("D2", "=SORT(A1:A3,,-1)")
        assertEquals("5;3;1", state.all("D2"))
        state.set("B2", "=A1:A3*3")
        assertEquals("3;15;9", state.all("B2"))
    }

    // ------------------------------------------------------------------ what is worked out again

    @Test
    fun onlyDependentsAreWorkedOut() {
        // The file's values are deliberately wrong, to see which are replaced.
        val state = open(
            book(TestSheet("S", false, "A1" to "1", "B1" to "2", "C1" to "=A1+1|100", "D1" to "=C1*2|200", "E1" to "=D1+B1|300", "C2" to "=B1*2|400", "D2" to "=SUM(C1:C2)|500", "D3" to "=C2+1|600")),
        )
        state.set("A1", "5")
        assertEquals(listOf("6", "12", "14", "400", "406", "600"), listOf("C1", "D1", "E1", "C2", "D2", "D3").map { state.show(it) })
        val saved = save(state)
        assertTrue("<v>6</v>" in cellXml(saved, 0, "C1"))
        assertTrue("<v>406</v>" in cellXml(saved, 0, "D2"))
        assertTrue("<v>600</v>" in cellXml(saved, 0, "D3"))
        assertTrue("fullCalcOnLoad=\"1\"" in part(saved, "xl/workbook.xml"))
        state.undo()
        assertEquals(listOf("100", "200", "300", "500"), listOf("C1", "D1", "E1", "D2").map { state.show(it) })
        state.redo()
        assertEquals("14", state.show("E1"))
        // A formula becomes a value, and another one takes its place.
        state.set("C1", "50")
        assertEquals(listOf("100", "102", "450"), listOf("D1", "E1", "D2").map { state.show(it) })
        state.set("C1", "=B1")
        state.set("B1", "7")
        assertEquals(listOf("7", "14", "21", "14", "21", "15"), listOf("C1", "D1", "E1", "C2", "D2", "D3").map { state.show(it) })
    }

    @Test
    fun referencesFoundWhileWorkingOut() {
        val state = open(
            book(
                TestSheet(
                    "S", false, "A1" to "1", "B1" to "=A1*10|10", "C1" to "=INDIRECT(\"B\"&D1)|0", "D1" to "2", "E1" to "=C1+1|0", "F1" to "=INDIRECT(\"'\"&F2&\"'!A1\")|0",
                    "A2" to "2", "B2" to "=A2*10|20", "C2" to "=SUM(OFFSET(\$B\$1,0,0,D1,1))|0", "F2" to "Tháng 1", "A3" to "3", "B3" to "=E3*10|30", "E3" to "=A3|3",
                    "G1" to "=INDIRECT(\"gia\")|0", "G2" to "=SUM(INDIRECT(\"cot\"))|0", "G3" to "=INDIRECT(\"dong\")|0",
                ),
                TestSheet("Tháng 1", false, "A1" to "=S!A1+100|101"), TestSheet("Tháng 2", false, "A1" to "200"),
                names = "<definedName name=\"gia\">S!\$A\$2</definedName><definedName name=\"cot\">S!\$A\$1:\$A\$3</definedName><definedName name=\"dong\">OFFSET(S!\$A\$1,1,0)</definedName>",
            ),
        )
        fun show(vararg refs: String) = refs.map { state.show(it) }
        // What they read is itself still to be worked out, by way of other cells.
        state.set("A2", "5")
        assertEquals(listOf("50", "51", "60", "101", "5", "9", "#REF!"), show("C1", "E1", "C2", "F1", "G1", "G2", "G3"))
        // They turn to other cells.
        state.set("D1", "3")
        assertEquals(listOf("30", "31", "90"), show("C1", "E1", "C2"))
        state.set("A3", "4")
        assertEquals(listOf("40", "41", "100"), show("C1", "E1", "C2"))
        state.set("F2", "Tháng 2")
        assertEquals("200", state.show("F1"))
        state.set("F2", "Tháng 3")
        assertEquals("#REF!", state.show("F1"))
        // OFFSET's reference moves with a new row, but not INDIRECT's text.
        state.insertRow(0, 1)
        assertEquals("=INDIRECT(\"B\"&D1)", state.raw("C1"))
        assertEquals(listOf("50", "60"), show("C1", "C3"))
        val saved = save(state)
        assertTrue(cellXml(saved, 0, "C1"), "<v>50</v>" in cellXml(saved, 0, "C1"))
    }

    @Test
    fun circlesFormedByFoundReferences() {
        val state = open(book(TestSheet("S", false, "A1" to "1", "B1" to "9", "C1" to "=INDIRECT(D1)|9", "D1" to "B1", "E1" to "=C1+1|10", "F1" to "=E1+1|11", "G1" to "=A1+1|2")))
        state.set("D1", "E1")
        assertEquals(listOf("#REF!", "#REF!", "#REF!"), listOf("C1", "E1", "F1").map { state.show(it) })
        state.set("D1", "C1")
        assertEquals("#REF!", state.show("C1"))
        state.set("D1", "B1")
        assertEquals(listOf("9", "10", "11"), listOf("C1", "E1", "F1").map { state.show(it) })
        // Two that only find out about each other, and one that reads all.
        state.set("A5", "=SUM(OFFSET(A5,1,0,2,1))")
        state.set("A6", "=SUM(OFFSET(A6,-1,0,1,1))")
        state.set("A8", "=SUM(OFFSET(A1,0,0,3,1))")
        assertEquals(listOf("#REF!", "#REF!", "1"), listOf("A5", "A6", "A8").map { state.show(it) })
        state.set("A6", "4")
        assertEquals("4", state.show("A5"))
        // A total of the cells above it starts from its own cell or column.
        state.set("B2", "1")
        state.set("B3", "=SUM(B1:OFFSET(B3,-1,0))")
        state.set("B4", "=SUM(B1:INDEX(B:B,ROW()-1))")
        assertEquals(listOf("10", "20"), listOf("B3", "B4").map { state.show(it) })
        state.set("A9", "=ROW(INDIRECT(\"A9\"))")
        assertEquals("9", state.show("A9"))
    }

    /** Formulas whose references are found while working out give what the same ones with plain references do. */
    @Test
    fun foundReferencesAgreeWithPlainOnes() {
        val random = kotlin.random.Random(5)
        var circles = 0
        repeat(40) { round ->
            val n = 40
            fun formula(i: Int): Pair<String, String> {
                if (i == 1) return "7" to "7"
                val a = if (round % 4 == 0) 1 + random.nextInt(n) else 1 + random.nextInt(i - 1)
                val b = if (round % 4 == 0) 1 + random.nextInt(n) else 1 + random.nextInt(i - 1)
                val (lo, hi) = minOf(a, b) to maxOf(a, b)
                return when (random.nextInt(6)) {
                    0 -> "=A$a+1" to "=INDIRECT(\"A\"&$a)+1"
                    1 -> "=A$a+1" to "=OFFSET(A$i,${a - i},0)+1"
                    2 -> "=SUM(A$lo:A$hi)" to "=SUM(OFFSET(\$A\$1,${lo - 1},0,${hi - lo + 1},1))"
                    3 -> "=MAX(A$lo:A$hi)-A$a" to "=MAX(INDIRECT(\"R${lo}C1:R${hi}C1\",FALSE))-A$a"
                    4 -> "=A$a-A$b" to "=A$a-A$b"
                    else -> "${random.nextInt(100)}".let { it to it }
                }
            }
            val start = (1..n).map { formula(it) }
            fun cells(which: (Pair<String, String>) -> String) = start.mapIndexed { i, f -> "A${i + 1}" to which(f).let { if (it[0] == '=') "$it|0" else it } }.toTypedArray()
            val plain = open(book(TestSheet("S", false, *cells { it.first })))
            val found = open(book(TestSheet("S", false, *cells { it.second })))
            // All of them first, for the file's values mean nothing.
            start.forEachIndexed { i, f ->
                plain.set("A${i + 1}", f.first + if (f.first[0] == '=') "+0" else "")
                found.set("A${i + 1}", f.second + if (f.first[0] == '=') "+0" else "")
            }
            repeat(15) {
                val i = 1 + random.nextInt(n)
                val f = formula(i)
                plain.set("A$i", f.first)
                found.set("A$i", f.second)
                val expected = (1..n).map { plain.show("A$it") }
                if ("#REF!" in expected) circles++
                assertEquals("round $round", expected, (1..n).map { found.show("A$it") })
            }
        }
        assertTrue("$circles with circles", circles in 30..150)
    }

    @Test
    fun manyFoundReferences() {
        val n = 5_000
        val cells = arrayOf("A1" to "1", "B1" to "x") + (2..n).map { "A$it" to "=A${it - 1}+1|0" } +
            (1..n).flatMap { listOf("C$it" to "=VLOOKUP(A$it,INDIRECT(\"A:B\"),1,FALSE)|0", "D$it" to "=OFFSET(A$it,0,2)|0", "E$it" to "=SUM(OFFSET(A$it,0,0,3,1))|0") }
        val state = open(book(TestSheet("S", false, *cells.sortedBy { it.first.drop(1).toInt() }.toTypedArray())))
        val times = (2..5).map { v -> System.nanoTime().let { t -> state.set("A1", "$v"); (System.nanoTime() - t) / 1_000_000 } }
        println("${3 * n} formulas with references to find: $times ms")
        assertEquals(listOf("${n + 4}", "${n + 4}"), listOf("C$n", "D$n").map { state.show(it) })
        assertEquals("18", state.show("E1"))
        assertTrue("$times ms", times.max() < 10_000)
    }

    @Test
    fun longChainsAndManyFormulas() {
        val n = 20_000
        val cells = arrayOf("A1" to "1") + (2..n).map { "A$it" to "=A${it - 1}+1|0" } + (1..n).map { "B$it" to "=VLOOKUP(A$it,A\$1:A\$$n,1,FALSE)|0" } + ("C1" to "=SUM(B:B)|0")
        val state = open(book(TestSheet("S", false, *cells.sortedBy { it.first.drop(1).toInt() }.toTypedArray())))
        val start = System.nanoTime()
        state.set("A1", "2")
        val ms = (System.nanoTime() - start) / 1_000_000
        val times = (3..6).map { v -> System.nanoTime().let { t -> state.set("A1", "$v"); (System.nanoTime() - t) / 1_000_000 } }
        val alone = System.nanoTime().let { t -> state.set("E1", "7"); (System.nanoTime() - t) / 1_000_000 }
        state.set("A1", "2")
        println("chain of $n and as many lookups: $ms ms, again $times, a cell nothing uses $alone ms")
        assertEquals("${n + 1}", state.show("A$n"))
        assertEquals("${n + 1}", state.show("B$n"))
        assertEquals("${(2L..n + 1L).sum()}", state.show("C1"))
        assertTrue("$ms ms", ms < 20_000)
    }

    @Test
    fun bigCirclesAndRunningTotals() {
        val n = 5_000
        val cells = (1..n).flatMap { listOf("A$it" to "1", "B$it" to "=SUM(A\$1:A$it)|0", "C$it" to "=SUM(D:D)+A$it|0", "D$it" to "=C$it|0") }
        val state = open(book(TestSheet("S", false, *cells.toTypedArray())))
        val start = System.nanoTime()
        state.set("A1", "2")
        val ms = (System.nanoTime() - start) / 1_000_000
        assertEquals("${n + 1}", state.show("B$n"))
        assertEquals(listOf("#REF!", "#REF!"), listOf("C7", "D$n").map { state.show(it) })
        assertTrue("$ms ms", ms < 10_000)
    }

    @Test
    fun circlesAreFound() {
        val state = open(book(TestSheet("S", false, "A1" to "1", "B1" to "=A1+1|2", "C1" to "=B1|2", "D1" to "=C1+1|3", "E1" to "=IFERROR(D1,\"vòng\")|3", "F1" to "=A1|1")))
        state.set("A1", "=C1")
        assertEquals(listOf("#REF!", "#REF!", "#REF!", "#REF!", "vòng", "#REF!"), listOf("A1", "B1", "C1", "D1", "E1", "F1").map { state.show(it) })
        state.set("H1", "=H1+1")
        state.set("I1", "=SUM(I:I)")
        assertEquals("#REF!", state.show("H1"))
        assertEquals("#REF!", state.show("I1"))
        state.set("A1", "10")
        assertEquals(listOf("11", "11", "12", "12", "10"), listOf("B1", "C1", "D1", "E1", "F1").map { state.show(it) })
        // Where the file asks for rounds, its values are left alone.
        val rounds = open(book(TestSheet("S", false, "A1" to "=B1/2|8", "B1" to "=A1+C1|16", "C1" to "8"), calc = "<calcPr iterate=\"1\"/>"))
        rounds.set("C1", "9")
        assertEquals("16", rounds.show("B1"))
        assertFalse("<v>" in cellXml(save(rounds), 0, "B1"))
    }

    @Test
    fun otherSheetsAndNames() {
        val names = """<definedName name="ThuếSuất">'Tháng 1'!${'$'}A${'$'}2</definedName><definedName name="Vùng" localSheetId="0">Tổng!${'$'}B${'$'}1:${'$'}B${'$'}2</definedName>""" +
            """<definedName name="Vùng">'Tháng 1'!${'$'}A${'$'}1:${'$'}A${'$'}3</definedName><definedName name="HaiLần">ThuếSuất*2</definedName><definedName name="Trái">Tổng!A1</definedName>"""
        val state = open(
            book(
                TestSheet(
                    "Tổng", false, "A1" to "='Tháng 1'!A1*2|0", "B1" to "=SUM(Vùng)|0", "B2" to "3", "C1" to "=ThuếSuất+HaiLần|0", "D1" to "=Ẩn!B1|0", "D2" to "=Ẩn!A1|0",
                ),
                TestSheet("Ẩn", true, "A1" to "4", "B1" to "='Tháng 1'!A1+Tổng!B2|0"),
                TestSheet("Tháng 1", false, "A1" to "10", "A2" to "0.1", "A3" to "7", "B1" to "=SUM(Vùng)|0", "B5" to "=Trái|0"),
                names = names,
            ),
        )
        state.set("A1", "20", sheet = 1)
        assertEquals("40", state.show("A1"))
        assertEquals("by way of a hidden sheet", "23", state.show("D1"))
        assertEquals("not touched", "0", state.show("D2"))
        assertEquals("27.1", state.show("B1", sheet = 1))
        state.set("A2", "0.2", sheet = 1)
        assertEquals("0.6", state.show("C1"))
        // The sheet's own name comes first, here in a circle.
        state.set("B2", "5")
        assertEquals("#REF!", state.show("B1"))
        state.set("E1", "=SUM(Vùng)")
        state.set("B1", "1")
        assertEquals("6", state.show("E1"))
        state.set("B9", "=Ẩn!A1*2")
        assertEquals("8", state.show("B9"))
        val saved = save(state)
        assertTrue(cellXml(saved, 1, "B1"), "<v>25</v>" in cellXml(saved, 1, "B1"))
        // A relative name is as seen from the cell that uses it.
        state.set("B5", "77")
        assertEquals("77", state.show("B5", sheet = 1))
    }

    @Test
    fun movedRowsMoveReferencesEverywhere() {
        val file = book(
            TestSheet("Dữ liệu", false, "A1" to "1", "A2" to "2", "A3" to "3", "B3" to "=SUM('Dữ liệu'!A1:A3)|6", "C3" to "=Kho!A2:A2|9", "D3" to "=ROW()|3"),
            TestSheet(
                "Kho", false, "A1" to "='Dữ liệu'!A3|3", "A2" to "9", "A3" to "=SUM('Dữ liệu'!A1:A3,A1:A2)|18", "A4" to "=SUM(Số)|6", "A5" to "=COUNT('Dữ liệu'!A:A)|3",
                "B1" to "><f t=\"shared\" ref=\"B1:B2\" si=\"0\">'Dữ liệu'!A2</f><v>2</v>", "B2" to "><f t=\"shared\" si=\"0\"/><v>3</v>",
                "C1" to "><f t=\"array\" ref=\"C1\">SUM('Dữ liệu'!A1:A3*2)</f><v>12</v>",
            ),
            names = """<definedName name="Số">'Dữ liệu'!${'$'}A${'$'}1:${'$'}A${'$'}3</definedName>""",
        )
        val state = open(file)
        assertEquals("='Dữ liệu'!A3", state.raw("B2", 1))
        state.insertRow(0, 1)
        assertEquals("=SUM('Dữ liệu'!A1:A4)", state.raw("B4"))
        assertEquals("=Kho!A2:A2", state.raw("C4"))
        assertEquals("4", state.show("D4"))
        assertEquals("='Dữ liệu'!A4", state.raw("A1", 1))
        state.set("A2", "100")
        assertEquals(listOf("3", "118", "106", "4"), listOf("A1", "A3", "A4", "A5").map { state.show(it, 1) })
        assertEquals("212", state.show("C1", 1))
        val saved = save(state)
        assertTrue("'Dữ liệu'!\$A\$1:\$A\$4" in part(saved, "xl/workbook.xml"))
        assertTrue(cellXml(saved, 1, "C1"), "t=\"array\"" in cellXml(saved, 1, "C1") && "A1:A4*2" in cellXml(saved, 1, "C1"))
        assertTrue(cellXml(saved, 1, "B2"), "<f>'Dữ liệu'!A4</f><v>3</v>" in cellXml(saved, 1, "B2"))
        val again = open(saved)
        again.set("A2", "0")
        assertEquals("18", again.show("A3", 1))

        state.undo()
        state.undo()
        assertEquals(listOf("3", "18", "6", "3"), listOf("A1", "A3", "A4", "A5").map { state.show(it, 1) })
        assertEquals("=SUM('Dữ liệu'!A1:A3,A1:A2)", state.raw("A3", 1))
        state.deleteRow(0, 2)
        assertEquals("='Dữ liệu'!#REF!", state.raw("A1", 1))
        assertEquals(listOf("#REF!", "#REF!", "3", "2"), listOf("A1", "A3", "A4", "A5").map { state.show(it, 1) })
        state.undo()
        assertEquals("3", state.show("A1", 1))
    }

    @Test
    fun referencesToDeletedRowsAlone() {
        val state = open(book(TestSheet("S", false, "A1" to "2", "A2" to "3", "A3" to "4")))
        state.set("C1", "=A2")
        state.deleteRow(0, 1)
        assertEquals("#REF!", state.show("C1"))
        assertTrue("<f>#REF!</f><v>#REF!</v>" in cellXml(save(state), 0, "C1"))
        state.undo()
        assertEquals(listOf("=A2", "3"), listOf(state.raw("C1"), state.show("C1")))
    }

    @Test
    fun whatIsNotSupportedKeepsItsValueUntilItMayBeWrong() {
        val state = open(
            book(TestSheet("S", false, "A1" to "1", "B1" to "2", "C1" to "=IMABS(A1)|77", "D1" to "=C1+1|78", "E1" to "=IF(A1>0,\"ok\",C1)|x", "F1" to "=IMABS(B1)|88", "G1" to "=MyMacro(B1)|99", "H1" to "=[1]Khác!A1|5")),
        )
        state.set("A1", "2")
        assertEquals(listOf("77", "78", "ok", "88", "99", "5"), listOf("C1", "D1", "E1", "F1", "G1", "H1").map { state.show(it) })
        val saved = save(state)
        for (ref in listOf("C1", "D1")) assertFalse(ref, "<v>" in cellXml(saved, 0, ref))
        for (ref in listOf("F1", "G1", "H1")) assertTrue(ref, "<v>" in cellXml(saved, 0, ref))
    }

    @Test
    fun formulasWithoutValuesAndTheTime() {
        // As written by programs that do not work formulas out: the last row has nothing to show.
        val state = open(book(TestSheet("S", false, "A1" to "1", "A2" to "2", "A5" to "=SUM(A1:A2)", "C5" to "=A5*2", "D1" to "=TODAY()|1", "D2" to "=YEAR(D1)|1900", "D3" to "=RAND()|2")))
        assertEquals("", state.show("A5"))
        state.set("B1", "x")
        assertEquals("3", state.show("A5"))
        assertEquals("6", state.show("C5"))
        assertEquals(java.util.Calendar.getInstance().get(java.util.Calendar.YEAR).toString(), state.show("D2"))
        val before = state.show("D3")
        assertTrue(before.toDouble() < 1)
        state.set("B1", "y")
        assertNotEquals(before, state.show("D3"))
    }

    @Test
    fun streamedSheetsKeepSharedAndArrayFormulas() {
        val cells = arrayOf(
            "A1" to "1", "B1" to "><f t=\"shared\" ref=\"B1:B2\" si=\"0\">A1*2</f><v>2</v>", "C1" to " t=\"str\"><f t=\"array\" ref=\"C1\">SUM(A1:A2*A1:A2)</f><v>5</v>",
            "A2" to "2", "B2" to "><f t=\"shared\" si=\"0\"/><v>4</v>",
        )
        for (streamFrom in listOf(0L, Long.MAX_VALUE)) {
            val state = open(book(TestSheet("S", false, *cells)), streamFrom)
            state.set("A2", "10")
            assertEquals("101", state.show("C1"))
            val saved = open(save(state))
            assertEquals("=A2*2", saved.raw("B2"))
            assertEquals(listOf("2", "20", "101"), listOf("B1", "B2", "C1").map { saved.show(it) })
            saved.set("A1", "3")
            assertEquals("109", saved.show("C1"))
        }
    }

    @Test
    fun typedNonsenseDoesNoHarm() {
        val state = open(book(TestSheet("S", false, "A1" to "1", "B1" to "=A1|1")))
        for (raw in listOf("=1+", "=SUM(", "=)", "=\"a", "='x", "=[", "=A1:", "=" + "(".repeat(3000), "=" + "-".repeat(3000) + "1", "={1,2;3}", "=A1 B1", "=S!", "=#", "=IF(,,)", "=S1:S2!A1", "=1E")) {
            state.set("C1", raw)
            assertEquals(raw, state.raw("C1"))
            state.set("A1", "${raw.length}")
            assertEquals("${raw.length}", state.show("B1"))
        }
        assertEquals("1", state.also { it.set("C1", "=1" + "+0".repeat(1000)) }.show("C1"))
        assertEquals(CellKind.NUMBER, (state.document as Workbook).sheets[0].cell(0, 2)!!.kind)
    }

    @Test
    fun unfinishedFormulasAreSavedAsText() {
        for (whole in listOf("=SUM(A1:A2)", "=\"(\"&A1", "='Tháng (1'!A1", "={1,2}", "=50%", "=T[Cột 'a]", "=\"a\"\"b\"", "=#REF!+1", "=#REF!", "=S!#REF!", "=A1#", "=@A1:A2")) assertTrue(whole, FormulaText.isWhole(whole))
        val bad = listOf("=SUM(A1", "=A1)", "=\"a", "=1+", "=(1]", "=")
        val state = open(book(TestSheet("S", false, "A1" to "1")))
        bad.forEachIndexed { i, raw -> state.set("B${i + 1}", raw) }
        val saved = save(state)
        assertFalse("<f" in part(saved, "xl/worksheets/sheet0.xml"))
        val again = open(saved)
        bad.forEachIndexed { i, raw -> assertEquals(raw, again.raw("B${i + 1}")) }
    }

    @Test
    fun referencesAreMovedByTheirSheet() {
        fun row(f: String, own: Boolean = true) = FormulaShifter.shift(f, isRow = true, at = 1, delta = 1, target = "Tháng 1", own = own)
        assertEquals("=A3+'tháng 1'!B3:C5+Khác!A2:B4", row("=A2+'tháng 1'!B2:C4+Khác!A2:B4"))
        assertEquals("=A2+'tháng 1'!B3:C5", row("=A2+'tháng 1'!B2:C4", own = false))
        assertEquals("=SUM(A:A,\$3:\$6)+LOG10(A3)+Bảng[A2]+\"A2\"+[1]Khác!A2+A2B", row("=SUM(A:A,\$2:\$5)+LOG10(A2)+Bảng[A2]+\"A2\"+[1]Khác!A2+A2B"))
        assertEquals("=SUM(\$2:\$4)", FormulaShifter.shift("=SUM(\$2:\$5)", isRow = true, at = 2, delta = -1))
        assertEquals("=SUM(A:C)", FormulaShifter.shift("=SUM(A:D)", isRow = false, at = 1, delta = -1))
        assertEquals("=Kho!B3+\$A\$1+B:B+#REF!", FormulaShifter.offsetRelative("=Kho!A2+\$A\$1+A:A+#REF!", 1, 1))
    }
}
