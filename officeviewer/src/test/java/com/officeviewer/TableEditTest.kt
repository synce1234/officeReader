package com.officeviewer

import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.docx.DocxEditSession
import com.officeviewer.internal.docx.DocxParser
import com.officeviewer.internal.edit.WordTableEdit
import com.officeviewer.internal.edit.XmlDom
import com.officeviewer.internal.xlsx.XlsxEditSession
import com.officeviewer.internal.xlsx.XlsxParser
import com.officeviewer.model.CellRange
import com.officeviewer.model.Sheet
import com.officeviewer.model.VMerge
import com.officeviewer.model.WordBlock
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.WordTable
import com.officeviewer.model.Workbook
import com.officeviewer.ui.OfficeEditState
import com.officeviewer.ui.SaveResult
import kotlinx.coroutines.runBlocking
import org.junit.Assert.assertArrayEquals
import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertNotNull
import org.junit.Assert.assertNull
import org.junit.Assert.assertTrue
import org.junit.Rule
import org.junit.Test
import org.junit.rules.TemporaryFolder
import org.w3c.dom.Element
import java.io.File
import java.util.Random
import java.util.zip.ZipEntry
import java.util.zip.ZipFile
import java.util.zip.ZipOutputStream

/** Rows and columns of Word tables; merged cells and sizes in workbooks. */
class TableEditTest {
    @get:Rule
    val tmp = TemporaryFolder()

    private fun zip(ext: String, parts: Map<String, String>): File {
        val out = File.createTempFile("made_", ext, tmp.root)
        ZipOutputStream(out.outputStream()).use { z ->
            for ((name, text) in parts) {
                z.putNextEntry(ZipEntry(name))
                z.write(text.toByteArray())
                z.closeEntry()
            }
        }
        return out
    }

    private fun resource(name: String): File {
        val out = File(tmp.root, "src_$name")
        javaClass.classLoader!!.getResource(name)!!.openStream().use { input -> out.outputStream().use { input.copyTo(it) } }
        return out
    }

    private fun open(file: File): OfficeEditState {
        val base = File.createTempFile("base_", "." + file.extension, tmp.root)
        file.copyTo(base, overwrite = true)
        val session = if (file.extension == "docx") DocxEditSession(base) else {
            XlsxEditSession(OpcPackage(file).use { pkg -> XlsxParser(pkg, pkg.mainPart()!!).parseEditable() }, base)
        }
        return OfficeEditState(enabled = true, commentAuthor = "T").apply {
            attach(session, file = file, uri = null, fileName = file.name, overwriteAllowed = true, appCacheDir = tmp.root)
        }
    }

    private fun save(state: OfficeEditState, ext: String): File {
        val out = File.createTempFile("out_", ".$ext", tmp.root)
        assertEquals(SaveResult.Saved, runBlocking { state.saveTo(out, tmp.root) })
        return out
    }

    private fun parts(file: File): Map<String, ByteArray> = ZipFile(file).use { z ->
        z.entries().asSequence().associate { it.name to z.getInputStream(it).readBytes() }
    }

    private fun assertSameParts(a: File, b: File) {
        val pa = parts(a)
        val pb = parts(b)
        assertEquals(pa.keys, pb.keys)
        for ((name, bytes) in pa) assertArrayEquals("$name changed", bytes, pb[name])
    }

    private fun xml(file: File, part: String): Element = XmlDom.parse(parts(file).getValue(part)).documentElement

    private fun all(root: Element, local: String): List<Element> =
        root.getElementsByTagNameNS("*", local).let { l -> (0 until l.length).map { l.item(it) as Element } }

    // ------------------------------------------------------------------ DOCX

    private val w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

    private fun docx(body: String) = zip(
        ".docx",
        mapOf(
            "[Content_Types].xml" to """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>""",
            "_rels/.rels" to """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>""",
            "word/document.xml" to """<w:document xmlns:w="$w"><w:body>$body</w:body></w:document>""",
        ),
    )

    private fun p(text: String) = """<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>$text</w:t></w:r></w:p>"""

    /** A cell: [merge] is "" for none, "r" where a merged cell starts and "c" where it goes on. */
    private fun tc(text: String, span: Int = 1, merge: String = "") = "<w:tc><w:tcPr><w:tcW w:w=\"${1000 * span}\" w:type=\"dxa\"/>" +
        (if (span > 1) "<w:gridSpan w:val=\"$span\"/>" else "") +
        (if (merge == "r") "<w:vMerge w:val=\"restart\"/>" else if (merge == "c") "<w:vMerge/>" else "") +
        "<w:shd w:val=\"clear\" w:fill=\"FFFF00\"/></w:tcPr>" + (if (text.isEmpty()) "<w:p/>" else p(text)) + "</w:tc>"

    private fun tr(vararg cells: String, pr: String = "") = "<w:tr>$pr${cells.joinToString("")}</w:tr>"

    private fun tbl(columns: Int, vararg rows: String) =
        "<w:tbl><w:tblPr/><w:tblGrid>${"<w:gridCol w:w=\"1000\"/>".repeat(columns)}</w:tblGrid>${rows.joinToString("")}</w:tbl>"

    /** Three columns; "a" goes over two of them, "d" down two rows. */
    private val merged = p("t") + tbl(3, tr(tc("a", 2), tc("b")), tr(tc("c"), tc("d", merge = "r"), tc("e")), tr(tc("f"), tc("", merge = "c"), tc("g"))) + p("u")

    private fun paragraphs(blocks: List<WordBlock>): List<WordParagraph> = blocks.flatMap { b ->
        when (b) {
            is WordParagraph -> listOf(b)
            is WordTable -> b.rows.flatMap { r -> r.cells.flatMap { paragraphs(it.blocks) } }
        }
    }

    private fun text(blocks: List<WordBlock>) =
        paragraphs(blocks).joinToString("/") { x -> x.inlines.joinToString("") { (it as? WordInline.Text)?.text ?: "?" } }

    private fun OfficeEditState.at(text: String): Int = paragraphs((document as WordDocument).blocks).first { text(listOf(it)) == text }.source!!

    private fun read(file: File) = OpcPackage(file).use { pkg -> DocxParser(pkg, pkg.mainPart()!!).parse() }

    /** Each cell's text, with >n for one over n columns, v where it goes down and ^ where it goes on. */
    private fun shape(doc: Any?): String = (doc as WordDocument).blocks.filterIsInstance<WordTable>().joinToString(" || ") { t ->
        t.rows.joinToString(" / ") { r ->
            r.cells.joinToString(" ") { c ->
                text(c.blocks).ifEmpty { "_" } + (if (c.gridSpan > 1) ">${c.gridSpan}" else "") +
                    when (c.vMerge) {
                        VMerge.NONE -> ""
                        VMerge.RESTART -> "v"
                        VMerge.CONTINUE -> "^"
                    }
            }
        }
    }

    /** Every row takes up all of the grid, and what goes on from above is there above, as wide. */
    private fun assertSound(root: Element) {
        for (t in all(root, "tbl")) {
            val columns = XmlDom.childElements(XmlDom.firstChild(t, "tblGrid")!!, "gridCol").size
            var above = emptyMap<Int, Pair<Int, Boolean>>()
            for (r in XmlDom.childElements(t, "tr")) {
                fun number(e: Element?, name: String) = e?.let { XmlDom.firstChild(it, name) }?.getAttributeNS(w, "val")?.toIntOrNull() ?: 0
                val trPr = XmlDom.firstChild(r, "trPr")
                var at = number(trPr, "gridBefore")
                val here = HashMap<Int, Pair<Int, Boolean>>()
                val cells = XmlDom.childElements(r, "tc")
                assertTrue("empty row", cells.isNotEmpty())
                for (c in cells) {
                    val pr = XmlDom.firstChild(c, "tcPr")
                    val order = pr?.let { XmlDom.childElements(it).map(XmlDom::localNameOf) }.orEmpty()
                    val schema = listOf("cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd")
                    assertEquals(order.sortedBy { schema.indexOf(it) }, order)
                    val span = number(pr, "gridSpan").coerceAtLeast(1)
                    val merge = pr?.let { XmlDom.firstChild(it, "vMerge") }
                    if (merge != null && merge.getAttributeNS(w, "val") != "restart") assertEquals(span to true, above[at])
                    here[at] = span to (merge != null)
                    at += span
                    assertEquals("a cell ends with a paragraph", "p", XmlDom.localNameOf(XmlDom.childElements(c).last()))
                }
                assertEquals("columns", columns, at + number(trPr, "gridAfter"))
                above = here
            }
        }
    }

    private fun check(body: String, at: String, how: WordTableEdit, expected: String): Element {
        val file = docx(body)
        val state = open(file)
        val before = shape(state.document)
        assertNotNull(state.editWordTable(state.at(at), how))
        assertEquals(expected, shape(state.document))
        val out = save(state, "docx")
        assertEquals(expected, shape(read(out)))
        val root = xml(out, "word/document.xml")
        assertSound(root)
        state.undo()
        assertEquals(before, shape(state.document))
        assertNotNull(state.paragraphText(state.at(at)))
        assertSameParts(file, save(state, "docx"))
        state.redo()
        assertEquals(expected, shape(state.document))
        return root
    }

    @Test
    fun addsRowsAroundMergedCells() {
        check(merged, "a", WordTableEdit.ROW_ABOVE, "_>2 _ / a>2 b / c dv e / f _^ g")
        check(merged, "a", WordTableEdit.ROW_BELOW, "a>2 b / _>2 _ / c dv e / f _^ g")
        // Through the merged cell, which gets a row longer; but below that cell is below all of it.
        check(merged, "c", WordTableEdit.ROW_BELOW, "a>2 b / c dv e / _ _^ _ / f _^ g")
        check(merged, "g", WordTableEdit.ROW_ABOVE, "a>2 b / c dv e / _ _^ _ / f _^ g")
        check(merged, "d", WordTableEdit.ROW_BELOW, "a>2 b / c dv e / f _^ g / _ _ _")
        check(merged, "d", WordTableEdit.ROW_ABOVE, "a>2 b / _ _ _ / c dv e / f _^ g")
    }

    @Test
    fun deletesRowsAndKeepsWhatAMergedCellHolds() {
        check(merged, "a", WordTableEdit.DELETE_ROW, "c dv e / f _^ g")
        check(merged, "c", WordTableEdit.DELETE_ROW, "a>2 b / f d g")
        check(merged, "g", WordTableEdit.DELETE_ROW, "a>2 b / c dv e")
        val three = tbl(2, tr(tc("a"), tc("m", merge = "r")), tr(tc("b"), tc("", merge = "c")), tr(tc("c"), tc("", merge = "c")))
        check(three, "a", WordTableEdit.DELETE_ROW, "b mv / c _^")
    }

    @Test
    fun addsColumnsAroundMergedCells() {
        check(merged, "c", WordTableEdit.COLUMN_LEFT, "_ a>2 b / _ c dv e / _ f _^ g")
        check(merged, "c", WordTableEdit.COLUMN_RIGHT, "a>3 b / c _ dv e / f _ _^ g")
        check(merged, "e", WordTableEdit.COLUMN_LEFT, "a>2 _ b / c dv _ e / f _^ _ g")
        val root = check(merged, "e", WordTableEdit.COLUMN_RIGHT, "a>2 b _ / c dv e _ / f _^ g _")
        // The table stays as wide as it was, and its cells as wide as their columns.
        assertEquals(listOf("750", "750", "750", "750"), all(root, "gridCol").map { it.getAttributeNS(w, "w") })
        assertEquals(listOf("1500", "750", "750"), all(root, "tcW").take(3).map { it.getAttributeNS(w, "w") })
    }

    @Test
    fun deletesColumnsAroundMergedCells() {
        val root = check(merged, "c", WordTableEdit.DELETE_COLUMN, "a b / dv e / _^ g")
        assertEquals("1000", all(root, "tcW").first().getAttributeNS(w, "w"))
        check(merged, "d", WordTableEdit.DELETE_COLUMN, "a b / c e / f g")
        check(merged, "e", WordTableEdit.DELETE_COLUMN, "a>2 / c dv / f _^")
        // A cell over two columns takes both with it.
        check(merged, "a", WordTableEdit.DELETE_COLUMN, "b / e / g")
    }

    @Test
    fun rowsThatStartLateOrEndEarlyStayInLine() {
        val before = "<w:trPr><w:gridBefore w:val=\"1\"/><w:wBefore w:w=\"1000\" w:type=\"dxa\"/></w:trPr>"
        val after = "<w:trPr><w:gridAfter w:val=\"2\"/><w:wAfter w:w=\"2000\" w:type=\"dxa\"/></w:trPr>"
        val body = tbl(3, tr(tc("a"), tc("b"), tc("c")), tr(tc("d"), tc("e"), pr = before), tr(tc("f"), pr = after))
        for (how in WordTableEdit.entries) for (at in listOf("a", "b", "c", "d", "e", "f")) {
            val state = open(docx(body + p("z")))
            assertNotNull("$how $at", state.editWordTable(state.at(at), how))
            assertSound(xml(save(state, "docx"), "word/document.xml"))
        }
    }

    @Test
    fun newCellsLookLikeTheirNeighbours() {
        val head = "<w:trPr><w:tblHeader/></w:trPr>"
        val body = tbl(1, tr(tc("a"), pr = head), tr(tc("b")))
        val state = open(docx(body))
        val done = state.editWordTable(state.at("a"), WordTableEdit.ROW_BELOW)!!
        assertEquals("", state.paragraphText(done.paragraphs.single()))
        state.setParagraphText(done.paragraphs.single(), "mới")
        val table = (state.document as WordDocument).blocks.filterIsInstance<WordTable>().single()
        assertEquals("a / mới / b", shape(state.document))
        assertEquals(table.rows[0].cells[0].shading, table.rows[1].cells[0].shading)
        val run = paragraphs(table.rows[1].cells[0].blocks).single().inlines.single() as WordInline.Text
        assertTrue(run.props.bold)
        assertEquals(1, all(xml(save(state, "docx"), "word/document.xml"), "tblHeader").size)
        state.undo()
        state.undo()
        assertEquals("a / b", shape(state.document))
    }

    @Test
    fun deletingAllOfATableLeavesAParagraph() {
        val one = tbl(1, tr(tc("x")))
        for (how in listOf(WordTableEdit.DELETE_ROW, WordTableEdit.DELETE_COLUMN, WordTableEdit.DELETE_TABLE)) {
            check(p("t") + one + p("u"), "x", how, "")
            val file = docx(one)
            val state = open(file)
            val done = state.editWordTable(state.at("x"), how)!!
            assertEquals("", state.paragraphText(done.paragraphs.single()))
            assertEquals(1, (read(save(state, "docx"))).blocks.size)
            state.undo()
            assertSameParts(file, save(state, "docx"))
        }
    }

    @Test
    fun tablesInCellsAreEditedAlone() {
        val inner = tbl(1, tr(tc("i")))
        val body = "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:tc>$inner<w:p/></w:tc></w:tr></w:tbl>"
        val state = open(docx(body))
        assertNotNull(state.editWordTable(state.at("i"), WordTableEdit.COLUMN_RIGHT))
        val outer = (state.document as WordDocument).blocks.filterIsInstance<WordTable>().single()
        assertEquals(1, outer.rows.single().cells.size)
        assertEquals(2, outer.rows.single().cells.single().blocks.filterIsInstance<WordTable>().single().rows.single().cells.size)
        assertFalse(open(docx(p("a"))).let { it.inWordTable(it.at("a")) })
    }

    @Test
    fun lockedContentIsNotDeleted() {
        val lock = "<w:sdt><w:sdtPr><w:lock w:val=\"sdtLocked\"/></w:sdtPr><w:sdtContent>${p("k")}</w:sdtContent></w:sdt>"
        val body = tbl(2, tr(tc("a"), "<w:tc>$lock<w:p/></w:tc>"), tr(tc("b"), tc("c")))
        val state = open(docx(body))
        assertNull(state.editWordTable(state.at("a"), WordTableEdit.DELETE_ROW))
        assertNull(state.editWordTable(state.at("c"), WordTableEdit.DELETE_COLUMN))
        assertNull(state.editWordTable(state.at("a"), WordTableEdit.DELETE_TABLE))
        assertFalse(state.isDirty)
        assertNotNull(state.editWordTable(state.at("b"), WordTableEdit.DELETE_ROW))
    }

    @Test
    fun manyChangesKeepTablesSoundAndUndoToTheSameFile() {
        for (seed in 0L until 60L) {
            val random = Random(seed)
            val file = docx(merged)
            val state = open(file)
            var done = 0
            repeat(14) {
                val ids = paragraphs((state.document as WordDocument).blocks).mapNotNull { it.source }.filter { state.inWordTable(it) }
                if (ids.isEmpty()) return@repeat
                val how = WordTableEdit.entries[random.nextInt(6)]
                if (state.editWordTable(ids[random.nextInt(ids.size)], how) != null) done++
                if (random.nextInt(4) == 0) state.undo().also { done-- }
            }
            val out = save(state, "docx")
            assertSound(xml(out, "word/document.xml"))
            assertEquals("seed $seed", shape(state.document), shape(read(out)))
            repeat(done) { state.undo() }
            assertSameParts(file, save(state, "docx"))
        }
    }

    // ------------------------------------------------------------------ XLSX

    private fun xlsx(sheet: String, extra: Map<String, String> = emptyMap()) = zip(
        ".xlsx",
        mapOf(
            "[Content_Types].xml" to """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>""",
            "_rels/.rels" to """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>""",
            "xl/workbook.xml" to """<workbook xmlns="${XmlDom.SSML_NS}" xmlns:r="${XmlDom.REL_NS}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>""",
            "xl/_rels/workbook.xml.rels" to """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>""",
            "xl/worksheets/sheet1.xml" to """<worksheet xmlns="${XmlDom.SSML_NS}" xmlns:r="${XmlDom.REL_NS}">$sheet</worksheet>""",
        ) + extra,
    )

    private fun row(r: Int, vararg values: Int?) =
        "<row r=\"$r\">" + values.mapIndexedNotNull { i, v -> v?.let { "<c r=\"${'A' + i}$r\"><v>$it</v></c>" } }.joinToString("") + "</row>"

    private val grid = "<sheetData>${row(1, 1, 2, 3)}${row(2, 4, 5, 6)}${row(3, 7, 8, 9)}</sheetData>"

    private val margins = "<pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/>"

    private fun readXlsx(file: File) = OpcPackage(file).use { pkg -> XlsxParser(pkg, pkg.mainPart()!!).parse() }.sheets[0]

    private val OfficeEditState.sheet: Sheet get() = (document as Workbook).sheets[0]

    private fun Sheet.values() = (0 until rowCount).joinToString("/") { r -> (0 until colCount).joinToString(",") { cell(r, it)?.text.orEmpty() } }

    private fun range(a: Int, b: Int, c: Int, d: Int) = CellRange(a, b, c, d)

    private val part = "xl/worksheets/sheet1.xml"

    @Test
    fun mergesCellsAndKeepsTheFirstValue() {
        val file = xlsx("$grid<phoneticPr fontId=\"1\"/>$margins")
        val state = open(file)
        assertTrue(state.mergeCells(0, range(0, 0, 1, 1)))
        assertEquals("1,,3/,,6/7,8,9", state.sheet.values())
        assertEquals(listOf(range(0, 0, 1, 1)), state.sheet.merges)
        val out = save(state, "xlsx")
        assertEquals("1,,3/,,6/7,8,9", readXlsx(out).values())
        assertEquals(listOf(range(0, 0, 1, 1)), readXlsx(out).merges)
        val root = xml(out, part)
        assertEquals(listOf("sheetData", "mergeCells", "phoneticPr", "pageMargins"), XmlDom.childElements(root).map { XmlDom.localNameOf(it) }.filter { it != "dimension" })
        assertEquals("A1:B2", all(root, "mergeCell").single().getAttribute("ref"))
        assertEquals("1", all(root, "mergeCells").single().getAttribute("count"))
        state.undo()
        assertEquals("1,2,3/4,5,6/7,8,9", state.sheet.values())
        assertTrue(state.sheet.merges.isEmpty())
        assertSameParts(file, save(state, "xlsx"))
        state.redo()
        assertEquals("1,,3/,,6/7,8,9", readXlsx(save(state, "xlsx")).values())
    }

    @Test
    fun anEmptyFirstCellTakesTheFirstValueFound() {
        val state = open(xlsx("<sheetData>${row(1, null, 2)}${row(2, 4)}</sheetData>"))
        assertTrue(state.mergeCells(0, range(0, 0, 1, 1)))
        assertEquals("2", state.rawCell(0, 0, 0))
        assertEquals("", state.rawCell(0, 0, 1))
        assertEquals("", state.rawCell(0, 1, 0))
        state.undo()
        assertEquals(listOf("", "2", "4"), listOf(state.rawCell(0, 0, 0), state.rawCell(0, 0, 1), state.rawCell(0, 1, 0)))
    }

    @Test
    fun mergesTakeInTheAreasTheyTouch() {
        val state = open(xlsx("$grid<mergeCells count=\"2\"><mergeCell ref=\"B2:C3\"/><mergeCell ref=\"E1:F1\"/></mergeCells>"))
        assertTrue(state.mergeCells(0, range(0, 0, 1, 1)))
        assertEquals(setOf(range(0, 0, 2, 2), range(0, 4, 0, 5)), state.sheet.merges.toSet())
        // Nothing to do: one cell, or an area that is merged already.
        assertFalse(state.mergeCells(0, range(4, 4, 4, 4)))
        assertFalse(state.mergeCells(0, range(0, 0, 2, 2)))
        assertEquals(listOf("E1:F1", "A1:C3"), all(xml(save(state, "xlsx"), part), "mergeCell").map { it.getAttribute("ref") })
    }

    @Test
    fun splitsMergedCells() {
        val file = xlsx("$grid<mergeCells count=\"2\"><mergeCell ref=\"A1:B2\"/><mergeCell ref=\"E1:F1\"/></mergeCells>")
        val state = open(file)
        assertTrue(state.unmergeCells(0, range(1, 1, 1, 1)))
        assertEquals(listOf(range(0, 4, 0, 5)), readXlsx(save(state, "xlsx")).merges)
        assertFalse(state.unmergeCells(0, range(1, 1, 1, 1)))
        assertTrue(state.unmergeCells(0, range(0, 0, 9, 9)))
        assertTrue(all(xml(save(state, "xlsx"), part), "mergeCells").isEmpty())
        state.undo()
        state.undo()
        assertSameParts(file, save(state, "xlsx"))
    }

    @Test
    fun mergesMoveWithRowsAddedAndDeleted() {
        val state = open(xlsx("$grid<mergeCells count=\"1\"><mergeCell ref=\"A3:B3\"/></mergeCells>"))
        assertTrue(state.mergeCells(0, range(0, 0, 1, 0)))
        assertTrue(state.insertRow(0, 1))
        assertEquals(setOf(range(0, 0, 2, 0), range(3, 0, 3, 1)), state.sheet.merges.toSet())
        assertEquals(setOf(range(0, 0, 2, 0), range(3, 0, 3, 1)), readXlsx(save(state, "xlsx")).merges.toSet())
        // Of a merged area two rows high one cell is left, which is no longer merged.
        state.undo()
        assertTrue(state.deleteRow(0, 1))
        assertEquals(listOf(range(1, 0, 1, 1)), state.sheet.merges)
        assertEquals(listOf(range(1, 0, 1, 1)), readXlsx(save(state, "xlsx")).merges)
        state.undo()
        assertEquals(setOf(range(0, 0, 1, 0), range(2, 0, 2, 1)), state.sheet.merges.toSet())
    }

    @Test
    fun cellsOfATableAreNotMerged() {
        val file = xlsx(
            grid + "<tableParts count=\"1\"><tablePart r:id=\"rId1\"/></tableParts>",
            mapOf(
                "xl/worksheets/_rels/sheet1.xml.rels" to """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${XmlDom.REL_NS}/table" Target="../tables/table1.xml"/></Relationships>""",
                "xl/tables/table1.xml" to """<table xmlns="${XmlDom.SSML_NS}" id="1" name="T" displayName="T" ref="A1:B2"/>""",
            ),
        )
        val state = open(file)
        assertFalse(state.mergeCells(0, range(1, 1, 2, 2)))
        assertTrue(state.mergeCells(0, range(2, 0, 2, 2)))
    }

    @Test
    fun setsColumnWidths() {
        val file = xlsx("<cols><col min=\"1\" max=\"3\" width=\"10\" style=\"0\" bestFit=\"1\"/></cols>$grid$margins")
        val state = open(file)
        val old = state.sheet.columnWidthsPt.toList()
        assertTrue(state.setColumnWidth(0, 1, 90f))
        assertEquals(90f, state.sheet.columnWidthsPt[1], 0.01f)
        assertTrue(state.setColumnWidth(0, 5, 30f))
        val out = save(state, "xlsx")
        val again = readXlsx(out).columnWidthsPt
        assertEquals(listOf(old[0], 90f, old[2]), again.take(3))
        assertEquals(30f, again[5], 0.01f)
        val cols = all(xml(out, part), "col")
        assertEquals(listOf("1-1", "2-2", "3-3", "6-6"), cols.map { it.getAttribute("min") + "-" + it.getAttribute("max") })
        assertEquals(listOf("", "1", "", "1"), cols.map { it.getAttribute("customWidth") })
        assertEquals("0", cols[1].getAttribute("style"))
        assertEquals("10", cols[0].getAttribute("width"))
        // The size it has already is no change.
        assertFalse(state.setColumnWidth(0, 1, 90f))
        state.undo()
        state.undo()
        assertEquals(old, state.sheet.columnWidthsPt.toList())
        assertSameParts(file, save(state, "xlsx"))
    }

    @Test
    fun setsRowHeightsThatMoveWithTheirRows() {
        val file = xlsx(grid)
        val state = open(file)
        assertTrue(state.setRowHeight(0, 1, 40.3f))
        assertEquals(40.5f, state.sheet.rowHeightsPt[1], 0.01f)
        assertTrue(state.insertRow(0, 0))
        assertEquals(40.5f, state.sheet.rowHeightsPt[2], 0.01f)
        assertTrue(state.setRowHeight(0, 9, 30f))
        val out = save(state, "xlsx")
        assertEquals(40.5f, readXlsx(out).rowHeightsPt[2], 0.01f)
        assertEquals(30f, readXlsx(out).rowHeightsPt[9], 0.01f)
        val sized = all(xml(out, part), "row").filter { it.hasAttribute("ht") }
        assertEquals(listOf("3 40.5 1", "10 30 1"), sized.map { listOf(it.getAttribute("r"), it.getAttribute("ht"), it.getAttribute("customHeight")).joinToString(" ") })
        repeat(3) { state.undo() }
        assertEquals(3, state.sheet.rowCount)
        assertSameParts(file, save(state, "xlsx"))
    }

    @Test
    fun aRealWorkbookKeepsItsLayout() {
        val file = resource("mau_excel.xlsx")
        val state = open(file)
        val before = state.sheet
        assertTrue(state.setColumnWidth(0, 0, before.columnWidthsPt[0] + 30f))
        assertTrue(state.setRowHeight(0, 2, before.rowHeightsPt[2] + 12f))
        val rows = before.rowCount
        assertTrue(state.mergeCells(0, range(rows + 1, 0, rows + 2, 1)))
        val again = readXlsx(save(state, "xlsx"))
        assertEquals(state.sheet.columnWidthsPt.toList(), again.columnWidthsPt.toList())
        assertEquals(state.sheet.rowHeightsPt.take(rows), again.rowHeightsPt.take(rows))
        assertEquals(state.sheet.merges.toSet(), again.merges.toSet())
        for (r in 0 until rows) for (c in 0 until before.colCount) assertEquals(before.cell(r, c)?.text.orEmpty(), again.cell(r, c)?.text.orEmpty())
        // Pictures and charts are where, and as large as, the file read anew has them.
        fun boxes(s: Sheet) = s.images.map { listOf(it.widthPt, it.heightPt) } + s.charts.map { listOf(it.widthPt, it.heightPt) }
        for ((a, b) in boxes(state.sheet).flatten().zip(boxes(again).flatten())) assertEquals(b, a, 0.5f)
        repeat(3) { state.undo() }
        assertSameParts(file, save(state, "xlsx"))
    }
}
