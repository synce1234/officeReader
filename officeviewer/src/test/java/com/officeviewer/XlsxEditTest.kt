package com.officeviewer

import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.edit.CellStylePatch
import com.officeviewer.internal.edit.XmlDom
import com.officeviewer.internal.xlsx.XlsxEditSession
import com.officeviewer.internal.xlsx.XlsxParser
import com.officeviewer.model.CellHAlign
import com.officeviewer.model.CellKind
import com.officeviewer.model.CellRange
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.VAlign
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
import java.io.File
import java.io.FileOutputStream
import java.util.zip.ZipEntry
import java.util.zip.ZipFile
import java.util.zip.ZipOutputStream

class XlsxEditTest {
    /** Only the General format gives up decimals; one with its own digits does not. */
    @Test
    fun onlyGeneralNumbersLoseDecimals() {
        val sheet = (OfficeReader.read(File(javaClass.classLoader!!.getResource("mau_excel.xlsx")!!.toURI())) as Workbook).sheets
            .flatMap { it.rows.filterNotNull() }.flatMap { it.cells.toList() }.filter { it.kind == com.officeviewer.model.CellKind.NUMBER }
        val formatted = sheet.first { ',' in it.text }
        assertEquals(null, formatted.fitted { it.length < formatted.text.length })
        assertTrue(sheet.any { it.general && it.fitted { true } == it.text })
    }

    @get:Rule
    val tmp = TemporaryFolder()

    private fun buildZip(name: String, parts: Map<String, ByteArray>): File {
        val file = File(tmp.root, name)
        ZipOutputStream(FileOutputStream(file)).use { zos ->
            for ((path, bytes) in parts) {
                zos.putNextEntry(ZipEntry(path))
                zos.write(bytes)
                zos.closeEntry()
            }
        }
        return file
    }

    private fun readZipPart(file: File, path: String): ByteArray? =
        ZipFile(file).use { z -> z.getEntry(path)?.let { z.getInputStream(it).readBytes() } }

    private fun sampleWorkbookParts(sheetXml: String): LinkedHashMap<String, ByteArray> {
        val parts = LinkedHashMap<String, ByteArray>()
        parts["[Content_Types].xml"] = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
  <Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/>
  <Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>
</Types>""".toByteArray()
        parts["_rels/.rels"] = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>""".toByteArray()
        parts["xl/workbook.xml"] = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Bán hàng" sheetId="1" r:id="rId1"/></sheets>
  <calcPr calcId="191029"/>
</workbook>""".toByteArray()
        parts["xl/_rels/workbook.xml.rels"] = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/>
</Relationships>""".toByteArray()
        parts["xl/styles.xml"] = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0"/></numFmts>
  <fonts count="2">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF107C41"/><name val="Calibri"/></font>
  </fonts>
  <fills count="2">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
  </fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellXfs count="3">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" applyFont="1"/>
    <xf numFmtId="164" fontId="1" fillId="0" borderId="0" applyFont="1" applyNumberFormat="1"/>
  </cellXfs>
</styleSheet>""".toByteArray()
        parts["xl/sharedStrings.xml"] = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="2">
  <si><t>Sản phẩm</t></si>
  <si><t>Bút bi</t></si>
</sst>""".toByteArray()
        parts["xl/calcChain.xml"] = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="E2" i="1"/></calcChain>""".toByteArray()
        parts["xl/worksheets/sheet1.xml"] = sheetXml.toByteArray()
        // Untouched binary/XML/macro/chart/pivot/customXml parts that MUST survive byte-for-byte.
        parts["xl/media/image1.png"] = byteArrayOf(0x89.toByte(), 0x50, 0x4E, 0x47, 1, 2, 3, 4, 5)
        parts["xl/charts/chart1.xml"] = "<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:custom/></c:chartSpace>".toByteArray()
        parts["xl/vbaProject.bin"] = byteArrayOf(0xD0.toByte(), 0xCF.toByte(), 0x11, 0xE0.toByte(), 9, 8, 7, 6)
        parts["xl/pivotTables/pivotTable1.xml"] = "<pivotTableDefinition name=\"PT1\"/>".toByteArray()
        parts["customXml/item1.xml"] = "<customMeta version=\"42\"/>".toByteArray()
        return parts
    }

    private fun openXlsxState(file: File, streamThresholdBytes: Long = Long.MAX_VALUE): OfficeEditState {
        val baseline = File.createTempFile("test_base_", ".xlsx", tmp.root)
        file.copyTo(baseline, overwrite = true)
        val parsed = OpcPackage(file).use { pkg -> XlsxParser(pkg, pkg.mainPart()!!).parseEditable() }
        val session = XlsxEditSession(parsed, baseline, streamThresholdBytes)
        return OfficeEditState(enabled = true).apply {
            attach(session, file = file, uri = null, fileName = file.name, overwriteAllowed = true, appCacheDir = tmp.root)
        }
    }

    @Test
    fun editCellsPreservesUntouchedPartsStylesAndCleansCalcChain() = runBlocking {
        val sheetXml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" customAttr="keep-me">
  <sheetData>
    <row r="1"><c r="A1" t="s" s="1"><v>0</v></c><c r="B1" s="1"><v>10</v></c><c r="C1" s="2"><v>5000</v></c><c r="D1" s="2"><f>B1*C1</f><v>50000</v></c></row>
    <row r="2"><c r="A2" t="s"><v>1</v></c><c r="B2" t="b"><v>0</v></c><c r="C2"><f>VLOOKUP(A2,A1:B2,2,FALSE)</f><v>STALE_OLD</v></c></row>
  </sheetData>
  <extLst><ext uri="{1234-KEEP}"><custom/></ext></extLst>
</worksheet>"""
        val originalParts = sampleWorkbookParts(sheetXml)
        val file = buildZip("test.xlsx", originalParts)
        val state = openXlsxState(file)

        assertTrue(state.isEditable)
        assertEquals(OfficeFormat.XLSX, state.format)
        assertEquals("Sản phẩm", state.rawCell(0, 0, 0))
        assertEquals("5000", state.rawCell(0, 0, 2))
        assertEquals("=B1*C1", state.rawCell(0, 0, 3))

        // Edit text with leading/trailing spaces (inlineStr + xml:space="preserve"), number, bool, formula, and new row.
        assertTrue(state.setCell(0, 0, 0, "  Tên hàng mới  "))
        assertTrue(state.setCell(0, 0, 1, "20"))
        assertTrue(state.setCell(0, 1, 1, "TRUE"))
        assertTrue(state.setCell(0, 2, 0, "00123")) // Leading zero stays text!
        assertTrue(state.setCell(0, 2, 1, "=D1+500"))

        // Live recalculation preserves style (#,##0 bold green on D1 -> "100,000").
        val live = (state.document as Workbook).sheets[0]
        assertEquals("100,000", live.cell(0, 3)?.text)
        assertTrue(live.cell(0, 3)!!.style.bold)
        assertEquals("100500", live.cell(2, 1)?.text)

        assertEquals(SaveResult.Saved, state.saveTo(file))
        assertFalse(state.isDirty)

        // 1. All untouched parts survived byte-for-byte!
        for (p in listOf("xl/media/image1.png", "xl/charts/chart1.xml", "xl/vbaProject.bin", "xl/pivotTables/pivotTable1.xml", "customXml/item1.xml", "xl/styles.xml")) {
            assertArrayEquals("Part $p changed!", originalParts[p], readZipPart(file, p))
        }

        // 2. calcChain.xml deleted along with its relationship and Content_Types override!
        assertNull(readZipPart(file, "xl/calcChain.xml"))
        val wbRelsText = String(readZipPart(file, "xl/_rels/workbook.xml.rels")!!)
        assertFalse(wbRelsText.contains("calcChain"))
        val ctText = String(readZipPart(file, "[Content_Types].xml")!!)
        assertFalse(ctText.contains("calcChain"))

        // 3. workbook.xml sets fullCalcOnLoad="1"!
        val wbDoc = XmlDom.parse(readZipPart(file, "xl/workbook.xml")!!)
        val calcPr = XmlDom.firstChild(wbDoc.documentElement, "calcPr")
        assertNotNull(calcPr)
        assertEquals("1", calcPr!!.getAttribute("fullCalcOnLoad"))

        // 4. sheet1.xml preserves customAttr, extLst, style `s`, inlineStr xml:space="preserve", and clears stale VLOOKUP <v>!
        val s1Text = String(readZipPart(file, "xl/worksheets/sheet1.xml")!!)
        assertTrue(s1Text.contains("customAttr=\"keep-me\""))
        assertTrue(s1Text.contains("{1234-KEEP}"))
        assertTrue(s1Text.contains("t=\"inlineStr\""))
        assertTrue(s1Text.contains("xml:space=\"preserve\""))
        assertFalse("Stale VLOOKUP cached <v> should be stripped", s1Text.contains("STALE_OLD"))
        assertTrue("VLOOKUP formula must remain intact", s1Text.contains("VLOOKUP(A2,A1:B2,2,FALSE)"))

        // 5. Reopen via OfficeReader matches completely!
        val reopened = (OfficeReader.read(file) as Workbook).sheets[0]
        assertEquals("  Tên hàng mới  ", reopened.cell(0, 0)?.text)
        assertTrue(reopened.cell(0, 0)!!.style.bold)
        assertEquals("20", reopened.cell(0, 1)?.text)
        assertEquals("100,000", reopened.cell(0, 3)?.text)
        assertTrue(reopened.cell(0, 3)!!.style.bold)
        assertEquals(CellKind.BOOLEAN, reopened.cell(1, 1)?.kind)
        assertEquals("TRUE", reopened.cell(1, 1)?.text)
        assertEquals(CellKind.TEXT, reopened.cell(2, 0)?.kind)
        assertEquals("00123", reopened.cell(2, 0)?.text)
        assertEquals("100500", reopened.cell(2, 1)?.text)

        // 6. Undo all edits + save restores original values cleanly (immutable baseline snapshot works!).
        repeat(5) { assertTrue(state.undo()) }
        assertEquals(SaveResult.Saved, state.saveTo(file))
        val reverted = (OfficeReader.read(file) as Workbook).sheets[0]
        assertEquals("Sản phẩm", reverted.cell(0, 0)?.text)
        assertEquals("50,000", reverted.cell(0, 3)?.text)
        assertNull(reverted.cell(2, 0))
    }

    @Test
    fun editingSharedFormulaMasterExpandsFollowersWithoutLoss() = runBlocking {
        val sheetXml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1"><v>2</v></c><c r="B1"><v>100</v></c><c r="C1"><f t="shared" ref="C1:C3" si="0">A1*B1</f><v>200</v></c></row>
    <row r="2"><c r="A2"><v>3</v></c><c r="B2"><v>100</v></c><c r="C2"><f t="shared" si="0"/><v>300</v></c></row>
    <row r="3"><c r="A3"><v>4</v></c><c r="B3"><v>100</v></c><c r="C3"><f t="shared" si="0"/><v>400</v></c></row>
  </sheetData>
</worksheet>"""
        val fileDom = buildZip("shared_dom.xlsx", sampleWorkbookParts(sheetXml))
        val fileStream = buildZip("shared_stream.xlsx", sampleWorkbookParts(sheetXml))

        // Verify BOTH DOM patcher AND Streaming patcher (threshold = 0) handle shared formula expansion identically!
        for ((file, threshold) in listOf(fileDom to Long.MAX_VALUE, fileStream to 0L)) {
            val state = openXlsxState(file, streamThresholdBytes = threshold)
            // Follower C2 and C3 show expanded formulas in Formula Bar!
            assertEquals("=A2*B2", state.rawCell(0, 1, 2))
            assertEquals("=A3*B3", state.rawCell(0, 2, 2))

            // Overwrite master C1 with a plain number AND update A2 -> 10.
            assertTrue(state.setCell(0, 0, 2, "999"))
            assertTrue(state.setCell(0, 1, 0, "10"))
            assertEquals(SaveResult.Saved, state.saveTo(file))

            val sXml = String(readZipPart(file, "xl/worksheets/sheet1.xml")!!)
            assertFalse("Dangling shared formula si=0 should be expanded", sXml.contains("si=\"0\""))
            assertTrue("Follower C2 should have explicit formula A2*B2", sXml.contains("<f>A2*B2</f>"))
            assertTrue("Follower C3 should have explicit formula A3*B3", sXml.contains("<f>A3*B3</f>"))

            val reopened = (OfficeReader.read(file) as Workbook).sheets[0]
            assertEquals("999", reopened.cell(0, 2)?.text)
            assertEquals("1000", reopened.cell(1, 2)?.text)
            assertEquals("400", reopened.cell(2, 2)?.text)
        }
    }

    @Test
    fun realSampleMauExcelRoundTripPreservesChartsAndStyles() = runBlocking {
        val sample = File("../sample/src/main/assets/samples/mau_excel.xlsx")
        if (!sample.exists()) return@runBlocking
        val copy = File(tmp.root, "mau_excel.xlsx")
        sample.copyTo(copy, overwrite = true)

        val before = OfficeReader.read(copy) as Workbook
        val beforeSheets = before.sheets.size
        val beforeCharts = before.sheets.sumOf { it.charts.size }

        val opened = OfficeReader.readEditable(copy, workDir = tmp.root)
        assertNotNull(opened.session)
        val state = OfficeEditState(enabled = true)
        state.attach(opened.session, file = copy, uri = null, fileName = copy.name, overwriteAllowed = true, appCacheDir = tmp.root)

        assertTrue(state.setCell(0, 0, 0, "Tiêu đề đã sửa"))
        assertEquals(SaveResult.Saved, state.saveTo(copy))
        state.detach()

        val after = OfficeReader.read(copy) as Workbook
        assertEquals(beforeSheets, after.sheets.size)
        assertEquals(beforeCharts, after.sheets.sumOf { it.charts.size })
        assertEquals("Tiêu đề đã sửa", after.sheets[0].cell(0, 0)?.text)
    }

    @Test
    fun styleEditIsolatesSharedXfAndPreservesNumFmtAndUndo() = runBlocking {
        val sheetXml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" s="2"><v>5000</v></c><c r="B1" s="2"><v>12000</v></c></row>
  </sheetData>
</worksheet>"""
        val fileDom = buildZip("style_dom.xlsx", sampleWorkbookParts(sheetXml))
        val fileStream = buildZip("style_stream.xlsx", sampleWorkbookParts(sheetXml))

        // Verify BOTH DOM and Streaming paths isolate styles and preserve original number format (#,##0).
        for ((file, threshold) in listOf(fileDom to Long.MAX_VALUE, fileStream to 0L)) {
            val state = openXlsxState(file, streamThresholdBytes = threshold)
            assertTrue(state.supportsStyleEdit)
            val red = 0xFFD93025.toInt()
            val yellow = 0xFFFFF2CC.toInt()
            assertTrue(
                state.updateCellStyle(
                    0, 0, 0,
                    CellStylePatch(
                        bold = false,
                        italic = true,
                        underline = true,
                        color = red,
                        fill = yellow,
                        hAlign = CellHAlign.CENTER,
                        vAlign = VAlign.CENTER,
                        wrap = true,
                    ),
                ),
            )

            // Live isolation check: A1 changed, B1 (which shared s="2") is completely untouched!
            val live = (state.document as Workbook).sheets[0]
            assertEquals("5,000", live.cell(0, 0)?.text)
            assertFalse(live.cell(0, 0)!!.style.bold)
            assertTrue(live.cell(0, 0)!!.style.italic)
            assertTrue(live.cell(0, 0)!!.style.underline)
            assertEquals(red, live.cell(0, 0)!!.style.color)
            assertEquals(yellow, live.cell(0, 0)!!.style.fill)
            assertEquals(CellHAlign.CENTER, live.cell(0, 0)!!.style.hAlign)
            assertEquals(VAlign.CENTER, live.cell(0, 0)!!.style.vAlign)
            assertTrue(live.cell(0, 0)!!.style.wrap)

            assertTrue(live.cell(0, 1)!!.style.bold)
            assertFalse(live.cell(0, 1)!!.style.italic)
            assertEquals(0xFF107C41.toInt(), live.cell(0, 1)!!.style.color)
            assertNull(live.cell(0, 1)!!.style.fill)

            assertEquals(SaveResult.Saved, state.saveTo(file))

            // Reopen from saved ZIP: A1 keeps numFmt (#,##0) + new style; B1 stays completely untouched!
            val reopened = (OfficeReader.read(file) as Workbook).sheets[0]
            val a1 = reopened.cell(0, 0)!!
            val b1 = reopened.cell(0, 1)!!
            assertEquals("5,000", a1.text)
            assertFalse(a1.style.bold)
            assertTrue(a1.style.italic)
            assertTrue(a1.style.underline)
            assertEquals(red, a1.style.color)
            assertEquals(yellow, a1.style.fill)
            assertEquals(CellHAlign.CENTER, a1.style.hAlign)
            assertEquals(VAlign.CENTER, a1.style.vAlign)
            assertTrue(a1.style.wrap)

            assertEquals("12,000", b1.text)
            assertTrue(b1.style.bold)
            assertFalse(b1.style.italic)
            assertEquals(0xFF107C41.toInt(), b1.style.color)
            assertNull(b1.style.fill)

            // Undo restores A1 to original s="2" style cleanly.
            assertTrue(state.undo())
            assertTrue((state.document as Workbook).sheets[0].cell(0, 0)!!.style.bold)
            assertNull((state.document as Workbook).sheets[0].cell(0, 0)!!.style.fill)
        }
    }

    @Test
    fun stylesXmlDeduplicatesRepeatedFontsFillsAndCellXfs() = runBlocking {
        val sheetXml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c><c r="C1"><v>3</v></c><c r="D1"><v>4</v></c><c r="E1"><v>5</v></c></row>
  </sheetData>
</worksheet>"""
        val file = buildZip("dedup.xlsx", sampleWorkbookParts(sheetXml))
        val origStyles = XmlDom.parse(readZipPart(file, "xl/styles.xml")!!)
        val origFonts = XmlDom.childElements(XmlDom.firstChild(origStyles.documentElement, "fonts")!!, "font").size
        val origFills = XmlDom.childElements(XmlDom.firstChild(origStyles.documentElement, "fills")!!, "fill").size
        val origXfs = XmlDom.childElements(XmlDom.firstChild(origStyles.documentElement, "cellXfs")!!, "xf").size

        val state = openXlsxState(file)
        val patch = CellStylePatch(bold = true, color = 0xFFD93025.toInt(), fill = 0xFFFFF2CC.toInt(), hAlign = CellHAlign.RIGHT)
        for (c in 0..4) assertTrue(state.updateCellStyle(0, 0, c, patch))
        assertEquals(SaveResult.Saved, state.saveTo(file))

        val patchedStyles = XmlDom.parse(readZipPart(file, "xl/styles.xml")!!)
        val fontsEl = XmlDom.firstChild(patchedStyles.documentElement, "fonts")!!
        val fillsEl = XmlDom.firstChild(patchedStyles.documentElement, "fills")!!
        val xfsEl = XmlDom.firstChild(patchedStyles.documentElement, "cellXfs")!!
        val newFonts = XmlDom.childElements(fontsEl, "font").size
        val newFills = XmlDom.childElements(fillsEl, "fill").size
        val newXfs = XmlDom.childElements(xfsEl, "xf").size

        // All 5 identically formatted cells share ONE new font, ONE new fill, and ONE new xf!
        assertEquals(origFonts + 1, newFonts)
        assertEquals(origFills + 1, newFills)
        assertEquals(origXfs + 1, newXfs)
        assertEquals(newFonts.toString(), fontsEl.getAttribute("count"))
        assertEquals(newFills.toString(), fillsEl.getAttribute("count"))
        assertEquals(newXfs.toString(), xfsEl.getAttribute("count"))

        // Style-only edit leaves calcChain.xml untouched.
        assertNotNull(readZipPart(file, "xl/calcChain.xml"))

        val reopened = (OfficeReader.read(file) as Workbook).sheets[0]
        for (c in 0..4) {
            val st = reopened.cell(0, c)!!.style
            assertTrue(st.bold)
            assertEquals(0xFFD93025.toInt(), st.color)
            assertEquals(0xFFFFF2CC.toInt(), st.fill)
            assertEquals(CellHAlign.RIGHT, st.hAlign)
        }
    }

    @Test
    fun insertAndDeleteRowsShiftMergesLinksCommentsDrawingCfAndFormulas() = runBlocking {
        val sheetXml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dimension ref="A1:D4"/>
  <sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" state="frozen"/></sheetView></sheetViews>
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr" s="1"><is><t>Title</t></is></c><c r="B1"><v>100</v></c></row>
    <row r="2"><c r="A2" t="inlineStr"><is><t>Item 1</t></is></c><c r="B2"><v>10</v></c><c r="C2"><f>${'$'}B${'$'}1+B2</f><v>110</v></c></row>
    <row r="3"><c r="A3" t="inlineStr"><is><t>Item 2</t></is></c><c r="B3"><v>20</v></c><c r="C3"><f>${'$'}B${'$'}1+B3</f><v>120</v></c></row>
    <row r="4"><c r="A4" t="inlineStr"><is><t>Total</t></is></c><c r="C4"><f>SUM(C2:C3)</f><v>230</v></c></row>
  </sheetData>
  <mergeCells count="2">
    <mergeCell ref="A1:D1"/>
    <mergeCell ref="A4:B4"/>
  </mergeCells>
  <conditionalFormatting sqref="C2:C4">
    <cfRule type="cellIs" operator="greaterThan" priority="1"><formula>100</formula></cfRule>
  </conditionalFormatting>
  <hyperlinks>
    <hyperlink ref="A3" r:id="rIdLink1"/>
  </hyperlinks>
  <drawing r:id="rIdDraw1"/>
</worksheet>"""
        val parts = sampleWorkbookParts(sheetXml)
        parts["xl/worksheets/_rels/sheet1.xml.rels"] = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdLink1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com" TargetMode="External"/>
  <Relationship Id="rIdComm1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/>
  <Relationship Id="rIdTComm1" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/>
  <Relationship Id="rIdDraw1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>""".toByteArray()
        parts["xl/comments1.xml"] = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <authors><author>Tung</author></authors>
  <commentList><comment ref="B3" authorId="0"><text><t>Ghi chu B3</t></text></comment></commentList>
</comments>""".toByteArray()
        parts["xl/threadedComments/threadedComment1.xml"] = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">
  <threadedComment ref="C3" dT="2026-12-20T10:00:00" personId="{P1}" id="{T1}"><text>Thread C3</text></threadedComment>
</ThreadedComments>""".toByteArray()
        parts["xl/drawings/drawing1.xml"] = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
  </xdr:twoCellAnchor>
</xdr:wsDr>""".toByteArray()

        val file = buildZip("row_ops.xlsx", parts)
        val state = openXlsxState(file)
        assertTrue(state.supportsRowEdit)
        assertTrue(state.supportsColEdit)

        // 1. Insert a row at index 2 (above "Item 2" at row 3).
        assertTrue(state.insertRow(0, 2))
        assertTrue(state.setCell(0, 2, 0, "Item New"))
        assertTrue(state.setCell(0, 2, 1, "5"))
        assertTrue(state.setCell(0, 2, 2, "=${'$'}B${'$'}1+B3"))

        // Verify live grid & formula recalculation before saving.
        val live = (state.document as Workbook).sheets[0]
        assertEquals(5, live.rowCount)
        assertEquals("105", live.cell(2, 2)?.text)
        assertEquals("=${'$'}B${'$'}1+B4", state.rawCell(0, 3, 2))
        assertEquals("=SUM(C2:C4)", state.rawCell(0, 4, 2))
        assertEquals("335", live.cell(4, 2)?.text)
        assertEquals(listOf(CellRange(0, 0, 0, 3), CellRange(4, 0, 4, 1)), live.merges)
        assertEquals(CellRange(3, 0, 3, 0), live.links.single().range)
        assertEquals(listOf(3 to 2, 3 to 1), live.comments.map { it.row to it.col })

        // Save and verify XML parts + reopened Workbook match completely.
        assertEquals(SaveResult.Saved, state.saveTo(file))
        val s1Xml = String(readZipPart(file, "xl/worksheets/sheet1.xml")!!)
        assertTrue(s1Xml.contains("ref=\"A1:D1\""))
        assertTrue(s1Xml.contains("ref=\"A5:B5\""))
        assertTrue(s1Xml.contains("sqref=\"C2:C5\""))
        assertTrue(s1Xml.contains("ref=\"A4\""))
        val commXml = String(readZipPart(file, "xl/comments1.xml")!!)
        assertTrue(commXml.contains("ref=\"B4\""))
        val tCommXml = String(readZipPart(file, "xl/threadedComments/threadedComment1.xml")!!)
        assertTrue(tCommXml.contains("ref=\"C4\""))
        val drawXml = String(readZipPart(file, "xl/drawings/drawing1.xml")!!)
        assertTrue(drawXml.contains("<xdr:row>3</xdr:row>"))
        assertTrue(drawXml.contains("<xdr:row>6</xdr:row>"))

        val reopened1 = (OfficeReader.read(file) as Workbook).sheets[0]
        assertEquals(5, reopened1.rowCount)
        assertEquals("Item New", reopened1.cell(2, 0)?.text)
        assertEquals("Item 2", reopened1.cell(3, 0)?.text)
        assertEquals("335", reopened1.cell(4, 2)?.text)
        assertEquals(listOf(CellRange(0, 0, 0, 3), CellRange(4, 0, 4, 1)), reopened1.merges)
        assertEquals(CellRange(3, 0, 3, 0), reopened1.links.single().range)
        assertEquals(listOf(3 to 2, 3 to 1), reopened1.comments.map { it.row to it.col })

        // 2. Delete row index 3 ("Item 2", which carries the hyperlink and comments): SUM shrinks to 215.
        assertTrue(state.deleteRow(0, 3))
        assertEquals("=SUM(C2:C3)", state.rawCell(0, 3, 2))
        assertEquals("215", (state.document as Workbook).sheets[0].cell(3, 2)?.text)
        assertEquals(SaveResult.Saved, state.saveTo(file))

        val reopened2 = (OfficeReader.read(file) as Workbook).sheets[0]
        assertEquals(4, reopened2.rowCount)
        assertEquals("215", reopened2.cell(3, 2)?.text)
        assertEquals(listOf(CellRange(0, 0, 0, 3), CellRange(3, 0, 3, 1)), reopened2.merges)
        assertTrue(reopened2.links.isEmpty())
        assertTrue(reopened2.comments.isEmpty())

        // 3. Undo all 5 steps restores the exact original 4 rows, formulas, hyperlink, and comments.
        repeat(5) { assertTrue(state.undo()) }
        val undone = (state.document as Workbook).sheets[0]
        assertEquals(4, undone.rowCount)
        assertEquals("Item 2", undone.cell(2, 0)?.text)
        assertEquals("230", undone.cell(3, 2)?.text)
        assertEquals(CellRange(2, 0, 2, 0), undone.links.single().range)
        assertEquals(listOf(2 to 2, 2 to 1), undone.comments.map { it.row to it.col })
    }
}
