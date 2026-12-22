package com.officeviewer

import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.edit.XmlDom
import com.officeviewer.internal.xlsx.XlsxEditSession
import com.officeviewer.internal.xlsx.XlsxParser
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

class XlsxCommentEditTest {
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

    private fun readPart(file: File, path: String): String? =
        ZipFile(file).use { z -> z.getEntry(path)?.let { String(z.getInputStream(it).readBytes()) } }

    private fun partNames(file: File): Set<String> =
        ZipFile(file).use { z -> z.entries().asSequence().map { it.name }.toSet() }

    private fun openState(file: File, author: String = "Tùng"): OfficeEditState {
        val baseline = File.createTempFile("cm_base_", ".xlsx", tmp.root)
        file.copyTo(baseline, overwrite = true)
        val parsed = OpcPackage(file).use { pkg -> XlsxParser(pkg, pkg.mainPart()!!).parseEditable() }
        return OfficeEditState(enabled = true, commentAuthor = author).apply {
            attach(XlsxEditSession(parsed, baseline), file = file, uri = null, fileName = file.name, overwriteAllowed = true, appCacheDir = tmp.root)
        }
    }

    private fun baseParts(sheetXml: String, extraContentTypes: String = ""): LinkedHashMap<String, ByteArray> {
        val parts = LinkedHashMap<String, ByteArray>()
        parts["[Content_Types].xml"] = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  $extraContentTypes
</Types>""".toByteArray()
        parts["_rels/.rels"] = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>""".toByteArray()
        parts["xl/workbook.xml"] = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>""".toByteArray()
        parts["xl/_rels/workbook.xml.rels"] = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>""".toByteArray()
        parts["xl/worksheets/sheet1.xml"] = sheetXml.toByteArray()
        parts["xl/media/image1.png"] = byteArrayOf(0x89.toByte(), 0x50, 0x4E, 0x47, 1, 2, 3)
        return parts
    }

    @Test
    fun addCommentToSheetWithoutCommentsCreatesPartsRelsAndContentTypes() = runBlocking {
        val sheetXml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>Tên</t></is></c></row>
    <row r="2"><c r="A2" t="inlineStr"><is><t>Bút</t></is></c><c r="B2"><v>12</v></c></row>
  </sheetData>
  <pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
  <tableParts count="0"/>
</worksheet>"""
        val parts = baseParts(sheetXml)
        val file = buildZip("no_comments.xlsx", parts)
        val state = openState(file)
        assertTrue(state.supportsCommentEdit)
        assertNull(state.cellComment(0, 1, 1))

        assertTrue(state.setComment(0, 1, 1, "Giá đã gồm VAT\nDòng hai"))
        assertTrue(state.isDirty)
        val live = (state.document as Workbook).sheets[0]
        val added = live.comments.single()
        assertEquals(1 to 1, added.row to added.col)
        assertEquals("Tùng", added.author)
        assertEquals("Giá đã gồm VAT\nDòng hai", added.text)
        assertEquals("Giá đã gồm VAT\nDòng hai", state.cellComment(0, 1, 1))

        assertEquals(SaveResult.Saved, state.saveTo(file))
        assertFalse(state.isDirty)

        // New parts exist and are wired through the sheet rels, content types and <legacyDrawing>.
        val names = partNames(file)
        assertTrue(names.toString(), "xl/comments1.xml" in names)
        assertTrue(names.toString(), "xl/drawings/vmlDrawing1.vml" in names)
        val rels = XmlDom.parse(readPart(file, "xl/worksheets/_rels/sheet1.xml.rels")!!.toByteArray())
        val relEls = XmlDom.childElements(rels.documentElement, "Relationship")
        val commentsRel = relEls.single { it.getAttribute("Type").endsWith("/comments") }
        val vmlRel = relEls.single { it.getAttribute("Type").endsWith("/vmlDrawing") }
        assertEquals("../comments1.xml", commentsRel.getAttribute("Target"))
        assertEquals("../drawings/vmlDrawing1.vml", vmlRel.getAttribute("Target"))

        val ct = readPart(file, "[Content_Types].xml")!!
        assertTrue(ct, ct.contains("PartName=\"/xl/comments1.xml\""))
        assertTrue(ct, ct.contains("application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"))
        assertTrue(ct, ct.contains("Extension=\"vml\""))

        val sheet = readPart(file, "xl/worksheets/sheet1.xml")!!
        val legacy = Regex("<legacyDrawing [^>]*id=\"([^\"]+)\"").find(sheet)
        assertNotNull(sheet, legacy)
        assertEquals(vmlRel.getAttribute("Id"), legacy!!.groupValues[1])
        // legacyDrawing sits after pageMargins and before tableParts (CT_Worksheet order).
        assertTrue(sheet.indexOf("<pageMargins") < sheet.indexOf("<legacyDrawing"))
        assertTrue(sheet.indexOf("<legacyDrawing") < sheet.indexOf("<tableParts"))

        val comments = readPart(file, "xl/comments1.xml")!!
        assertTrue(comments, comments.contains("<author>Tùng</author>"))
        assertTrue(comments, comments.contains("ref=\"B2\""))
        val vml = readPart(file, "xl/drawings/vmlDrawing1.vml")!!
        assertTrue(vml, vml.contains("ObjectType=\"Note\""))
        assertTrue(vml, vml.contains("<x:Row>1</x:Row>"))
        assertTrue(vml, vml.contains("<x:Column>1</x:Column>"))
        assertTrue(vml, vml.contains("_x0000_t202"))

        // Untouched parts survive byte-for-byte.
        ZipFile(file).use { z ->
            assertArrayEquals(parts["xl/media/image1.png"], z.getInputStream(z.getEntry("xl/media/image1.png")).readBytes())
        }

        val reopened = (OfficeReader.read(file) as Workbook).sheets[0]
        val back = reopened.comments.single()
        assertEquals(1 to 1, back.row to back.col)
        assertEquals("Tùng", back.author)
        assertEquals("Giá đã gồm VAT\nDòng hai", back.text)
        assertEquals("12", reopened.cell(1, 1)?.text)

        // Undo removes the comment; Redo brings it back.
        assertTrue(state.undo())
        assertTrue((state.document as Workbook).sheets[0].comments.isEmpty())
        assertNull(state.cellComment(0, 1, 1))
        assertTrue(state.redo())
        assertEquals("Giá đã gồm VAT\nDòng hai", state.cellComment(0, 1, 1))
        assertFalse(state.isDirty)

        // A second comment on the saved file reuses the parts created above.
        val state2 = openState(file, author = "")
        assertTrue(state2.setComment(0, 0, 0, "Không tác giả"))
        assertEquals(SaveResult.Saved, state2.saveTo(file))
        assertFalse("xl/comments2.xml" in partNames(file))
        val again = (OfficeReader.read(file) as Workbook).sheets[0].comments.sortedBy { it.row }
        assertEquals(listOf("Không tác giả", "Giá đã gồm VAT\nDòng hai"), again.map { it.text })
        val vml2 = readPart(file, "xl/drawings/vmlDrawing1.vml")!!
        assertEquals(2, Regex("ObjectType=\"Note\"").findAll(vml2).count())
        val ids = Regex("id=\"(_x0000_s\\d+)\"").findAll(vml2).map { it.groupValues[1] }.toList()
        assertEquals(ids.toSet().size, ids.size)
    }

    private fun sheetWithComments(): LinkedHashMap<String, ByteArray> {
        val sheetXml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="1"><c r="A1"><v>1</v></c></row>
    <row r="2"><c r="B2"><v>2</v></c></row>
    <row r="3"><c r="C3"><v>3</v></c></row>
    <row r="4"><c r="D4"><v>4</v></c></row>
  </sheetData>
  <legacyDrawing r:id="rIdVml"/>
</worksheet>"""
        val parts = baseParts(
            sheetXml,
            """<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>
  <Override PartName="/xl/comments7.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>
  <Override PartName="/xl/threadedComments/threadedComment1.xml" ContentType="application/vnd.ms-excel.threadedcomments+xml"/>
  <Override PartName="/xl/persons/person.xml" ContentType="application/vnd.ms-excel.person+xml"/>""",
        )
        parts["xl/_rels/workbook.xml.rels"] = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId9" Type="http://schemas.microsoft.com/office/2017/10/relationships/person" Target="persons/person.xml"/>
</Relationships>""".toByteArray()
        parts["xl/persons/person.xml"] = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><person displayName="Lan" id="{P1}" userId="lan" providerId="None"/></personList>""".toByteArray()
        parts["xl/worksheets/_rels/sheet1.xml.rels"] = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdVml" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing3.vml"/>
  <Relationship Id="rIdCm" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments7.xml"/>
  <Relationship Id="rIdTc" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/>
</Relationships>""".toByteArray()
        parts["xl/comments7.xml"] = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <authors><author>Minh</author><author>tc={T1}</author></authors>
  <commentList>
    <comment ref="B2" authorId="0"><text><r><rPr><b/><sz val="9"/></rPr><t>Minh:</t></r><r><rPr><sz val="9"/></rPr><t xml:space="preserve">
Ghi chú B2</t></r></text></comment>
    <comment ref="C3" authorId="0"><text><t>Ghi chú C3</t></text></comment>
    <comment ref="D4" authorId="1"><text><t>[Threaded comment] Thread D4</t></text></comment>
  </commentList>
</comments>""".toByteArray()
        parts["xl/threadedComments/threadedComment1.xml"] = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">
  <threadedComment ref="D4" dT="2026-12-20T10:00:00.00" personId="{P1}" id="{T1}"><text>Thread D4</text></threadedComment>
  <threadedComment ref="D4" dT="2026-12-20T11:00:00.00" personId="{P1}" id="{T2}" parentId="{T1}"><text>Trả lời D4</text></threadedComment>
</ThreadedComments>""".toByteArray()
        parts["xl/drawings/vmlDrawing3.vml"] = """<xml xmlns:v="urn:schemas-microsoft-com:vml"
 xmlns:o="urn:schemas-microsoft-com:office:office"
 xmlns:x="urn:schemas-microsoft-com:office:excel">
 <o:shapelayout v:ext="edit">
  <o:idmap v:ext="edit" data="3"/>
 </o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202"
  path="m,l,21600r21600,l21600,xe">
  <v:stroke joinstyle="miter"/>
  <v:path gradientshapeok="t" o:connecttype="rect"/>
 </v:shapetype><v:shape id="_x0000_s3073" type="#_x0000_t202" style='position:absolute;visibility:hidden' fillcolor="#ffffe1" o:insetmode="auto">
  <v:textbox style='mso-direction-alt:auto'><div style='text-align:left'></div></v:textbox>
  <x:ClientData ObjectType="Note">
   <x:MoveWithCells/>
   <x:Anchor>
    2, 15, 0, 10, 4, 15, 4, 4</x:Anchor>
   <x:AutoFill>False</x:AutoFill>
   <x:Row>1</x:Row>
   <x:Column>1</x:Column>
  </x:ClientData>
 </v:shape><v:shape id="_x0000_s3074" type="#_x0000_t202" style='position:absolute;visibility:hidden' fillcolor="#ffffe1" o:insetmode="auto">
  <x:ClientData ObjectType="Note">
   <x:Anchor>
    3, 15, 1, 10, 5, 15, 5, 4</x:Anchor>
   <x:Row>2</x:Row>
   <x:Column>2</x:Column>
  </x:ClientData>
 </v:shape><v:shape id="_x0000_s3075" type="#_x0000_t202" style='position:absolute;visibility:hidden' fillcolor="#ffffe1" o:insetmode="auto">
  <x:ClientData ObjectType="Note">
   <x:Anchor>
    4, 15, 2, 10, 6, 15, 6, 4</x:Anchor>
   <x:Row>3</x:Row>
   <x:Column>3</x:Column>
  </x:ClientData>
 </v:shape></xml>""".toByteArray()
        return parts
    }

    @Test
    fun editAndDeleteExistingCommentsOnlyPatchTargetedEntries() = runBlocking {
        val parts = sheetWithComments()
        val file = buildZip("with_comments.xlsx", parts)
        val state = openState(file)
        assertEquals("Ghi chú B2", state.cellComment(0, 1, 1))
        assertEquals("Thread D4", state.cellComment(0, 3, 3))

        assertTrue(state.setComment(0, 1, 1, "B2 đã sửa"))
        assertTrue(state.setComment(0, 2, 2, null))
        assertTrue(state.setComment(0, 3, 3, "Thread D4 mới"))
        assertTrue(state.setComment(0, 0, 0, "Mới ở A1"))
        // No-op edits create no history step.
        assertFalse(state.setComment(0, 1, 1, "B2 đã sửa"))
        assertFalse(state.setComment(0, 0, 3, ""))

        val live = (state.document as Workbook).sheets[0].comments
        assertEquals(setOf(0 to 0, 1 to 1, 3 to 3), live.map { it.row to it.col }.toSet())
        assertEquals("Minh", live.single { it.row == 1 }.author)
        assertEquals(listOf("Thread D4 mới", "Trả lời D4"), live.filter { it.row == 3 }.map { it.text })

        assertEquals(SaveResult.Saved, state.saveTo(file))

        // No new parts, no duplicated rels or content types, worksheet and persons untouched.
        assertEquals(partNames(buildZip("orig_copy.xlsx", parts)), partNames(file))
        assertEquals(String(parts["xl/worksheets/_rels/sheet1.xml.rels"]!!), readPart(file, "xl/worksheets/_rels/sheet1.xml.rels"))
        assertEquals(String(parts["[Content_Types].xml"]!!), readPart(file, "[Content_Types].xml"))
        assertEquals(String(parts["xl/worksheets/sheet1.xml"]!!), readPart(file, "xl/worksheets/sheet1.xml"))
        assertEquals(String(parts["xl/persons/person.xml"]!!), readPart(file, "xl/persons/person.xml"))

        val comments = readPart(file, "xl/comments7.xml")!!
        assertFalse(comments, comments.contains("ref=\"C3\""))
        assertTrue(comments, comments.contains("ref=\"A1\""))
        assertTrue(comments, comments.contains("<author>Tùng</author>"))
        // The edited B2 note keeps its original author (authorId 0 = Minh).
        assertTrue(comments, Regex("<comment authorId=\"0\" ref=\"B2\">|<comment ref=\"B2\" authorId=\"0\">").containsMatchIn(comments))
        val threaded = readPart(file, "xl/threadedComments/threadedComment1.xml")!!
        assertTrue(threaded, threaded.contains("Thread D4 mới"))
        assertTrue(threaded, threaded.contains("Trả lời D4"))

        val vml = readPart(file, "xl/drawings/vmlDrawing3.vml")!!
        val noteRows = Regex("<x:Row>(\\d+)</x:Row>\\s*<x:Column>(\\d+)</x:Column>").findAll(vml)
            .map { it.groupValues[1].toInt() to it.groupValues[2].toInt() }.toSet()
        assertEquals(setOf(0 to 0, 1 to 1, 3 to 3), noteRows)
        assertTrue(vml, vml.contains("_x0000_s3073"))
        assertFalse(vml, vml.contains("_x0000_s3074"))
        assertTrue(vml, vml.contains("_x0000_s3076"))

        val reopened = (OfficeReader.read(file) as Workbook).sheets[0].comments
        assertEquals("Mới ở A1", reopened.single { it.row == 0 }.text)
        assertEquals("B2 đã sửa", reopened.single { it.row == 1 }.text)
        assertEquals("Minh", reopened.single { it.row == 1 }.author)
        assertTrue(reopened.none { it.row == 2 })
        assertEquals(listOf("Thread D4 mới", "Trả lời D4"), reopened.filter { it.row == 3 }.map { it.text })

        // Undo all four steps returns to the original comment set; saving again writes it back.
        repeat(4) { assertTrue(state.undo()) }
        assertEquals("Ghi chú C3", state.cellComment(0, 2, 2))
        assertNull(state.cellComment(0, 0, 0))
        assertEquals(SaveResult.Saved, state.saveTo(file))
        val restored = (OfficeReader.read(file) as Workbook).sheets[0].comments
        assertEquals(listOf("Ghi chú B2", "Ghi chú C3"), restored.filter { it.row in 1..2 }.sortedBy { it.row }.map { it.text })
        assertTrue(restored.none { it.row == 0 })
    }

    @Test
    fun deletingThreadedCommentRemovesRepliesAndFallbackNote() = runBlocking {
        val file = buildZip("threaded.xlsx", sheetWithComments())
        val state = openState(file)
        assertTrue(state.setComment(0, 3, 3, "   "))
        assertEquals(SaveResult.Saved, state.saveTo(file))
        val threaded = readPart(file, "xl/threadedComments/threadedComment1.xml")!!
        assertFalse(threaded, threaded.contains("ref=\"D4\""))
        assertFalse(readPart(file, "xl/comments7.xml")!!.contains("ref=\"D4\""))
        assertFalse(readPart(file, "xl/drawings/vmlDrawing3.vml")!!.contains("<x:Row>3</x:Row>"))
        assertTrue((OfficeReader.read(file) as Workbook).sheets[0].comments.none { it.row == 3 })
    }

    @Test
    fun commentsFollowRowInsertAndDeleteIncludingVmlAnchors() = runBlocking {
        val file = buildZip("rows.xlsx", sheetWithComments())
        val state = openState(file)
        // Add a comment on a brand-new row, push everything down, then delete the old B2 row.
        assertTrue(state.insertRow(0, 2))
        assertTrue(state.setComment(0, 2, 0, "Hàng mới"))
        assertTrue(state.insertRow(0, 0))
        assertTrue(state.deleteRow(0, 2))

        val live = (state.document as Workbook).sheets[0].comments
        assertEquals(setOf(2 to 0, 3 to 2, 4 to 3), live.map { it.row to it.col }.toSet())
        assertEquals("Hàng mới", state.cellComment(0, 2, 0))

        assertEquals(SaveResult.Saved, state.saveTo(file))
        val comments = readPart(file, "xl/comments7.xml")!!
        assertTrue(comments, comments.contains("ref=\"A3\""))
        assertTrue(comments, comments.contains("ref=\"C4\""))
        assertTrue(comments, comments.contains("ref=\"D5\""))
        assertFalse(comments, comments.contains("ref=\"B2\""))
        val vml = readPart(file, "xl/drawings/vmlDrawing3.vml")!!
        val notes = Regex("<x:Row>(\\d+)</x:Row>\\s*<x:Column>(\\d+)</x:Column>").findAll(vml)
            .map { it.groupValues[1].toInt() to it.groupValues[2].toInt() }.toSet()
        assertEquals(setOf(2 to 0, 3 to 2, 4 to 3), notes)
        // The C3 note anchor (top row 1, bottom row 5) moved down by one in both rows.
        assertTrue(vml, vml.contains("3, 15, 2, 10, 5, 15, 6, 4"))

        val reopened = (OfficeReader.read(file) as Workbook).sheets[0].comments
        assertEquals(setOf(2 to 0, 3 to 2, 4 to 3), reopened.map { it.row to it.col }.toSet())
    }
}
