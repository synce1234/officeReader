package com.officeviewer

import com.officeviewer.internal.NumberFormatter
import com.officeviewer.internal.xml.ByteXmlReader
import com.officeviewer.model.CellKind
import com.officeviewer.model.OfficeDocument
import com.officeviewer.model.Workbook
import org.junit.Assert.assertEquals
import org.junit.Assert.assertNull
import org.junit.Assert.assertTrue
import org.junit.Assert.fail
import org.junit.Rule
import org.junit.Test
import org.junit.rules.TemporaryFolder
import java.io.ByteArrayInputStream
import java.io.File
import java.io.InputStream
import java.io.UnsupportedEncodingException
import java.math.BigDecimal
import java.math.RoundingMode
import java.util.concurrent.CancellationException
import java.util.zip.ZipEntry
import java.util.zip.ZipOutputStream
import kotlin.math.abs
import kotlin.math.floor
import kotlin.math.log10
import kotlin.random.Random

/** The fast reader for large workbooks: same cells as before, a preview, progress and cancel. */
class LargeSheetTest {
    @get:Rule
    val tmp = TemporaryFolder()

    // ---------------------------------------------------------------- workbooks

    private fun xlsx(sheets: List<Pair<String, ByteArray>>, sharedStrings: String? = null, activeTab: Int = 0): File {
        val f = tmp.newFile("book${System.nanoTime()}.xlsx")
        fun ZipOutputStream.put(path: String, bytes: ByteArray) {
            putNextEntry(ZipEntry(path))
            write(bytes)
            closeEntry()
        }
        ZipOutputStream(f.outputStream()).use { z ->
            val types = sheets.indices.joinToString("") {
                """<Override PartName="/xl/worksheets/sheet${it + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"""
            }
            z.put(
                "[Content_Types].xml",
                """<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>$types</Types>""".toByteArray(),
            )
            z.put(
                "_rels/.rels",
                """<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>""".toByteArray(),
            )
            val sheetTags = sheets.indices.joinToString("") { """<sheet name="${sheets[it].first}" sheetId="${it + 1}" r:id="rId${it + 1}"/>""" }
            z.put(
                "xl/workbook.xml",
                """<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView activeTab="$activeTab"/></bookViews><sheets>$sheetTags</sheets></workbook>""".toByteArray(),
            )
            val rels = sheets.indices.joinToString("") {
                """<Relationship Id="rId${it + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${it + 1}.xml"/>"""
            } + (if (sharedStrings != null) """<Relationship Id="rSS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>""" else "")
            z.put(
                "xl/_rels/workbook.xml.rels",
                """<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">$rels</Relationships>""".toByteArray(),
            )
            sheets.forEachIndexed { i, (_, bytes) -> z.put("xl/worksheets/sheet${i + 1}.xml", bytes) }
            sharedStrings?.let { z.put("xl/sharedStrings.xml", it.toByteArray()) }
        }
        return f
    }

    private fun sheetXml(body: String, prefix: String = ""): ByteArray {
        val p = if (prefix.isEmpty()) "" else "$prefix:"
        val ns = if (prefix.isEmpty()) "xmlns" else "xmlns:$prefix"
        return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<!-- a comment with <c> inside -->
<${p}worksheet $ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">$body</${p}worksheet>""".toByteArray()
    }

    private val mixedBody = """
<sheetFormatPr defaultRowHeight="18"/>
<sheetViews><sheetView showGridLines="0"/></sheetViews>
<cols><col min="2" max="3" width="20" customWidth="1"/><col min="4" max="4" width="9" hidden="1"/></cols>
<sheetData>
  <row r="1" ht="30" customHeight="1">
    <c r="A1" t="s"><v>0</v></c>
    <c r="B1" t="s"><v>1</v></c>
    <c r="C1" t="inlineStr"><is><t xml:space="preserve"> a &lt;b&gt; &amp; &#273;&#x1EA1;i </t></is></c>
    <c r="D1"><v>42</v></c>
  </row>
  <row r="3" hidden="1">
    <c r="A3"><v>-1.5</v></c>
    <c r="B3" t="b"><v>1</v></c>
    <c r="C3" t="e"><v>#DIV/0!</v></c>
    <c r="D3" t="str"><f>A3&amp;"x"</f><v><![CDATA[x<y]]></v></c>
  </row>
  <row r="5"><c><v>7</v></c><c t="s"><v>2</v></c></row>
</sheetData>
<mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells>
"""

    private val mixedStrings = """<?xml version="1.0" encoding="UTF-8"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<si><t>Xin chào</t></si>
<si><r><rPr><b/></rPr><t>Đậm</t></r><r><t xml:space="preserve"> thường</t></r><rPh sb="0" eb="1"><t>ignored</t></rPh></si>
<si><t>A_x000D_B</t></si>
</sst>"""

    private fun checkMixed(book: Workbook) {
        val s = book.sheets[0]
        assertEquals("Xin chào", s.cell(0, 0)?.text)
        assertEquals("Đậm thường", s.cell(0, 1)?.text)
        assertEquals(" a <b> & đại ", s.cell(0, 2)?.text)
        assertEquals("42", s.cell(0, 3)?.text)
        assertEquals(CellKind.NUMBER, s.cell(0, 3)?.kind)
        assertEquals("-1.5", s.cell(2, 0)?.text)
        assertEquals("TRUE", s.cell(2, 1)?.text)
        assertEquals("#DIV/0!", s.cell(2, 2)?.text)
        assertEquals("x<y", s.cell(2, 3)?.text)
        // Cells without a reference follow the previous one in the row.
        assertEquals("7", s.cell(4, 0)?.text)
        assertEquals("A\rB", s.cell(4, 1)?.text)
        assertEquals(30f, s.rowHeightsPt[0])
        assertEquals(0f, s.rowHeightsPt[2])
        assertEquals(18f, s.rowHeightsPt[1])
        assertEquals(0f, s.columnWidthsPt[3])
        assertTrue(s.columnWidthsPt[1] > s.columnWidthsPt[0])
        assertEquals(false, s.showGridLines)
        assertTrue(s.merges.any { it.firstRow == 0 && it.firstCol == 0 && it.lastRow == 1 && it.lastCol == 1 })
    }

    @Test
    fun readsCellsLikeBefore() {
        checkMixed(OfficeReader.read(xlsx(listOf("S" to sheetXml(mixedBody)), mixedStrings)) as Workbook)
    }

    @Test
    fun readsPrefixedElements() {
        // Every tag gets the x: prefix; the text inside CDATA stays as it is.
        val body = mixedBody.replace(Regex("<(/?)([a-zA-Z])(?![^\\[]*]]>)")) { m -> "<${m.groupValues[1]}x:${m.groupValues[2]}" }
        checkMixed(OfficeReader.read(xlsx(listOf("S" to sheetXml(body, "x")), mixedStrings)) as Workbook)
    }

    @Test
    fun utf16SheetFallsBackToTheFullParser() {
        val utf16 = String(sheetXml(mixedBody), Charsets.UTF_8).replace("UTF-8", "UTF-16").toByteArray(Charsets.UTF_16)
        checkMixed(OfficeReader.read(xlsx(listOf("S" to utf16), mixedStrings)) as Workbook)
    }

    // ---------------------------------------------------------------- large sheets

    private fun bigSheet(rows: Int): ByteArray {
        val sb = StringBuilder("<sheetData>")
        for (r in 1..rows) {
            sb.append("<row r=\"").append(r).append("\">")
            sb.append("<c r=\"A").append(r).append("\" t=\"inlineStr\"><is><t>Row ").append(r).append("</t></is></c>")
            for (c in 'B'..'H') sb.append("<c r=\"").append(c).append(r).append("\"><v>").append(r * 1.5).append("</v></c>")
            sb.append("</row>")
        }
        sb.append("</sheetData>")
        return sheetXml(sb.toString())
    }

    private class Recorder : ReadProgress {
        val fractions = ArrayList<Float>()
        val previews = ArrayList<OfficeDocument>()
        override fun onProgress(fraction: Float) {
            fractions.add(fraction)
        }

        override fun onPreview(document: OfficeDocument) {
            previews.add(document)
        }
    }

    @Test
    fun largeActiveSheetIsPreviewedFirst() {
        val rows = 12_000
        val file = xlsx(listOf("Small" to sheetXml(mixedBody), "Big" to bigSheet(rows)), mixedStrings, activeTab = 1)
        val rec = Recorder()
        val book = OfficeReader.read(file, progress = rec) as Workbook

        assertEquals(1, rec.previews.size)
        val preview = rec.previews[0] as Workbook
        assertEquals(listOf("Small", "Big"), preview.sheets.map { it.name })
        assertEquals(1, preview.activeSheet)
        assertEquals(200, preview.sheets[1].rows.size)
        assertEquals("Row 200", preview.sheets[1].cell(199, 0)?.text)
        assertNull("the other sheet is not read yet", preview.sheets[0].cell(0, 0))

        assertEquals(1, book.activeSheet)
        assertEquals(rows, book.sheets[1].rows.size)
        assertEquals("Row $rows", book.sheets[1].cell(rows - 1, 0)?.text)
        assertEquals("18000", book.sheets[1].cell(rows - 1, 1)?.text)
        checkMixed(Workbook(book.format, listOf(book.sheets[0])))

        assertTrue("${rec.fractions.size}", rec.fractions.size in 10..101)
        assertTrue(rec.fractions.zipWithNext().all { (a, b) -> b > a })
        assertTrue(rec.fractions.last() > 0.98f)
    }

    @Test
    fun smallSheetHasNoPreview() {
        val rec = Recorder()
        OfficeReader.read(xlsx(listOf("S" to bigSheet(1000))), progress = rec)
        assertTrue(rec.previews.isEmpty())
        assertTrue(rec.fractions.isNotEmpty())
    }

    @Test
    fun throwingFromProgressStopsTheRead() {
        val file = xlsx(listOf("Big" to bigSheet(12_000)))
        var calls = 0
        try {
            OfficeReader.read(file, progress = { if (++calls == 3) throw CancellationException("stop") })
            fail("Expected the read to stop")
        } catch (e: CancellationException) {
            assertEquals("stop", e.message)
        }
        assertEquals(3, calls)
    }

    // ---------------------------------------------------------------- byte reader

    /** Gives at most [chunk] bytes per read, to cross the reader's buffer edges everywhere. */
    private class Trickle(bytes: ByteArray, private val chunk: Int) : InputStream() {
        private val input = ByteArrayInputStream(bytes)
        override fun read(): Int = input.read()
        override fun read(b: ByteArray, off: Int, len: Int): Int = input.read(b, off, minOf(len, chunk))
    }

    private fun events(xml: ByteArray, chunk: Int): List<String> {
        val x = ByteXmlReader(Trickle(xml, chunk))
        val out = ArrayList<String>()
        val c = ByteXmlReader.name("c")
        val r = ByteXmlReader.name("r")
        val id = ByteXmlReader.name("id")
        while (true) {
            when (x.next()) {
                ByteXmlReader.START -> out.add(
                    if (x.isName(c)) "c ${x.attr(r)} ${x.attrCellRef(r)} id=${x.prefixedAttr(id)}" else "start",
                )
                ByteXmlReader.END -> out.add(if (x.isName(c)) "/c" else "end")
                ByteXmlReader.TEXT -> x.text().takeIf { it.isNotBlank() }?.let { out.add("text $it") }
                ByteXmlReader.EOF -> return out
            }
        }
    }

    @Test
    fun byteReaderIsTheSameWhateverTheChunks() {
        val xml = ("﻿<?xml version=\"1.0\"?><!DOCTYPE x><a><!-- <c r=\"Z9\"/> -->" +
            "<c r=\"\$AB\$12\" note='1 > 0' x:id=\"rId7\"/><c r=\"bad\">Tiếng &quot;Việt&quot; &#128512;</c>" +
            "<![CDATA[<raw> &amp;]]></a>").toByteArray()
        val expected = listOf(
            "start",
            "c \$AB\$12 ${(11L shl 32) or 27L} id=rId7", "/c",
            "c bad -1 id=null", "text Tiếng \"Việt\" 😀", "/c",
            "text <raw> &amp;",
            "end",
        )
        for (chunk in listOf(1, 2, 3, 7, 4096)) assertEquals("chunk $chunk", expected, events(xml, chunk))
    }

    @Test(expected = UnsupportedEncodingException::class)
    fun byteReaderRejectsUtf16() {
        ByteXmlReader(ByteArrayInputStream("<a/>".toByteArray(Charsets.UTF_16))).next()
    }

    // ---------------------------------------------------------------- numbers

    /** General as it was written before the fast paths. */
    private fun generalReference(v: Double): String {
        val a = abs(v)
        val intDigits = if (a >= 1) floor(log10(a)).toInt() + 1 else 1
        val scale = (10 - intDigits).coerceAtLeast(0)
        return BigDecimal(v).setScale(scale, RoundingMode.HALF_UP).stripTrailingZeros().toPlainString()
    }

    @Test
    fun generalFastPathsMatchTheExactOne() {
        val rnd = Random(7)
        val values = ArrayList<Double>()
        repeat(20_000) {
            val digits = rnd.nextInt(0, 9)
            val scale = rnd.nextInt(0, 11)
            val m = rnd.nextLong(0, pow10(digits + 1))
            values.add((if (rnd.nextBoolean()) -1 else 1) * m / Math.pow(10.0, scale.toDouble()))
            values.add((rnd.nextDouble() - 0.5) * Math.pow(10.0, rnd.nextInt(-8, 11).toDouble()))
        }
        values += listOf(0.1, 0.2 + 0.1, 1.0 / 3, 2.0 / 3, 74998.5, 99999999999.0, 1e-9, 123456.123456789, -0.5)
        for (v in values) {
            if (v == 0.0 || abs(v) >= 1e11 || abs(v) < 1e-9) continue
            assertEquals("$v", generalReference(v), NumberFormatter.general(v))
        }
    }

    @Test
    fun parseNumberMatchesToDouble() {
        val rnd = Random(11)
        val samples = ArrayList<String>()
        repeat(5_000) {
            samples.add(rnd.nextLong(-1_000_000_000_000L, 1_000_000_000_000L).toString())
            samples.add((rnd.nextDouble() * 1e6).toString())
            samples.add(rnd.nextDouble().toString())
        }
        samples += listOf(
            "0", "-0", "007", "1.", ".5", "-.5", "+3", "1E3", "1.5e-7", "12345678901234567890", "0.1234567890123456789012",
            "9007199254740993", " 42 ", "4,2", "abc", "", ".", "-", "1.2.3", "0x10",
        )
        for (s in samples) {
            val expected = s.trim().toDoubleOrNull()
            val actual = NumberFormatter.parseNumber(s)
            if (expected == null) assertNull(s, actual) else assertEquals(s, expected, actual!!, 0.0)
        }
    }

    private fun pow10(n: Int): Long {
        var r = 1L
        repeat(n) { r *= 10 }
        return r
    }
}
