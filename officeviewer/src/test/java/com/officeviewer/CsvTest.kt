package com.officeviewer

import com.officeviewer.OfficeReadException.Reason
import com.officeviewer.model.CellKind
import com.officeviewer.model.OfficeDocument
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.Sheet
import com.officeviewer.model.Workbook
import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertNull
import org.junit.Assert.assertTrue
import org.junit.Assert.fail
import org.junit.Rule
import org.junit.Test
import org.junit.rules.TemporaryFolder
import java.io.File

class CsvTest {
    @get:Rule
    val tmp = TemporaryFolder()

    private fun file(name: String, bytes: ByteArray): File = File(tmp.root, name).apply { writeBytes(bytes) }

    /** Numbers show fewer digits in a narrow column, and in the end none. */
    @Test
    fun numbersFitNarrowColumns() {
        val row = read("so.csv", "3.14159265,123456.789,-1234567890,0.000123456,1.5E-12,50%,2026-01-31,1234567.895").sheets.single()
        fun fit(col: Int, chars: Int) = row.cell(0, col)!!.fitted { it.length <= chars }
        assertEquals(listOf("3.14159", "3.14", "3", "3"), listOf(7, 4, 2, 1).map { fit(0, it) })
        assertEquals(listOf("123456.79", "123457", "1E+05", null), listOf(9, 7, 5, 4).map { fit(1, it) })
        assertEquals(listOf("-1.235E+09", "-1E+09", null), listOf(10, 6, 5).map { fit(2, it) })
        assertEquals(listOf("0.00012", "0.0001", "0"), listOf(7, 6, 4).map { fit(3, it) })
        assertEquals("1.5E-12", fit(4, 7))
        // A date and a percentage have a format of their own.
        assertEquals(listOf(null, null), listOf(fit(5, 2), fit(6, 5)))
        assertEquals("3.14159265", row.cell(0, 0)!!.text)
    }

    @Test
    fun fittedNumbersAreRoundedExactly() {
        val random = java.util.Random(7)
        val halves = listOf("0.5", "1.5", "2.675", "1.005", "0.125", "99999.99995", "9.9999999", "0.045", "1000.0000005", "74998.5")
        val numbers = halves + List(3000) { java.math.BigDecimal(random.nextInt(1_000_000_000)).movePointLeft(random.nextInt(10)).toPlainString() }
        val sheet = read("nhieu.csv", numbers.joinToString("\n")).sheets.single()
        numbers.forEachIndexed { r, s ->
            val tried = ArrayList<String>()
            sheet.cell(r, 0)!!.fitted { tried.add(it); false }
            val exact = java.math.BigDecimal(s.toDouble())
            val decimals = tried.first().substringAfter('.', "").length
            val expected = (decimals - 1 downTo 0).map { exact.setScale(it, java.math.RoundingMode.HALF_UP) }.takeWhile { it.signum() != 0 }.map { it.stripTrailingZeros().toPlainString() }
            if ('E' !in tried.first()) assertEquals(s, expected, tried.drop(1).take(expected.size))
        }
    }

    private fun read(name: String, text: String): Workbook = OfficeReader.read(file(name, text.toByteArray())) as Workbook

    private fun Sheet.text(r: Int, c: Int) = cell(r, c)?.text

    private fun Sheet.rowTexts(r: Int) = (0 until colCount).map { text(r, it) }

    @Test
    fun commaSeparated() {
        val book = read("Bán hàng.csv", "Tên,Số lượng,Giá\nBút bi,12,5000\nVở,-3,1.5e3\n")
        assertEquals(OfficeFormat.CSV, book.format)
        val s = book.sheets.single()
        assertEquals("Bán hàng", s.name)
        assertEquals(listOf("Tên", "Số lượng", "Giá"), s.rowTexts(0))
        assertEquals(listOf("Vở", "-3", "1.5e3"), s.rowTexts(2))
        assertEquals(3, s.rowCount)
        // Numbers are right-aligned like Excel's: they are numbers, text stays text.
        assertEquals(CellKind.NUMBER, s.cell(1, 1)?.kind)
        assertEquals(CellKind.NUMBER, s.cell(2, 2)?.kind)
        assertEquals(CellKind.TEXT, s.cell(1, 0)?.kind)
    }

    @Test
    fun semicolonsAndDecimalCommas() {
        val s = read("gia.csv", "Mặt hàng;Đơn giá;Ngày\r\nGạo, loại 1;18,5;17/12/2026\r\nĐường;1.234,50;2026-12-01\r\n").sheets[0]
        assertEquals(listOf("Gạo, loại 1", "18,5", "17/12/2026"), s.rowTexts(1))
        assertEquals(CellKind.NUMBER, s.cell(1, 1)?.kind)
        assertEquals(CellKind.NUMBER, s.cell(2, 1)?.kind)
        assertEquals(CellKind.NUMBER, s.cell(1, 2)?.kind)
        assertEquals(3, s.rowCount)
    }

    @Test
    fun tabs() {
        val tsv = read("bang.tsv", "a,b\tc\n1\t2\n")
        assertEquals(OfficeFormat.TSV, tsv.format)
        assertEquals(listOf("a,b", "c"), tsv.sheets[0].rowTexts(0))
        // In a .csv file, tabs are found too.
        assertEquals(OfficeFormat.TSV, read("bang.csv", "x\ty\tz\n1\t2\t3\n4\t5\t6\n").format)
    }

    @Test
    fun quotes() {
        val text = "Mô tả,Ghi chú,Số\n\"Bút, bi\",\"Nói \"\"chào\"\"\",\"1\"\n\"Dòng 1\r\nDòng 2\",x\"y,\n\"\",,3"
        val s = read("q.csv", text).sheets[0]
        assertEquals(listOf("Bút, bi", "Nói \"chào\"", "1"), s.rowTexts(1))
        assertEquals("Dòng 1\nDòng 2", s.text(2, 0))
        assertTrue(s.cell(2, 0)!!.style.wrap)
        assertEquals(30f, s.rowHeightsPt[2])
        assertEquals(15f, s.rowHeightsPt[1])
        assertEquals("x\"y", s.text(2, 1))
        assertNull(s.text(2, 2))
        // The last line has no line break; an empty quoted field is empty.
        assertEquals(listOf(null, null, "3"), s.rowTexts(3))
        assertEquals(CellKind.NUMBER, s.cell(1, 2)?.kind)
        assertEquals(4, s.rowCount)
    }

    @Test
    fun windows1258() {
        // "Tiếng Việt;Số" in Windows-1258: ê then a combining acute (0xEC) or dot below (0xF2).
        val bytes = byteArrayOf(
            'T'.code.toByte(), 'i'.code.toByte(), 0xEA.toByte(), 0xEC.toByte(), 'n'.code.toByte(), 'g'.code.toByte(), ' '.code.toByte(),
            'V'.code.toByte(), 'i'.code.toByte(), 0xEA.toByte(), 0xF2.toByte(), 't'.code.toByte(), ';'.code.toByte(),
            'S'.code.toByte(), 0xF4.toByte(), 0xEC.toByte(), '\n'.code.toByte(), '1'.code.toByte(), ';'.code.toByte(), '2'.code.toByte(),
        )
        val s = (OfficeReader.read(file("cu.csv", bytes)) as Workbook).sheets[0]
        assertEquals(listOf("Tiếng Việt", "Số"), s.rowTexts(0))
        assertEquals(listOf("1", "2"), s.rowTexts(1))
    }

    @Test
    fun utf8WithBomAndUtf16() {
        val bom = byteArrayOf(0xEF.toByte(), 0xBB.toByte(), 0xBF.toByte()) + "Họ tên,Tuổi\nAn,30".toByteArray()
        assertEquals("Họ tên", (OfficeReader.read(file("bom.csv", bom)) as Workbook).sheets[0].text(0, 0))
        // Excel's "Unicode text": UTF-16LE with a byte order mark, tab-separated.
        val u16 = byteArrayOf(0xFF.toByte(), 0xFE.toByte()) + "Họ tên\tTuổi\r\nBình\t25\r\n".toByteArray(Charsets.UTF_16LE)
        val s = (OfficeReader.read(file("unicode.csv", u16)) as Workbook).sheets[0]
        assertEquals(listOf("Họ tên", "Tuổi"), s.rowTexts(0))
        assertEquals(listOf("Bình", "25"), s.rowTexts(1))
    }

    @Test
    fun separatorLineAndBooleans() {
        val s = read("sep.csv", "sep=;\nA;B\ntrue;FALSE\n").sheets[0]
        assertEquals(listOf("A", "B"), s.rowTexts(0))
        assertEquals(listOf("TRUE", "FALSE"), s.rowTexts(1))
        assertEquals(CellKind.BOOLEAN, s.cell(1, 0)?.kind)
    }

    @Test
    fun numbersDatesAndTimes() {
        val numbers = listOf("0", "-12", "+3", "1.5", "1,5", "1.234.567,89", "1,234.5", ".5", ",25", "1e3", "2.5E-4", "12%", "-0,5%",
            "17/12/2026", "2026-12-17", "17.12.26", "2026-12-17 08:30", "8:30", "08:30:15")
        val texts = listOf("-", "+", ".", "1.", "1..2", "1,,2", "1e", "1e+", "abc", "12a", "1 000", "0912 345 678", "17/12", "1/2/3/4",
            "2026-12/17", "8:3", "8:30:1", "%", ".5.5", "--1", "1-2", "SP001")
        for (t in numbers) assertTrue(t, com.officeviewer.internal.csv.CsvParser.looksLikeNumber(t))
        for (t in texts) assertFalse(t, com.officeviewer.internal.csv.CsvParser.looksLikeNumber(t))
    }

    @Test
    fun tinyFile() {
        assertEquals(listOf("1", "2"), read("a.csv", "1,2").sheets[0].rowTexts(0))
    }

    @Test
    fun nameDecidesTextFiles() {
        // The same text in a .txt file is not a table.
        try {
            read("ghi_chu.txt", "a,b\n1,2\n")
            fail()
        } catch (e: OfficeReadException) {
            assertEquals(Reason.NOT_OFFICE, e.reason)
            assertEquals("TXT", e.actualFormat)
        }
        // A binary file named .csv is not read as text.
        try {
            OfficeReader.read(file("anh.csv", byteArrayOf(0x89.toByte(), 'P'.code.toByte(), 'N'.code.toByte(), 'G'.code.toByte(), 0, 0, 0, 13, 1, 2)))
            fail()
        } catch (e: OfficeReadException) {
            assertEquals(Reason.NOT_OFFICE, e.reason)
        }
        // A workbook saved with the wrong name is still a workbook.
        val xlsx = File(javaClass.classLoader!!.getResource("mau_excel.xlsx")!!.toURI())
        assertEquals(OfficeFormat.XLSX, (OfficeReader.read(file("sai_ten.csv", xlsx.readBytes())) as Workbook).format)
        // A stream gets its name from the caller.
        val book = OfficeReader.read("x;y\n1;2\n".byteInputStream(), tmp.root, fileName = "luong.csv") as Workbook
        assertEquals(listOf("x", "y"), book.sheets[0].rowTexts(0))
        val byType = OfficeReader.read("x\ty\n".byteInputStream(), tmp.root, mimeType = "text/tab-separated-values") as Workbook
        assertEquals(OfficeFormat.TSV, byType.format)
    }

    @Test
    fun columnsFitTheirText() {
        val s = read("w.csv", "Ngắn,Một dòng chữ khá dài để thử độ rộng cột\n1,2\n").sheets[0]
        assertTrue(s.columnWidthsPt[1] > s.columnWidthsPt[0] * 2)
        assertTrue(s.columnWidthsPt[0] >= 48f)
    }

    @Test
    fun largeFileShowsFirstRowsEarly() {
        val rows = 60_000
        val text = buildString {
            append("Mã,Tên,Số lượng,Đơn giá,Ghi chú\n")
            for (i in 1..rows) append(i).append(",Sản phẩm số ").append(i).append(',').append(i % 97).append(",\"12,500\",\"ghi chú, có dấu phẩy\"\n")
        }
        val f = file("lon.csv", text.toByteArray())
        assertTrue(f.length() > 2 * 1024 * 1024)
        var preview: OfficeDocument? = null
        val seen = ArrayList<Float>()
        val t0 = System.nanoTime()
        val book = OfficeReader.read(f, progress = object : ReadProgress {
            override fun onProgress(fraction: Float) { seen.add(fraction) }
            override fun onPreview(document: OfficeDocument) { if (preview == null) preview = document }
        }) as Workbook
        val ms = (System.nanoTime() - t0) / 1_000_000
        println("CSV ${f.length() / 1024} KB, $rows rows read in $ms ms")
        val first = (preview as Workbook).sheets[0]
        assertEquals(200, first.rowCount)
        assertEquals("Sản phẩm số 199", first.text(199, 1))
        val s = book.sheets[0]
        assertEquals(rows + 1, s.rowCount)
        assertEquals(listOf("$rows", "Sản phẩm số $rows", "${rows % 97}", "12,500", "ghi chú, có dấu phẩy"), s.rowTexts(rows))
        assertEquals(1f, seen.last())
        assertTrue(seen.size > 5)
        assertFalse(seen.zipWithNext().any { (a, b) -> b < a })
    }

    @Test
    fun formulasEvaluateWithNumbersDatesAndFallbacks() {
        val csv = """
            Hàng,SL,Đơn giá,Thuế,Thành tiền,Ghi chú
            Bút bi,10,"12,500",10%,=B2*C2*(1+D2),"=IF(E2>100000,""Lớn"",""Nhỏ"")"
            Vở,4,25000,0%,=B3*C3,=A3&": "&E3
            Tổng,=SUM(B2:B3),,,=SUM(E2:E3),=== HẾT ===
            Ngày,01/12/2026,17/12/2026,=C5-B5,=10/0,=UNKNOWN(B2)
            Vòng,=C6+1,=B6+1,,,00123
        """.trimIndent() + "\n"
        val s = read("cong_thuc.csv", csv).sheets[0]

        // Arithmetic, thousands comma in quoted field, percentage, chained SUM, IF and text concat.
        assertEquals("137500", s.text(1, 4))
        assertEquals(CellKind.NUMBER, s.cell(1, 4)?.kind)
        assertEquals("Lớn", s.text(1, 5))
        assertEquals(CellKind.TEXT, s.cell(1, 5)?.kind)
        assertEquals("100000", s.text(2, 4))
        assertEquals("Vở: 100000", s.text(2, 5))
        assertEquals("14", s.text(3, 1))
        assertEquals("237500", s.text(3, 4))

        // Fake formula and unsupported function stay as original text.
        assertEquals("=== HẾT ===", s.text(3, 5))
        assertEquals("=UNKNOWN(B2)", s.text(4, 5))

        // Date arithmetic (days between 17/12/2026 and 01/12/2026) and error handling (div0 & cycle).
        assertEquals("16", s.text(4, 3))
        assertEquals("#VALUE!", s.text(4, 4))
        assertEquals(CellKind.ERROR, s.cell(4, 4)?.kind)
        assertEquals("#VALUE!", s.text(5, 1))
        assertEquals("#VALUE!", s.text(5, 2))

        // Leading zeros are preserved untouched in display text.
        assertEquals("00123", s.text(5, 5))
    }

    @Test
    fun formulasWithSemicolonDecimalComma() {
        val csv = "Mặt hàng;Đơn giá\nGạo;18,5\nĐường;1.234,50\nTổng;=SUM(B2:B3)\n"
        val s = read("vn.csv", csv).sheets[0]
        assertEquals("18,5", s.text(1, 1))
        assertEquals("1.234,50", s.text(2, 1))
        assertEquals("1253", s.text(3, 1))
        assertEquals(CellKind.NUMBER, s.cell(3, 1)?.kind)
    }
}
