package com.officeviewer

import android.os.Bundle
import android.util.Log
import androidx.compose.ui.text.TextMeasurer
import androidx.compose.ui.text.font.createFontFamilyResolver
import androidx.compose.ui.unit.Density
import androidx.compose.ui.unit.LayoutDirection
import androidx.test.ext.junit.runners.AndroidJUnit4
import androidx.test.platform.app.InstrumentationRegistry
import com.officeviewer.internal.docx.DocxEditSession
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordParagraph
import com.officeviewer.ui.word.LineOp
import com.officeviewer.ui.word.Page
import com.officeviewer.ui.word.TextOp
import com.officeviewer.ui.word.TextParagraphMeasurer
import com.officeviewer.ui.word.U
import com.officeviewer.ui.word.WordLayoutEngine
import org.junit.Assert.assertEquals
import org.junit.Assert.assertTrue
import org.junit.Test
import org.junit.runner.RunWith
import java.io.File
import java.util.zip.ZipEntry
import java.util.zip.ZipOutputStream

/**
 * Times laying out a long document again after an edit, against laying it out anew, with real text
 * measuring. Run with `./gradlew :officeviewer:connectedDebugAndroidTest`; results go to logcat, tag
 * "WordRelayout", and to docs/benchmarks/word-relayout.md by hand.
 */
@RunWith(AndroidJUnit4::class)
class WordRelayoutBenchmark {
    private val instrumentation = InstrumentationRegistry.getInstrumentation()

    private fun engine() = WordLayoutEngine(
        TextParagraphMeasurer(TextMeasurer(createFontFamilyResolver(instrumentation.targetContext), Density(U, 1f), LayoutDirection.Ltr, 0)),
    )

    /** About 200 pages: headings, body text and a table now and then. */
    private fun longDocument(): File {
        val words = "Doanh thu quý này tăng trưởng ổn định nhờ mở rộng kênh bán hàng trực tuyến và cải thiện chuỗi cung ứng "
        val body = StringBuilder()
        for (i in 0 until 1500) {
            when {
                i % 25 == 0 -> body.append("""<w:p><w:r><w:rPr><w:b/><w:sz w:val="32"/></w:rPr><w:t>Chương ${i / 25 + 1}</w:t></w:r></w:p>""")
                i % 40 == 7 -> {
                    body.append("<w:tbl><w:tblGrid><w:gridCol w:w=\"4500\"/><w:gridCol w:w=\"4500\"/></w:tblGrid>")
                    repeat(6) { r -> body.append("<w:tr>").append("<w:tc><w:p><w:r><w:t>Dòng $r của bảng $i</w:t></w:r></w:p></w:tc>".repeat(2)).append("</w:tr>") }
                    body.append("</w:tbl>")
                }
                else -> body.append("""<w:p><w:pPr><w:spacing w:after="120"/></w:pPr><w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>Đoạn $i. ${words.repeat(3 + i % 4)}</w:t></w:r></w:p>""")
            }
        }
        val out = File(instrumentation.targetContext.cacheDir, "relayout.docx")
        ZipOutputStream(out.outputStream()).use { z ->
            fun put(name: String, text: String) {
                z.putNextEntry(ZipEntry(name))
                z.write(text.toByteArray())
                z.closeEntry()
            }
            put("[Content_Types].xml", """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>""")
            put("_rels/.rels", """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>""")
            put("word/document.xml", """<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>$body</w:body></w:document>""")
        }
        return out
    }

    private fun shown(pages: List<Page>) = pages.map { p ->
        p.ops.map { op ->
            if (op is TextOp) listOf(op.layout.layoutInput.text.text, op.x, op.y, op.clipTop, op.clipBottom, op.source)
            else if (op is LineOp) op else op.toString()
        }
    }

    private fun <T> timed(block: () -> T): Pair<T, Double> {
        val t = System.nanoTime()
        val out = block()
        return out to (System.nanoTime() - t) / 1e6
    }

    private fun median(v: List<Double>) = v.sorted()[v.size / 2]

    @Test
    fun relayoutAfterAnEdit() {
        val session = DocxEditSession(longDocument())
        fun paragraphs(d: WordDocument) = d.blocks.filterIsInstance<WordParagraph>().filter { it.inlines.isNotEmpty() }
        engine().layout(session.document) // warms up fonts and code
        val engine = engine()
        val pages = engine.layout(session.document)
        assertTrue("${pages.size} pages", pages.size > 100)
        val report = StringBuilder("${pages.size} pages, ${session.document.blocks.size} blocks")

        val n = paragraphs(session.document).size
        for ((name, at) in listOf("start" to 3, "middle" to n / 2, "end" to n - 5)) {
            for ((kind, typed) in listOf("one letter" to "a", "two more lines" to "chữ mới thêm vào ".repeat(12))) {
                val reads = ArrayList<Double>()
                val anew = ArrayList<Double>()
                val again = ArrayList<Double>()
                var measured = 0
                repeat(3) {
                    val id = paragraphs(session.document)[at].source!!
                    val text = session.paragraphText(id)!!
                    val (edit, read) = timed { session.setParagraphText(id, text + typed)!! }
                    val now = session.document
                    val (a, slow) = timed { engine().layout(now) }
                    val (b, fast) = timed { engine.layout(now) }
                    reads.add(read)
                    anew.add(slow)
                    again.add(fast)
                    measured = engine.measured
                    assertEquals("$name, $kind", shown(a), shown(b))
                    edit.command.undo()
                    engine.layout(session.document)
                }
                report.append("\n%-7s %-15s anew %7.1f ms, again %6.1f ms, measured %d; edit and read %.1f ms".format(name, kind, median(anew), median(again), measured, median(reads)))
                assertTrue("$name, $kind: ${median(again)} of ${median(anew)} ms", median(again) < median(anew) / 3)
            }
        }
        session.close()
        report.lines().forEach { Log.i("WordRelayout", it) }
        instrumentation.sendStatus(0, Bundle().apply { putString("WordRelayout", report.toString()) })
    }
}
