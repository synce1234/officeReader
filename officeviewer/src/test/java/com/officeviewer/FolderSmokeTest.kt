package com.officeviewer

import com.officeviewer.model.Presentation
import com.officeviewer.model.ShapeElement
import com.officeviewer.model.Workbook
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.WordTable
import com.officeviewer.model.WordBlock
import org.junit.Assume.assumeTrue
import org.junit.Test
import java.io.File

/**
 * Reads every Office file in the folder named by the OFFICE_TEST_DIR environment variable
 * and writes one line per file to build/office-smoke-report.txt. Skipped when the variable is unset.
 */
class FolderSmokeTest {
    private val officeExt = setOf("csv", "tsv",
        "doc", "dot", "docx", "docm", "dotx", "dotm",
        "xls", "xlt", "xlsx", "xlsm", "xltx", "xltm",
        "ppt", "pps", "pot", "pptx", "pptm", "ppsx", "potx",
    )

    private fun text(blocks: List<WordBlock>, sb: StringBuilder) {
        for (b in blocks) when (b) {
            is WordParagraph -> { b.inlines.filterIsInstance<WordInline.Text>().forEach { sb.append(it.text) }; sb.append(' ') }
            is WordTable -> b.rows.forEach { r -> r.cells.forEach { text(it.blocks, sb) } }
            else -> Unit
        }
    }

    private fun describe(d: Any): String = when (d) {
        is WordDocument -> {
            val sb = StringBuilder(); text(d.blocks, sb)
            "${d.format} blocks=${d.blocks.size} header=${d.header.size} footer=${d.footer.size} " +
                "page=${d.page.widthPt.toInt()}x${d.page.heightPt.toInt()} text=\"${sb.take(80).replace(Regex("\\s+"), " ")}\""
        }
        is Workbook -> d.format.toString() + " sheets=" + d.sheets.joinToString(",") { s ->
            "${s.name}(${s.rows.count { it != null }} rows)"
        }
        is Presentation -> {
            val first = d.slides.firstOrNull()?.elements?.filterIsInstance<ShapeElement>()
                ?.firstNotNullOfOrNull { e -> e.text?.paragraphs?.joinToString(" ") { p -> p.runs.joinToString("") { it.text } } }
            "${d.format} slides=${d.slides.size} first=\"${first?.take(60)}\""
        }
        else -> d.javaClass.simpleName
    }

    @Test
    fun readFolder() {
        val dir = System.getenv("OFFICE_TEST_DIR")
        assumeTrue("OFFICE_TEST_DIR not set", dir != null)
        val files = File(dir!!).walkTopDown()
            .filter { it.isFile && it.extension.lowercase() in officeExt }
            .sortedBy { it.path }.toList()
        val report = StringBuilder()
        for (f in files) {
            val t0 = System.nanoTime()
            val line = try {
                "OK   " + describe(OfficeReader.read(f))
            } catch (e: OfficeReadException) {
                "ERR  ${e.reason}${e.actualFormat?.let { " ($it)" } ?: ""}: ${e.message}"
            } catch (e: Throwable) {
                "CRASH ${e.javaClass.simpleName}: ${e.message}\n" + e.stackTrace.take(6).joinToString("\n") { "        at $it" }
            }
            val ms = (System.nanoTime() - t0) / 1_000_000
            report.append("${f.relativeTo(File(dir)).path} [${f.length() / 1024} KB, $ms ms]\n    $line\n")
        }
        File("build/office-smoke-report.txt").writeText(report.toString())
        println(report)
    }
}
