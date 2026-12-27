package com.officeviewer.internal.chart

import com.officeviewer.internal.ColorResolver
import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.Theme
import com.officeviewer.internal.export.XlsxContent
import com.officeviewer.internal.export.XlsxExporter
import com.officeviewer.internal.ole.CompoundFile
import com.officeviewer.internal.xls.GraphChart
import com.officeviewer.internal.xls.XlsChart
import com.officeviewer.internal.xls.XlsParser
import com.officeviewer.internal.xml.Xml
import com.officeviewer.model.Chart
import java.io.File

/**
 * A chart embedded in a DOC or PPT file, as an object of the program that made it: Microsoft Graph, or an Excel
 * workbook open on a chart sheet. An Excel object open on cells is not a chart, even with charts among them: what
 * it shows is the cells.
 */
internal class EmbeddedChart private constructor(
    private val source: XlsChart?,
    private val ready: Chart? = null,
    /** Makes the workbook of [source]. */
    private val workbook: () -> XlsxContent? = { null },
    private val readyCopy: () -> ChartCopy? = { null },
) {

    /** The size the chart itself has, in points; null when unknown. */
    val size: Pair<Float, Float>? get() = source?.size

    /** The chart as shown in a frame of this size, in points; null when it cannot be read. */
    fun chart(widthPt: Float, heightPt: Float): Chart? {
        if (source == null) return ready
        return attempt { xml(widthPt, heightPt)?.let { ChartParser(ColorResolver(Theme.DEFAULT)).parse(Xml.parse(it.byteInputStream())) } }
    }

    private fun xml(widthPt: Float, heightPt: Float): String? {
        val s = source ?: return null
        // Objects are resized as pictures are: their text with them.
        s.size?.let { (w, h) -> s.scale = minOf(widthPt / w, heightPt / h).coerceIn(0.05f, 20f) }
        return s.xml()
    }

    /** The chart for another document, in a frame of this size; null when it cannot be read. */
    fun copy(widthPt: Float, heightPt: Float): ChartCopy? {
        if (source == null) return attempt(readyCopy)
        val xml = attempt { xml(widthPt, heightPt) } ?: return null
        return ChartCopy(xml, attempt { workbook()?.let { written(it) } })
    }

    companion object {
        /** Names of objects that are nothing but a chart. */
        private val CHARTS = listOf("MSGraph", "Excel.Chart", "ChartDocument", "StarChart")

        /**
         * The object kept in [storage], when it is a chart; null for anything else. [name] is what the document calls
         * its kind, such as MSGraph.Chart.8, by which even a chart that cannot be read is known.
         */
        fun of(storage: CompoundFile.Storage?, name: String): EmbeddedChart? {
            val workbook = storage?.stream("Workbook") ?: storage?.stream("Book")
            if (workbook != null) {
                val chart = attempt {
                    if (GraphChart.isGraph(workbook)) GraphChart.read(workbook)?.let { (chart, book) -> EmbeddedChart(chart, workbook = book::content) }
                    else XlsParser(workbook).activeChart()?.let { EmbeddedChart(it, workbook = { XlsParser(workbook).content(dataOnly = true) }) }
                }
                if (chart != null) return chart
            }
            storage?.stream("Package")?.let { p -> attempt { inPackage(p) }?.let { return it } }
            return if (CHARTS.any { name.contains(it, ignoreCase = true) }) EmbeddedChart(null) else null
        }

        /** The chart an XLSX opens on. */
        private fun inPackage(bytes: ByteArray): EmbeddedChart? {
            // A ZIP is read from a file.
            val tmp = File.createTempFile("office", ".tmp")
            try {
                tmp.writeBytes(bytes)
                return OpcPackage(tmp).use { pkg ->
                    val main = pkg.relByType("", "/officeDocument")?.takeIf { it.startsWith("xl/") } ?: return null
                    val book = pkg.xml(main) ?: return null
                    val active = book.path("bookViews", "workbookView")?.intAttr("activeTab") ?: 0
                    val id = book.child("sheets")?.children("sheet")?.getOrNull(active)?.relAttr("id")
                    val sheet = pkg.rels(main)[id]?.takeIf { it.type.endsWith("/chartsheet") }?.target ?: return null
                    val drawing = pkg.relTarget(sheet, pkg.xml(sheet)?.child("drawing")?.relAttr("id")) ?: return null
                    val chart = pkg.xml(drawing)?.descendants("graphicFrame")?.firstOrNull()?.descendants("chart")?.firstOrNull()
                    val theme = Theme.parse(pkg.xml(pkg.relByType(main, "/theme")))
                    val part = pkg.relTarget(drawing, chart?.relAttr("id")) ?: return null
                    val read = ChartParts.read(pkg, part, ColorResolver(theme)) ?: return null
                    val content = pkg.bytes(part)
                    EmbeddedChart(null, read, readyCopy = { content?.let { ChartCopy.of(it, theme, bytes) } })
                }
            } finally {
                tmp.delete()
            }
        }

        private fun written(book: XlsxContent): ByteArray {
            val tmp = File.createTempFile("office", ".tmp")
            try {
                XlsxExporter.write(book, tmp)
                return tmp.readBytes()
            } finally {
                tmp.delete()
            }
        }

        /** An object that is damaged or of a version not known must not keep the document from being shown. */
        private fun <T> attempt(read: () -> T?): T? = try {
            read()
        } catch (e: Exception) {
            null
        }
    }
}
