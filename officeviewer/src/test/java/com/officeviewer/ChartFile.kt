package com.officeviewer

import com.officeviewer.model.Chart
import com.officeviewer.model.Workbook
import java.io.File
import java.util.zip.ZipEntry
import java.util.zip.ZipFile
import java.util.zip.ZipOutputStream

/** Workbooks with a chart written out by the test: chart_column.xlsx with another chart in place of its own. */
internal object ChartFile {
    /** The chart as read from a file with [plotArea] in it. */
    fun read(plotArea: String, legend: String = ""): Chart {
        val source = File(javaClass.classLoader!!.getResource("chart_column.xlsx")!!.toURI())
        val out = File.createTempFile("chart", ".xlsx")
        try {
            write(source, out, plotArea, legend)
            return (OfficeReader.read(out) as Workbook).sheets.first { it.charts.isNotEmpty() }.charts.first().chart
        } finally {
            out.delete()
        }
    }

    fun write(source: File, out: File, plotArea: String, legend: String = "") {
        val xml = """<?xml version="1.0" encoding="UTF-8"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" """ +
            """xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:autoTitleDeleted val="1"/><c:plotArea>$plotArea</c:plotArea>$legend</c:chart></c:chartSpace>"""
        ZipFile(source).use { zip ->
            ZipOutputStream(out.outputStream()).use { o ->
                for (e in zip.entries()) {
                    o.putNextEntry(ZipEntry(e.name))
                    o.write(if (Regex("xl/charts/chart\\d*\\.xml").matches(e.name)) xml.toByteArray() else zip.getInputStream(e).readBytes())
                }
            }
        }
    }

    fun numbers(element: String, values: List<Double?>) = "<c:$element><c:numRef><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val=\"${values.size}\"/>" +
        values.mapIndexedNotNull { i, v -> v?.let { "<c:pt idx=\"$i\"><c:v>$it</c:v></c:pt>" } }.joinToString("") + "</c:numCache></c:numRef></c:$element>"

    fun texts(element: String, values: List<String>) = "<c:$element><c:strRef><c:strCache><c:ptCount val=\"${values.size}\"/>" +
        values.mapIndexed { i, v -> "<c:pt idx=\"$i\"><c:v>$v</c:v></c:pt>" }.joinToString("") + "</c:strCache></c:strRef></c:$element>"

    /** A series of points: [extra] are its other elements. */
    fun scatter(x: List<Double?>, y: List<Double?>, extra: String = "") =
        """<c:scatterChart><c:scatterStyle val="lineMarker"/><c:ser><c:idx val="0"/><c:order val="0"/>$extra${numbers("xVal", x)}${numbers("yVal", y)}</c:ser>""" +
            """<c:axId val="1"/><c:axId val="2"/></c:scatterChart><c:valAx><c:axId val="1"/><c:axPos val="b"/></c:valAx><c:valAx><c:axId val="2"/><c:axPos val="l"/></c:valAx>"""

    fun columns(categories: List<String>, y: List<Double?>, extra: String = "", type: String = "barChart") =
        """<c:$type><c:ser><c:idx val="0"/><c:order val="0"/>$extra${texts("cat", categories)}${numbers("val", y)}</c:ser>""" +
            """<c:axId val="1"/><c:axId val="2"/></c:$type><c:catAx><c:axId val="1"/><c:axPos val="b"/></c:catAx><c:valAx><c:axId val="2"/><c:axPos val="l"/></c:valAx>"""
}
