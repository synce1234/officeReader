package com.officeviewer

import com.officeviewer.OfficeReadException.Reason
import com.officeviewer.internal.doc.DocParser
import com.officeviewer.internal.export.DocxExporter
import com.officeviewer.internal.export.PptxExporter
import com.officeviewer.internal.export.XlsxContent
import com.officeviewer.internal.export.XlsxExporter
import com.officeviewer.internal.export.XlsxSheetContent
import com.officeviewer.internal.ole.CompoundFile
import com.officeviewer.internal.ppt.PptParser
import com.officeviewer.internal.xls.XlsParser
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.PageSetup
import com.officeviewer.model.ParagraphProps
import com.officeviewer.model.RunProps
import com.officeviewer.model.Sheet
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordParagraph
import java.io.File
import java.io.IOException

/**
 * Makes new Office files: blank ones, and copies of old binary files in today's formats. Writing
 * blocks: call it off the main thread.
 */
object OfficeWriter {

    /** Writes an empty document of [format] (DOCX, XLSX or PPTX) to [target], replacing what is there. */
    @Throws(IOException::class)
    fun createBlank(format: OfficeFormat, target: File) = when (format) {
        OfficeFormat.DOCX -> {
            val look = ParagraphProps(spaceAfterPt = 8f, lineSpacing = 1.08f, markRun = RunProps("Calibri", 11f))
            val a4 = PageSetup(widthPt = 595.3f, heightPt = 841.9f)
            DocxExporter.write(WordDocument(format, a4, listOf(WordParagraph(emptyList(), look))), target)
        }
        OfficeFormat.XLSX -> {
            val sheet = Sheet("Sheet1", emptyArray(), FloatArray(0), FloatArray(0), emptyList())
            XlsxExporter.write(XlsxContent(listOf(XlsxSheetContent(sheet))), target)
        }
        OfficeFormat.PPTX -> PptxExporter.writeBlank(target)
        else -> throw IllegalArgumentException("Cannot create a $format file")
    }

    /**
     * Writes a copy of the DOC, XLS or PPT file [source] to [target] as DOCX, XLSX or PPTX, and says
     * which. [source] is only read. The copy holds what this library reads: not macros, drawings
     * floating over the text of a DOC, or drawings on sheets other than charts and SmartArt, and it has no password, also when [password] was needed to open [source].
     */
    @JvmOverloads
    @Throws(IOException::class)
    fun convert(source: File, target: File, password: String? = null): OfficeFormat {
        require(source.canonicalFile != target.canonicalFile) { "The copy cannot replace the file it is made from" }
        try {
            val bytes = try {
                source.readBytes()
            } catch (e: IOException) {
                throw OfficeReadException("Cannot open $source: ${e.message}", e, Reason.CANNOT_OPEN)
            }
            if (!OfficeReader.isCompound(bytes)) throw notLegacy()
            val cf = CompoundFile(bytes)
            return when {
                cf.has("EncryptedPackage") -> throw notLegacy()
                cf.has("WordDocument") -> OfficeFormat.DOCX.also { DocxExporter.write(DocParser(cf, password, copying = true).parse(), target) }
                cf.has("Workbook") || cf.has("Book") -> OfficeFormat.XLSX.also { XlsxExporter.write(XlsParser(cf, password).content(), target) }
                cf.has("PowerPoint Document") -> OfficeFormat.PPTX.also { PptxExporter.write(PptParser(cf, password, copying = true).parse(), target) }
                else -> throw notLegacy()
            }
        } catch (e: IOException) {
            throw e
        } catch (e: OutOfMemoryError) {
            throw OfficeReadException("The file is too large to convert", e, Reason.TOO_LARGE)
        } catch (e: Exception) {
            throw OfficeReadException("The file is damaged or not supported: ${e.message}", e, Reason.DAMAGED)
        }
    }

    private fun notLegacy() = OfficeReadException("Not a DOC, XLS or PPT file", reason = Reason.NOT_OFFICE)
}
