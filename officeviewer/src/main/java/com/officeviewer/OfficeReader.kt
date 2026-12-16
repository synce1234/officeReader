package com.officeviewer

import android.content.Context
import android.net.Uri
import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.doc.DocParser
import com.officeviewer.internal.docx.DocxParser
import com.officeviewer.internal.ole.CompoundFile
import com.officeviewer.internal.ppt.PptParser
import com.officeviewer.internal.pptx.PptxParser
import com.officeviewer.internal.xls.XlsParser
import com.officeviewer.internal.xlsx.XlsxParser
import com.officeviewer.model.OfficeDocument
import java.io.File
import java.io.IOException
import java.io.InputStream
import java.io.RandomAccessFile

/** Thrown when a file cannot be read: unknown format, damaged, encrypted or too large. */
class OfficeReadException(message: String, cause: Throwable? = null) : IOException(message, cause)

/**
 * Reads DOCX, XLSX, PPTX and the legacy DOC, XLS and PPT formats into an [OfficeDocument].
 * Reading is blocking: call it off the main thread.
 */
object OfficeReader {

    /** Reads a local file. The format is detected from the file content, not its name. */
    @Throws(OfficeReadException::class)
    fun read(file: File): OfficeDocument {
        val magic = ByteArray(8)
        val n = RandomAccessFile(file, "r").use { it.read(magic) }
        if (n < 8) throw OfficeReadException("The file is empty or too short")
        return try {
            when {
                magic[0] == 'P'.code.toByte() && magic[1] == 'K'.code.toByte() -> readPackage(file)
                magic.contentEquals(OLE_MAGIC) -> readCompound(file)
                else -> throw OfficeReadException("Unsupported file format")
            }
        } catch (e: OfficeReadException) {
            throw e
        } catch (e: OutOfMemoryError) {
            throw OfficeReadException("The file is too large to open", e)
        } catch (e: Exception) {
            throw OfficeReadException("The file is damaged or not supported: ${e.message}", e)
        }
    }

    /** Copies the stream to a temporary file in [tempDir], reads it, then deletes the copy. */
    @Throws(OfficeReadException::class)
    fun read(input: InputStream, tempDir: File): OfficeDocument {
        val tmp = File.createTempFile("office", ".tmp", tempDir)
        try {
            tmp.outputStream().use { out -> input.copyTo(out) }
            return read(tmp)
        } finally {
            tmp.delete()
        }
    }

    /** Reads a content:// or file:// Uri, for example one returned by the system file picker. */
    @Throws(OfficeReadException::class)
    fun read(context: Context, uri: Uri): OfficeDocument {
        if (uri.scheme == "file") uri.path?.let { return read(File(it)) }
        val input = context.contentResolver.openInputStream(uri)
            ?: throw OfficeReadException("Cannot open $uri")
        return input.use { read(it, context.cacheDir) }
    }

    private fun readPackage(file: File): OfficeDocument = OpcPackage(file).use { pkg ->
        val main = pkg.mainPart() ?: throw OfficeReadException("Not an Office document")
        when {
            main.startsWith("word/") -> DocxParser(pkg, main).parse()
            main.startsWith("xl/") -> XlsxParser(pkg, main).parse()
            main.startsWith("ppt/") -> PptxParser(pkg, main).parse()
            else -> throw OfficeReadException("Unsupported Office package: $main")
        }
    }

    private fun readCompound(file: File): OfficeDocument {
        val cf = CompoundFile(file.readBytes())
        return when {
            cf.has("EncryptedPackage") -> throw OfficeReadException("The file is password protected")
            cf.has("WordDocument") -> DocParser(cf).parse()
            cf.has("Workbook") || cf.has("Book") -> XlsParser(cf).parse()
            cf.has("PowerPoint Document") -> PptParser(cf).parse()
            else -> throw OfficeReadException("Unsupported legacy Office file")
        }
    }

    private val OLE_MAGIC = byteArrayOf(
        0xD0.toByte(), 0xCF.toByte(), 0x11, 0xE0.toByte(), 0xA1.toByte(), 0xB1.toByte(), 0x1A, 0xE1.toByte(),
    )
}
