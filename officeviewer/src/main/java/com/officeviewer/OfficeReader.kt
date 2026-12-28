package com.officeviewer

import android.content.Context
import android.net.Uri
import android.provider.OpenableColumns
import com.officeviewer.internal.csv.CsvEditSession
import com.officeviewer.internal.csv.CsvParser
import com.officeviewer.internal.edit.EditSession
import com.officeviewer.internal.edit.FileStamp
import com.officeviewer.internal.edit.FileVersion
import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.doc.DocParser
import com.officeviewer.internal.docx.DocxEditSession
import com.officeviewer.internal.docx.DocxParser
import com.officeviewer.internal.ole.CompoundFile
import com.officeviewer.internal.ppt.PptParser
import com.officeviewer.internal.pptx.PptxEditSession
import com.officeviewer.internal.pptx.PptxParser
import com.officeviewer.internal.xls.XlsParser
import com.officeviewer.internal.xlsx.XlsxEditSession
import com.officeviewer.internal.xlsx.XlsxParser
import com.officeviewer.OfficeReadException.Reason
import com.officeviewer.internal.FormatSniffer
import com.officeviewer.internal.crypto.AgileDecryptor
import com.officeviewer.internal.crypto.StandardDecryptor
import com.officeviewer.model.OfficeDocument
import com.officeviewer.model.OfficeFormat
import java.io.File
import java.io.IOException
import java.io.InputStream
import java.io.RandomAccessFile

/**
 * Thrown when a file cannot be read. [reason] says why, for choosing what to tell the user;
 * [com.officeviewer.ui.OfficeErrorText] turns it into a message. The exception message is
 * technical English meant for logs.
 */
class OfficeReadException(
    message: String,
    cause: Throwable? = null,
    val reason: Reason = Reason.DAMAGED,
    /** For [Reason.NOT_OFFICE]: what the file really is, such as "PDF", "ODT" or "TXT", if recognised. */
    val actualFormat: String? = null,
) : IOException(message, cause) {
    enum class Reason {
        /** Encrypted with a password and none was given: ask for one and read again. */
        PASSWORD_PROTECTED,

        /** The password given does not open the file. */
        WRONG_PASSWORD,

        /**
         * Encrypted in a way this library cannot decrypt, such as with a certificate instead of a
         * password or with a cipher that Office does not use by default.
         */
        ENCRYPTION_UNSUPPORTED,

        /** An Office file whose content is broken or cut short. */
        DAMAGED,

        /** Not a Word, Excel or PowerPoint file, whatever its name says. See [actualFormat]. */
        NOT_OFFICE,

        /** Saved by Office 95 or older. */
        OLD_VERSION,

        /** Too large to open in the memory available. */
        TOO_LARGE,

        /** Empty or only a few bytes long. */
        EMPTY,

        /** Could not be read at all: missing, moved, or no permission. */
        CANNOT_OPEN,
    }
}

/**
 * Hears how far [OfficeReader] has got, on the reading thread. For now XLSX workbooks and CSV
 * files report; other files are read without calls. Throw from a call to stop reading: the exception
 * ends the read (a [java.util.concurrent.CancellationException] is thrown as it is).
 */
fun interface ReadProgress {
    /** The share of the file read so far, from 0 to 1. */
    fun onProgress(fraction: Float)

    /**
     * A first look at a large document while the rest is read: for a workbook, the first rows of
     * the sheet shown first, with its other sheets still empty. The full document follows as the
     * read's result.
     */
    fun onPreview(document: OfficeDocument) {}
}

/**
 * Reads DOCX, XLSX, PPTX and the legacy DOC, XLS and PPT formats into an [OfficeDocument], and
 * CSV and TSV files into a one-sheet workbook. Reading is blocking: call it off the main thread.
 *
 * Office formats are told apart by content. A CSV or TSV file is plain text, so it is read as one
 * only when its name (.csv, .tsv, .tab) or MIME type says so; other text files are refused.
 */
object OfficeReader {

    /**
     * Reads a local file. The format is detected from the file content, and from the name for CSV
     * and TSV. [password] opens password-protected DOCX, XLSX, PPTX, DOC, XLS and PPT files; it
     * is ignored for unencrypted files. [progress] hears how far reading has got.
     */
    @JvmOverloads
    @Throws(OfficeReadException::class)
    fun read(file: File, password: String? = null, progress: ReadProgress? = null): OfficeDocument =
        readFile(file, password, progress, file.name, null)

    /** Result of opening a document with an optional editable session (CSV/TSV, XLSX, PPTX and DOCX). */
    internal class OpenedDocument(
        val document: OfficeDocument,
        val session: EditSession?,
        val fileName: String?,
        /** What the file was opened with, to protect it again when it is saved; null for an open file. */
        val password: String? = null,
        /** The macros of a DOC, XLS or PPT file. */
        val macros: OfficeMacros? = null,
    ) {
        /** What the file held when it was read, to see on saving whether someone else changed it. */
        var version: FileVersion? = null
    }

    internal fun readEditable(
        file: File,
        password: String? = null,
        progress: ReadProgress? = null,
        workDir: File? = null,
    ): OpenedDocument {
        // Taken before reading: a change made meanwhile then counts as one.
        val version = try {
            FileVersion(FileStamp.of(file), FileVersion.digest(file.inputStream()))
        } catch (_: Exception) {
            null
        }
        return readFileEditable(file, password, progress, file.name, null, workingFile = null, workDir = workDir).also { it.version = version }
    }

    internal fun readEditable(context: Context, uri: Uri, password: String? = null, progress: ReadProgress? = null): OpenedDocument {
        val workDir = File(context.cacheDir, "office_edit").apply { mkdirs() }
        if (uri.scheme == "file") uri.path?.let { return readEditable(File(it), password, progress, workDir) }
        val name = displayName(context, uri)
        val mime = try {
            context.contentResolver.getType(uri)
        } catch (_: Exception) {
            null
        }
        val stamp = FileStamp.of(context, uri)
        val tmp = copyToWork(context, uri, workDir)
        var keepWorking = false
        try {
            val version = FileVersion(stamp, FileVersion.digest(tmp.inputStream()))
            val opened = readFileEditable(tmp, password, progress, name, mime, workingFile = tmp, workDir = workDir)
            keepWorking = opened.session != null
            opened.version = version
            return opened
        } finally {
            if (!keepWorking) tmp.delete()
        }
    }

    /**
     * Opens a copy of the DOC, XLS or PPT [file] made in today's format for editing, named as the
     * file with its new extension. The file itself is only read. Macros go along only with [keepMacros].
     */
    internal fun convertEditable(file: File, password: String?, workDir: File, name: String? = file.name, keepMacros: Boolean = false): OpenedDocument {
        val opened = openMade(workDir) { work ->
            val (format, macros) = OfficeWriter.copy(file, work, password, keepMacros)
            (name?.substringBeforeLast('.')?.ifBlank { null } ?: "document") + "." + format.extension(macros)
        }
        return OpenedDocument(opened.document, opened.session, opened.fileName, password?.ifEmpty { null })
    }

    internal fun convertEditable(context: Context, uri: Uri, password: String?, keepMacros: Boolean = false): OpenedDocument {
        val workDir = File(context.cacheDir, "office_edit").apply { mkdirs() }
        if (uri.scheme == "file") uri.path?.let { return convertEditable(File(it), password, workDir, keepMacros = keepMacros) }
        val tmp = copyToWork(context, uri, workDir)
        try {
            return convertEditable(tmp, password, workDir, displayName(context, uri), keepMacros)
        } finally {
            tmp.delete()
        }
    }

    /** The usual extension of a file of this format; [macros]: of one with macros. */
    internal fun OfficeFormat.extension(macros: Boolean): String = name.lowercase().let { if (macros) it.dropLast(1) + "m" else it }

    /** Opens a new empty document for editing. */
    internal fun blankEditable(format: OfficeFormat, workDir: File, name: String): OpenedDocument =
        openMade(workDir) { work ->
            OfficeWriter.createBlank(format, work)
            name
        }

    /** Opens the file [make] writes, which the session then owns; [make] returns its name. */
    private fun openMade(workDir: File, make: (File) -> String): OpenedDocument {
        val work = File.createTempFile("work_", ".tmp", workDir.apply { mkdirs() })
        var keep = false
        try {
            val name = make(work)
            return readFileEditable(work, null, null, name, null, workingFile = work, workDir = workDir).also { keep = it.session != null }
        } finally {
            if (!keep) work.delete()
        }
    }

    private fun displayName(context: Context, uri: Uri): String? = try {
        context.contentResolver.query(uri, arrayOf(OpenableColumns.DISPLAY_NAME), null, null, null)?.use { c ->
            if (c.moveToFirst()) c.getString(0) else null
        }
    } catch (_: Exception) {
        null
    } ?: uri.lastPathSegment

    private fun copyToWork(context: Context, uri: Uri, workDir: File): File {
        val input = try {
            context.contentResolver.openInputStream(uri)
        } catch (e: IOException) {
            throw OfficeReadException("Cannot open $uri: ${e.message}", e, Reason.CANNOT_OPEN)
        } catch (e: SecurityException) {
            throw OfficeReadException("No permission to read $uri", e, Reason.CANNOT_OPEN)
        } ?: throw OfficeReadException("Cannot open $uri", reason = Reason.CANNOT_OPEN)
        val tmp = File.createTempFile("work_", ".tmp", workDir)
        try {
            input.use { src -> tmp.outputStream().use { out -> src.copyTo(out) } }
        } catch (e: IOException) {
            tmp.delete()
            throw OfficeReadException("Cannot copy the file: ${e.message}", e, Reason.CANNOT_OPEN)
        }
        return tmp
    }

    private fun readFileEditable(
        file: File,
        password: String?,
        progress: ReadProgress?,
        name: String?,
        mime: String?,
        workingFile: File?,
        workDir: File?,
    ): OpenedDocument {
        val text = textTable(name, mime)
        val head = ByteArray(HEAD_BYTES)
        val n = try {
            RandomAccessFile(file, "r").use { it.read(head) }
        } catch (e: IOException) {
            throw OfficeReadException("Cannot open $file: ${e.message}", e, Reason.CANNOT_OPEN)
        } catch (e: SecurityException) {
            throw OfficeReadException("No permission to read $file", e, Reason.CANNOT_OPEN)
        }
        if (n < (if (text != null) 1 else 8)) throw OfficeReadException("The file is empty or too short", reason = Reason.EMPTY)
        val isZip = n >= 2 && head[0] == 'P'.code.toByte() && head[1] == 'K'.code.toByte()
        val isOle = n >= 8 && head.copyOf(8).contentEquals(OLE_MAGIC)
        if (isZip) {
            return readable { readPackageEditable(file, progress, name, workingFile, workDir) }
        }
        if (!isOle && text != null && FormatSniffer.isText(head.copyOf(n))) {
            return readable {
                val parsed = CsvParser(file, name.orEmpty().substringBeforeLast('.'), text.separator, progress).parseEditable()
                val session = CsvEditSession(parsed.workbook.sheets.single(), parsed.meta, parsed.rawOverrides, workingFile)
                OpenedDocument(session.document, session, name)
            }
        }
        if (isOle) {
            return readable {
                val cf = CompoundFile(file.readBytes())
                if (!cf.has("EncryptedPackage")) {
                    return@readable OpenedDocument(readCompound(cf, password, progress), session = null, fileName = name, macros = OfficeWriter.macros(cf, password))
                }
                val dir = (workDir ?: File(System.getProperty("java.io.tmpdir") ?: ".")).apply { mkdirs() }
                val work = File.createTempFile("work_", ".tmp", dir)
                try {
                    work.writeBytes(decryptPackage(cf, password))
                    val opened = readPackageEditable(work, progress, name, workingFile = work, workDir = workDir)
                    // The session reads the decrypted copy from here on.
                    workingFile?.delete()
                    OpenedDocument(opened.document, opened.session, name, password)
                } catch (e: Throwable) {
                    work.delete()
                    throw e
                }
            }
        }
        return OpenedDocument(readFile(file, password, progress, name, mime), session = null, fileName = name)
    }

    private fun readPackageEditable(
        file: File,
        progress: ReadProgress?,
        name: String?,
        workingFile: File?,
        workDir: File?,
    ): OpenedDocument = OpcPackage(file).use { pkg ->
        val main = pkg.mainPart()
        when {
            main == null -> {
                val actual = FormatSniffer.sniffZip(pkg)
                throw OfficeReadException("Not an Office document ($actual)", null, Reason.NOT_OFFICE, actual)
            }
            main.startsWith("xl/") -> {
                val parsed = XlsxParser(pkg, main, progress).parseEditable()
                // Always keep an immutable baseline snapshot so consecutive saves and Undo-after-Save never read a mutated file.
                val baseline = workingFile ?: run {
                    val dir = (workDir ?: File(System.getProperty("java.io.tmpdir") ?: ".")).apply { mkdirs() }
                    File.createTempFile("work_", ".xlsx", dir).also { copy ->
                        file.inputStream().use { src -> copy.outputStream().use { out -> src.copyTo(out) } }
                    }
                }
                val session = XlsxEditSession(parsed, baseline)
                OpenedDocument(session.document, session, name)
            }
            main.startsWith("word/") -> {
                val baseline = baselineCopy(file, workingFile, workDir, ".docx")
                val session = try {
                    DocxEditSession(baseline)
                } catch (e: Exception) {
                    if (baseline != workingFile) baseline.delete()
                    throw e
                }
                OpenedDocument(session.document, session, name)
            }
            main.startsWith("ppt/") -> {
                val baseline = baselineCopy(file, workingFile, workDir, ".pptx")
                val session = try {
                    PptxEditSession(baseline)
                } catch (e: Exception) {
                    if (baseline != workingFile) baseline.delete()
                    throw e
                }
                OpenedDocument(session.document, session, name)
            }
            else -> throw OfficeReadException("Unsupported Office package: $main", reason = Reason.NOT_OFFICE)
        }
    }

    /** [workingFile], or a fresh copy of [file] in [workDir]: the immutable baseline an edit session reads. */
    private fun baselineCopy(file: File, workingFile: File?, workDir: File?, suffix: String): File = workingFile ?: run {
        val dir = (workDir ?: File(System.getProperty("java.io.tmpdir") ?: ".")).apply { mkdirs() }
        File.createTempFile("work_", suffix, dir).also { copy ->
            file.inputStream().use { src -> copy.outputStream().use { out -> src.copyTo(out) } }
        }
    }

    private fun readFile(file: File, password: String?, progress: ReadProgress?, name: String?, mime: String?): OfficeDocument {
        val text = textTable(name, mime)
        val head = ByteArray(HEAD_BYTES)
        val n = try {
            RandomAccessFile(file, "r").use { it.read(head) }
        } catch (e: IOException) {
            throw OfficeReadException("Cannot open $file: ${e.message}", e, Reason.CANNOT_OPEN)
        } catch (e: SecurityException) {
            throw OfficeReadException("No permission to read $file", e, Reason.CANNOT_OPEN)
        }
        if (n < (if (text != null) 1 else 8)) throw OfficeReadException("The file is empty or too short", reason = Reason.EMPTY)
        return readable {
            when {
                n >= 2 && head[0] == 'P'.code.toByte() && head[1] == 'K'.code.toByte() -> readPackage(file, progress)
                n >= 8 && head.copyOf(8).contentEquals(OLE_MAGIC) -> readCompound(CompoundFile(file.readBytes()), password, progress)
                text != null && FormatSniffer.isText(head.copyOf(n)) ->
                    CsvParser(file, name.orEmpty().substringBeforeLast('.'), text.separator, progress).parse()
                else -> {
                    val actual = FormatSniffer.sniff(head.copyOf(n))
                    throw OfficeReadException("Not an Office file (${actual ?: "unknown"})", null, Reason.NOT_OFFICE, actual)
                }
            }
        }
    }

    /**
     * Copies the stream to a temporary file in [tempDir], reads it, then deletes the copy.
     * [fileName] and [mimeType], when known, let a CSV or TSV file be read as one.
     */
    @JvmOverloads
    @Throws(OfficeReadException::class)
    fun read(
        input: InputStream,
        tempDir: File,
        password: String? = null,
        progress: ReadProgress? = null,
        fileName: String? = null,
        mimeType: String? = null,
    ): OfficeDocument {
        val tmp = File.createTempFile("office", ".tmp", tempDir)
        try {
            try {
                tmp.outputStream().use { out -> input.copyTo(out) }
            } catch (e: IOException) {
                throw OfficeReadException("Cannot copy the file: ${e.message}", e, Reason.CANNOT_OPEN)
            }
            return readFile(tmp, password, progress, fileName, mimeType)
        } finally {
            tmp.delete()
        }
    }

    /** Reads a content:// or file:// Uri, for example one returned by the system file picker. */
    @JvmOverloads
    @Throws(OfficeReadException::class)
    fun read(context: Context, uri: Uri, password: String? = null, progress: ReadProgress? = null): OfficeDocument {
        if (uri.scheme == "file") uri.path?.let { return read(File(it), password, progress) }
        val input = try {
            context.contentResolver.openInputStream(uri)
        } catch (e: IOException) {
            throw OfficeReadException("Cannot open $uri: ${e.message}", e, Reason.CANNOT_OPEN)
        } catch (e: SecurityException) {
            throw OfficeReadException("No permission to read $uri", e, Reason.CANNOT_OPEN)
        } ?: throw OfficeReadException("Cannot open $uri", reason = Reason.CANNOT_OPEN)
        val name = try {
            context.contentResolver.query(uri, arrayOf(OpenableColumns.DISPLAY_NAME), null, null, null)?.use { c ->
                if (c.moveToFirst()) c.getString(0) else null
            }
        } catch (e: Exception) {
            null
        } ?: uri.lastPathSegment
        val mime = try {
            context.contentResolver.getType(uri)
        } catch (e: Exception) {
            null
        }
        return input.use { read(it, context.cacheDir, password, progress, name, mime) }
    }

    /** How a file named [name] of type [mime] is read as a table of text, or null if it is not one. */
    private class TextTable(val separator: Char?)

    private fun textTable(name: String?, mime: String?): TextTable? {
        val ext = name?.substringAfterLast('.', "")?.lowercase()
        val type = mime?.substringBefore(';')?.trim()?.lowercase()
        return when {
            ext == "tsv" || ext == "tab" || type == "text/tab-separated-values" -> TextTable('\t')
            ext == "csv" || type in CSV_TYPES -> TextTable(null)
            else -> null
        }
    }

    private val CSV_TYPES = setOf("text/csv", "text/comma-separated-values", "application/csv", "text/x-csv", "application/x-csv")

    private fun readPackage(file: File, progress: ReadProgress?): OfficeDocument = OpcPackage(file).use { pkg ->
        val main = pkg.mainPart()
        when {
            main == null -> {
                val actual = FormatSniffer.sniffZip(pkg)
                throw OfficeReadException("Not an Office document ($actual)", null, Reason.NOT_OFFICE, actual)
            }
            main.startsWith("word/") -> DocxParser(pkg, main).parse()
            main.startsWith("xl/") -> XlsxParser(pkg, main, progress).parse()
            main.startsWith("ppt/") -> PptxParser(pkg, main).parse()
            else -> throw OfficeReadException("Unsupported Office package: $main", reason = Reason.NOT_OFFICE)
        }
    }

    /** Runs [read], turning what goes wrong into an [OfficeReadException]. */
    private inline fun <T> readable(read: () -> T): T = try {
        read()
    } catch (e: OfficeReadException) {
        throw e
    } catch (e: java.util.concurrent.CancellationException) {
        throw e
    } catch (e: OutOfMemoryError) {
        throw OfficeReadException("The file is too large to open", e, Reason.TOO_LARGE)
    } catch (e: Exception) {
        throw OfficeReadException("The file is damaged or not supported: ${e.message}", e, Reason.DAMAGED)
    }

    private fun readCompound(cf: CompoundFile, password: String?, progress: ReadProgress?): OfficeDocument =
        when {
            cf.has("EncryptedPackage") -> readEncrypted(cf, password, progress)
            cf.has("WordDocument") -> DocParser(cf, password).parse()
            cf.has("Workbook") || cf.has("Book") -> XlsParser(cf, password).parse()
            cf.has("PowerPoint Document") -> PptParser(cf, password).parse()
            else -> throw OfficeReadException("Unsupported legacy Office file", reason = Reason.NOT_OFFICE)
        }

    /**
     * A password-protected DOCX, XLSX or PPTX. The decrypted ZIP is written to a temporary file
     * in the app's cache directory (java.io.tmpdir), read, and deleted straight away.
     */
    private fun readEncrypted(cf: CompoundFile, password: String?, progress: ReadProgress?): OfficeDocument {
        val zip = decryptPackage(cf, password)
        val tmp = File.createTempFile("office", ".tmp")
        try {
            tmp.writeBytes(zip)
            return readPackage(tmp, progress)
        } finally {
            tmp.delete()
        }
    }

    /** The ZIP in a password-protected DOCX, XLSX or PPTX. */
    private fun decryptPackage(cf: CompoundFile, password: String?): ByteArray {
        val info = cf.stream("EncryptionInfo")
            ?: throw OfficeReadException("Missing EncryptionInfo stream", reason = Reason.DAMAGED)
        val data = cf.stream("EncryptedPackage")
            ?: throw OfficeReadException("Missing EncryptedPackage stream", reason = Reason.DAMAGED)
        if (StandardDecryptor.handles(info)) return StandardDecryptor.decrypt(info, data, password)
        if (password.isNullOrEmpty()) {
            throw OfficeReadException("The file is password protected", reason = Reason.PASSWORD_PROTECTED)
        }
        return AgileDecryptor.decrypt(info, data, password)
    }

    /** Whether a file starting with [head] is one of the containers DOC, XLS and PPT files are. */
    internal fun isCompound(head: ByteArray): Boolean = head.size >= 8 && head.copyOf(8).contentEquals(OLE_MAGIC)

    private const val HEAD_BYTES = 512

    private val OLE_MAGIC = byteArrayOf(
        0xD0.toByte(), 0xCF.toByte(), 0x11, 0xE0.toByte(), 0xA1.toByte(), 0xB1.toByte(), 0x1A, 0xE1.toByte(),
    )
}
