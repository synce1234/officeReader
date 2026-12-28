package com.officeviewer.internal.vba

import com.officeviewer.internal.ole.CompoundFile
import com.officeviewer.internal.ole.CompoundFileWriter
import com.officeviewer.internal.ole.LE
import com.officeviewer.internal.ppt.PptParser
import java.io.ByteArrayOutputStream

/**
 * The macros of a DOC, XLS or PPT file: its VBA project (MS-OVBA), which files of today keep as a compound file
 * of its own, with everything in it as it was. Macros are only copied here, never run.
 */
internal class VbaProject private constructor(
    private val content: List<CompoundFileWriter.Node>,
    /** The file says who signed the macros. The signature stays behind: it cannot be checked here. */
    val signed: Boolean,
) {
    /** The part "vbaProject.bin". */
    val bytes: ByteArray by lazy { ByteArrayOutputStream().also { CompoundFileWriter.write(it, content) }.toByteArray() }

    companion object {
        const val EXTENSION = "bin"
        const val CONTENT_TYPE = "application/vnd.ms-office.vbaProject"
        const val RELATION = "http://schemas.microsoft.com/office/2006/relationships/vbaProject"

        /** The property of a file's summary with the signature of its macros (MS-OSHARED 2.3.3.2.2.1). */
        private const val SIGNATURE = 0x18
        private const val SUMMARY = "\u0005DocumentSummaryInformation"

        /** The macros of the file [cf]; null when it has none, or they are damaged. */
        fun of(cf: CompoundFile, password: String?): VbaProject? = try {
            val root = cf.root
            when {
                cf.has("WordDocument") -> of(root?.storage("Macros"), root)
                cf.has("Workbook") -> of(root?.storage("_VBA_PROJECT_CUR"), root)
                cf.has("PowerPoint Document") -> PptParser(cf, password).macros()?.let { of(CompoundFile(it).root, root) }
                else -> null
            }
        } catch (_: Exception) {
            null
        }

        private fun of(project: CompoundFile.Storage?, file: CompoundFile.Storage?): VbaProject? {
            val modules = project?.storage("VBA") ?: return null
            if (modules.stream("dir") == null || modules.stream("_VBA_PROJECT") == null || project.stream("PROJECT") == null) return null
            val signed = listOf(file, project).any { s -> s?.stream(SUMMARY)?.let { isSigned(it) } == true }
            return VbaProject(project.nodes(), signed).also { it.bytes }
        }

        private fun isSigned(summary: ByteArray): Boolean {
            val section = LE.i32(summary, 44)
            if (section !in 48..summary.size) return false
            return (0 until LE.i32(summary, section + 4).coerceIn(0, 256)).any { i ->
                val at = section + 8 + i * 8
                // A type, then the size of what follows.
                LE.i32(summary, at) == SIGNATURE && LE.i32(summary, section + LE.i32(summary, at + 4) + 4) > 0
            }
        }

        /**
         * The MIME type of a file whose main part is of type [mainPart], when it is one with macros:
         * "application/vnd.ms-word.document.macroEnabled.12" for a .docm. Null for one without.
         */
        fun mimeType(mainPart: String?): String? =
            mainPart?.takeIf { "macroEnabled" in it && it.endsWith(MAIN) }?.removeSuffix(MAIN)?.replace("macroEnabledTemplate", "macroEnabled")?.plus(".12")

        private const val MAIN = ".main+xml"
    }
}
