package com.officeviewer.internal

import java.nio.ByteBuffer
import java.nio.charset.CharacterCodingException
import java.nio.charset.CodingErrorAction

/** Names what a file that is not an Office document really is, from its first bytes. */
internal object FormatSniffer {

    /** A short format name such as "PDF", "RTF", "PNG" or "TXT", or null if not recognised. */
    fun sniff(head: ByteArray): String? {
        fun starts(vararg b: Int, at: Int = 0) =
            head.size >= at + b.size && b.indices.all { head[at + it].toInt() and 0xFF == b[it] }
        fun startsText(s: String, at: Int = 0) = starts(*s.map { it.code }.toIntArray(), at = at)

        return when {
            startsText("%PDF") -> "PDF"
            startsText("{\\rtf") -> "RTF"
            starts(0x89, 'P'.code, 'N'.code, 'G'.code) -> "PNG"
            starts(0xFF, 0xD8, 0xFF) -> "JPEG"
            startsText("GIF8") -> "GIF"
            startsText("RIFF") && startsText("WEBP", at = 8) -> "WebP"
            startsText("ftyp", at = 4) && (startsText("heic", at = 8) || startsText("mif1", at = 8)) -> "HEIC"
            startsText("BM") && head.size > 14 && head[6].toInt() == 0 && head[7].toInt() == 0 -> "BMP"
            starts('I'.code, 'I'.code, 0x2A, 0x00) || starts('M'.code, 'M'.code, 0x00, 0x2A) -> "TIFF"
            starts(0x1F, 0x8B) -> "GZIP"
            startsText("Rar!") -> "RAR"
            starts('7'.code, 'z'.code, 0xBC, 0xAF) -> "7Z"
            else -> sniffText(head)
        }
    }

    /** For a ZIP that has no Office content: OpenDocument, EPUB, or a plain ZIP archive. */
    fun sniffZip(pkg: OpcPackage): String {
        val mime = try {
            pkg.bytes("mimetype")?.toString(Charsets.US_ASCII)?.trim()
        } catch (e: Exception) {
            null
        }
        return when (mime) {
            "application/vnd.oasis.opendocument.text" -> "ODT"
            "application/vnd.oasis.opendocument.spreadsheet" -> "ODS"
            "application/vnd.oasis.opendocument.presentation" -> "ODP"
            "application/epub+zip" -> "EPUB"
            else -> "ZIP"
        }
    }

    /**
     * Whether [head] looks like text: UTF-16 with a byte order mark, or bytes without the control
     * characters binary files are full of. Any 8-bit encoding passes.
     */
    fun isText(head: ByteArray): Boolean {
        if (head.size >= 2 && ((head[0] == 0xFF.toByte() && head[1] == 0xFE.toByte()) || (head[0] == 0xFE.toByte() && head[1] == 0xFF.toByte()))) {
            return true
        }
        return head.none { val c = it.toInt() and 0xFF; c < 0x20 && c != 9 && c != 10 && c != 13 && c != 12 }
    }

    private fun sniffText(head: ByteArray): String? {
        var bytes = head
        if (bytes.size >= 3 && bytes[0] == 0xEF.toByte() && bytes[1] == 0xBB.toByte() && bytes[2] == 0xBF.toByte()) {
            bytes = bytes.copyOfRange(3, bytes.size)
        }
        if (bytes.any { it.toInt() == 0 }) return null
        // The head may end in the middle of a multi-byte character: drop up to 3 trailing bytes.
        val text = (0..3).firstNotNullOfOrNull { cut ->
            if (cut > bytes.size) return@firstNotNullOfOrNull null
            decodeUtf8(bytes.copyOfRange(0, bytes.size - cut))
        } ?: return null
        if (text.any { it.code < 0x20 && it !in "\t\r\n\u000C" }) return null
        val start = text.trimStart().lowercase()
        return when {
            start.startsWith("<!doctype html") || start.startsWith("<html") -> "HTML"
            start.startsWith("<") -> "XML"
            start.startsWith("{") || start.startsWith("[") -> "JSON"
            else -> "TXT"
        }
    }

    private fun decodeUtf8(b: ByteArray): String? = try {
        Charsets.UTF_8.newDecoder()
            .onMalformedInput(CodingErrorAction.REPORT)
            .onUnmappableCharacter(CodingErrorAction.REPORT)
            .decode(ByteBuffer.wrap(b))
            .toString()
    } catch (e: CharacterCodingException) {
        null
    }
}
