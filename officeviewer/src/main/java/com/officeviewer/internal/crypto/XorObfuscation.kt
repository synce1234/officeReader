package com.officeviewer.internal.crypto

import com.officeviewer.OfficeReadException
import com.officeviewer.OfficeReadException.Reason
import java.nio.charset.Charset

/**
 * Undoes the XOR obfuscation of Office 95 (MS-OFFCRYPTO 2.3.7), which Office 97-2003 can still save DOC and
 * XLS files with. Only the first 15 characters of the password count.
 */
internal class XorObfuscation private constructor(private val array: IntArray) {

    /** Restores [length] bytes at [offset] in [data], in the body of an XLS record of [recordSize] bytes (method 1). */
    fun decodeXls(data: ByteArray, offset: Int, length: Int, recordSize: Int) {
        for (p in offset until minOf(offset + length, data.size)) {
            val v = (data[p].toInt() and 0xFF) xor array[(p + recordSize) and 15]
            data[p] = ((v shr 5) or (v shl 3)).toByte()
        }
    }

    /** Restores a stream of a DOC file from [offset] on (method 2). */
    fun decodeDoc(data: ByteArray, offset: Int) {
        for (p in offset until data.size) {
            val b = data[p].toInt() and 0xFF
            // A byte that is zero, or would become zero, is stored as it is.
            if (b != 0 && b != array[p and 15]) data[p] = (b xor array[p and 15]).toByte()
        }
    }

    companion object {
        private const val MAX_LENGTH = 15

        /** The ANSI code pages of Windows, one of which a password that is not plain ASCII was typed in. */
        private val CODE_PAGES = listOf(
            "windows-1252", "windows-1258", "windows-1250", "windows-1251", "windows-1253", "windows-1254", "windows-1255",
            "windows-1256", "windows-1257", "x-windows-874", "windows-31j", "GBK", "x-windows-949", "Big5",
        )

        private val PAD = intArrayOf(0xBB, 0xFF, 0xFF, 0xBA, 0xFF, 0xFF, 0xB9, 0x80, 0x00, 0xBE, 0x0F, 0x00, 0xBF, 0x0F, 0x00)

        /** Checks [password] against the [key] and the [verifier] that the file holds. */
        fun open(key: Int, verifier: Int, password: String?): XorObfuscation {
            if (password.isNullOrEmpty()) {
                throw OfficeReadException("The file is password protected", reason = Reason.PASSWORD_PROTECTED)
            }
            val bytes = candidates(password).firstOrNull { it.isNotEmpty() && key(it) == key && verifier(it) == verifier }
                ?: throw OfficeReadException("Wrong password", reason = Reason.WRONG_PASSWORD)
            return XorObfuscation(
                IntArray(16) { i ->
                    val b = if (i < bytes.size) bytes[i] else PAD[i - bytes.size]
                    val v = b xor (if (i % 2 == 0) key and 0xFF else key shr 8)
                    (v shr 1) or (v and 1 shl 7)
                },
            )
        }

        /** The single-byte strings that [password] may have been turned into (2.3.7.4). */
        private fun candidates(password: String): Sequence<IntArray> = sequence {
            yield(IntArray(minOf(password.length, MAX_LENGTH)) { i ->
                val c = password[i].code
                if (c and 0xFF != 0) c and 0xFF else c shr 8
            })
            if (password.all { it.code < 0x80 }) return@sequence
            for (name in CODE_PAGES) {
                // A device may lack some of them.
                val page = runCatching { Charset.forName(name) }.getOrNull() ?: continue
                if (!page.newEncoder().canEncode(password)) continue
                val bytes = password.toByteArray(page)
                yield(IntArray(minOf(bytes.size, MAX_LENGTH)) { bytes[it].toInt() and 0xFF })
            }
        }

        /** CreateXorKey_Method1, with its tables worked out: each is a step of a 16-bit shift register. */
        private fun key(password: IntArray): Int {
            var base = 0x8000
            var end = 0xFFFF
            var key = 0
            fun step(v: Int): Int {
                val r = ((v shl 1) or (v shr 15)) and 0xFFFF
                return if (r and 1 != 0) r xor 0x1020 else r
            }
            for (i in password.indices.reversed()) {
                // The eighth bit of a character does not count.
                for (bit in 0 until 8) {
                    base = step(base)
                    if (bit < 7 && password[i] shr bit and 1 != 0) key = key xor base
                    end = step(end)
                }
            }
            return key xor end
        }

        /** CreatePasswordVerifier_Method1. */
        private fun verifier(password: IntArray): Int {
            var v = 0
            for (i in password.indices.reversed()) v = rotate15(v) xor password[i]
            return rotate15(v) xor password.size xor 0xCE4B
        }

        private fun rotate15(v: Int) = ((v shl 1) and 0x7FFF) or (v shr 14 and 1)
    }
}
