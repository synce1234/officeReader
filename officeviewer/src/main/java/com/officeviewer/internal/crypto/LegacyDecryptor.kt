package com.officeviewer.internal.crypto

import com.officeviewer.OfficeReadException
import com.officeviewer.OfficeReadException.Reason
import com.officeviewer.internal.ole.LE
import java.security.MessageDigest

/**
 * Decrypts Office 97-2003 binary encryption (MS-OFFCRYPTO 2.3.5 RC4 CryptoAPI and 2.3.6 Binary RC4)
 * used by password-protected DOC, XLS and PPT files. Runs on the device with platform MD5/SHA-1.
 */
internal class LegacyCipher private constructor(private val keyForBlock: (Int) -> ByteArray) {

    /** Decrypts [length] bytes of [data] starting at [offset] in-place using [block], skipping [skipInBlock] keystream bytes. */
    fun decryptRange(data: ByteArray, offset: Int, length: Int, block: Int, skipInBlock: Int = 0) {
        if (length <= 0 || offset < 0 || offset >= data.size) return
        val end = minOf(offset + length, data.size)
        val rc4 = Rc4(keyForBlock(block))
        if (skipInBlock > 0) rc4.skip(skipInBlock)
        rc4.apply(data, offset, end - offset)
    }

    /** Decrypts [data] from [startOffset] to its end in [blockSize]-byte blocks (used for DOC streams). */
    fun decryptStream(data: ByteArray, startOffset: Int, blockSize: Int) {
        if (startOffset >= data.size) return
        decryptRecord(data, startOffset, data.size - startOffset, blockSize)
    }

    /** Decrypts [length] bytes at [offset] in [data], splitting across [blockSize]-byte stream block boundaries. */
    fun decryptRecord(data: ByteArray, offset: Int, length: Int, blockSize: Int) {
        if (length <= 0 || offset < 0 || offset >= data.size) return
        var pos = offset
        val end = minOf(offset + length, data.size)
        while (pos < end) {
            val block = pos / blockSize
            val inBlock = pos % blockSize
            val chunk = minOf(end - pos, blockSize - inBlock)
            decryptRange(data, pos, chunk, block, inBlock)
            pos += chunk
        }
    }

    /** Simple RC4 stream cipher (256-byte state, zero platform provider quirks on 40-bit padded keys). */
    private class Rc4(key: ByteArray) {
        private val s = IntArray(256) { it }
        private var i = 0
        private var j = 0

        init {
            var k = 0
            for (idx in 0 until 256) {
                k = (k + s[idx] + (key[idx % key.size].toInt() and 0xFF)) and 0xFF
                val tmp = s[idx]; s[idx] = s[k]; s[k] = tmp
            }
        }

        fun skip(n: Int) {
            repeat(n) {
                i = (i + 1) and 0xFF
                j = (j + s[i]) and 0xFF
                val tmp = s[i]; s[i] = s[j]; s[j] = tmp
            }
        }

        fun apply(data: ByteArray, offset: Int, length: Int) {
            for (p in offset until offset + length) {
                i = (i + 1) and 0xFF
                j = (j + s[i]) and 0xFF
                val tmp = s[i]; s[i] = s[j]; s[j] = tmp
                val ks = s[(s[i] + s[j]) and 0xFF]
                data[p] = ((data[p].toInt() and 0xFF) xor ks).toByte()
            }
        }
    }

    companion object {
        /**
         * Parses an Office binary encryption header at [offset]..[offset]+[length] and verifies [password].
         * Throws [Reason.PASSWORD_PROTECTED] if password is null/empty, [Reason.WRONG_PASSWORD] if wrong,
         * or [Reason.ENCRYPTION_UNSUPPORTED] for non-RC4 schemes.
         */
        fun open(header: ByteArray, offset: Int, length: Int, password: String?): LegacyCipher {
            if (password.isNullOrEmpty()) {
                throw OfficeReadException("The file is password protected", reason = Reason.PASSWORD_PROTECTED)
            }
            if (offset < 0 || length < 4 || offset + length > header.size) {
                throw OfficeReadException("Encryption header is too short", reason = Reason.DAMAGED)
            }
            val major = LE.u16(header, offset)
            val minor = LE.u16(header, offset + 2)
            val pwBytes = password.take(255).toByteArray(Charsets.UTF_16LE)
            return when {
                major == 1 && minor == 1 -> openBinaryRc4(header, offset, length, pwBytes)
                major in 2..4 && minor == 2 -> openCryptoApi(header, offset, length, pwBytes)
                else -> throw OfficeReadException("Unsupported legacy encryption $major.$minor", reason = Reason.ENCRYPTION_UNSUPPORTED)
            }
        }

        private fun openBinaryRc4(h: ByteArray, off: Int, len: Int, pwBytes: ByteArray): LegacyCipher {
            if (len < 52) throw OfficeReadException("Binary RC4 header is too short", reason = Reason.DAMAGED)
            val salt = h.copyOfRange(off + 4, off + 20)
            val encVerifier = h.copyOfRange(off + 20, off + 36)
            val encHash = h.copyOfRange(off + 36, off + 52)

            val md5 = MessageDigest.getInstance("MD5")
            val h0 = md5.digest(pwBytes).copyOf(5)
            val buf = ByteArray(16 * (5 + 16))
            for (k in 0 until 16) {
                System.arraycopy(h0, 0, buf, k * 21, 5)
                System.arraycopy(salt, 0, buf, k * 21 + 5, 16)
            }
            val base = md5.digest(buf).copyOf(5)
            val keyFn: (Int) -> ByteArray = { block ->
                val d = MessageDigest.getInstance("MD5")
                d.update(base)
                d.update(le32(block))
                d.digest()
            }
            val verify = encVerifier + encHash
            Rc4(keyFn(0)).apply(verify, 0, verify.size)
            val actual = MessageDigest.getInstance("MD5").digest(verify.copyOf(16))
            if (!MessageDigest.isEqual(actual, verify.copyOfRange(16, 32))) {
                throw OfficeReadException("Wrong password", reason = Reason.WRONG_PASSWORD)
            }
            return LegacyCipher(keyFn)
        }

        private fun openCryptoApi(h: ByteArray, off: Int, len: Int, pwBytes: ByteArray): LegacyCipher {
            if (len < 12) throw OfficeReadException("CryptoAPI header is too short", reason = Reason.DAMAGED)
            val headerSize = LE.i32(h, off + 8)
            val encHdr = off + 12
            val verOff = encHdr + headerSize
            if (headerSize < 32 || verOff + 40 > off + len) {
                throw OfficeReadException("Bad CryptoAPI header size $headerSize", reason = Reason.DAMAGED)
            }
            val algId = LE.i32(h, encHdr + 8)
            val algHash = LE.i32(h, encHdr + 12)
            if (algId != 0 && algId != 0x00006801) {
                throw OfficeReadException("Unsupported CryptoAPI cipher 0x${algId.toString(16)}", reason = Reason.ENCRYPTION_UNSUPPORTED)
            }
            if (algHash != 0 && algHash != 0x00008004) {
                throw OfficeReadException("Unsupported CryptoAPI hash 0x${algHash.toString(16)}", reason = Reason.ENCRYPTION_UNSUPPORTED)
            }
            val keyBits = LE.i32(h, encHdr + 16).let { if (it == 0) 40 else it }
            if (keyBits < 40 || keyBits > 128 || keyBits % 8 != 0) {
                throw OfficeReadException("Unsupported CryptoAPI key size $keyBits", reason = Reason.ENCRYPTION_UNSUPPORTED)
            }
            val saltSize = LE.i32(h, verOff)
            if (saltSize != 16 || verOff + 40 > off + len) {
                throw OfficeReadException("Bad CryptoAPI salt size $saltSize", reason = Reason.DAMAGED)
            }
            val salt = h.copyOfRange(verOff + 4, verOff + 20)
            val encVerifier = h.copyOfRange(verOff + 20, verOff + 36)
            val hashSize = LE.i32(h, verOff + 36).coerceIn(1, 64)
            if (verOff + 40 + hashSize > off + len) {
                throw OfficeReadException("CryptoAPI verifier hash is truncated", reason = Reason.DAMAGED)
            }
            val encHash = h.copyOfRange(verOff + 40, verOff + 40 + hashSize)

            val sha1 = MessageDigest.getInstance("SHA-1")
            sha1.update(salt)
            sha1.update(pwBytes)
            val base = sha1.digest()
            val keyBytes = keyBits / 8
            val keyFn: (Int) -> ByteArray = { block ->
                val d = MessageDigest.getInstance("SHA-1")
                d.update(base)
                d.update(le32(block))
                val digest = d.digest()
                // MS-OFFCRYPTO 2.3.5.2: a 40-bit RC4 key is zero-padded to 16 bytes.
                if (keyBits == 40) digest.copyOf(5) + ByteArray(11) else digest.copyOf(keyBytes)
            }
            val verify = encVerifier + encHash
            Rc4(keyFn(0)).apply(verify, 0, verify.size)
            val actual = MessageDigest.getInstance("SHA-1").digest(verify.copyOf(16))
            if (!MessageDigest.isEqual(actual, verify.copyOfRange(16, 16 + hashSize))) {
                throw OfficeReadException("Wrong password", reason = Reason.WRONG_PASSWORD)
            }
            return LegacyCipher(keyFn)
        }

        private fun le32(v: Int) = byteArrayOf(v.toByte(), (v shr 8).toByte(), (v shr 16).toByte(), (v shr 24).toByte())
    }
}
