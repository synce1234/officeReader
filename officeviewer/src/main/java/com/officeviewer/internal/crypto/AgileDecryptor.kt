package com.officeviewer.internal.crypto

import com.officeviewer.OfficeReadException
import com.officeviewer.OfficeReadException.Reason
import com.officeviewer.internal.xml.XElement
import com.officeviewer.internal.xml.Xml
import java.io.ByteArrayInputStream
import java.security.GeneralSecurityException
import java.security.MessageDigest
import javax.crypto.Cipher
import javax.crypto.spec.IvParameterSpec
import javax.crypto.spec.SecretKeySpec

/**
 * Decrypts a password-protected DOCX, XLSX or PPTX: the EncryptionInfo and EncryptedPackage
 * streams of the compound file Office writes instead of the ZIP. Supports Agile encryption
 * (MS-OFFCRYPTO 2.3.4.10-15), which Office 2010 and later use by default. Runs entirely on
 * the device with the platform's AES and SHA implementations.
 */
internal object AgileDecryptor {

    /** Returns the decrypted package (a ZIP). */
    fun decrypt(encryptionInfo: ByteArray, encryptedPackage: ByteArray, password: String): ByteArray {
        try {
            return decryptOrThrow(encryptionInfo, encryptedPackage, password)
        } catch (e: OfficeReadException) {
            throw e
        } catch (e: GeneralSecurityException) {
            throw unsupported("Cipher not available: ${e.message}", e)
        } catch (e: Exception) {
            throw OfficeReadException("Cannot read the encryption data: ${e.message}", e, Reason.DAMAGED)
        }
    }

    private fun decryptOrThrow(info: ByteArray, pkg: ByteArray, password: String): ByteArray {
        if (info.size < 8) throw OfficeReadException("EncryptionInfo is too short", reason = Reason.DAMAGED)
        val major = u16(info, 0)
        val minor = u16(info, 2)
        if (major != 4 || minor != 4) throw unsupported("Encryption version $major.$minor is not supported")

        val root = Xml.parse(ByteArrayInputStream(info, 8, info.size - 8))
        val keyData = Params.of(root.child("keyData") ?: throw damaged("Missing keyData"))
        val encryptor = root.child("keyEncryptors")?.children("keyEncryptor")
            ?.firstOrNull { it.attr("uri")?.endsWith("/keyEncryptor/password") == true }
            ?.child("encryptedKey")
            ?: throw unsupported("The file is not protected by a password (certificate encryption)")
        val keyParams = Params.of(encryptor)

        // Password key: H0 = H(salt + password), then spinCount rounds of H(iterator + H).
        val md = keyParams.digest()
        var h = md.digest(keyParams.salt + password.toByteArray(Charsets.UTF_16LE))
        val spin = encryptor.attr("spinCount")?.toIntOrNull() ?: 100_000
        if (spin !in 0..10_000_000) throw damaged("Bad spinCount $spin")
        for (i in 0 until spin) {
            md.update(le32(i))
            md.update(h)
            h = md.digest()
        }
        fun keyFor(block: ByteArray): ByteArray {
            md.update(h)
            md.update(block)
            return fit(md.digest(), keyParams.keyBytes)
        }
        val iv = fit(keyParams.salt, keyParams.blockSize)

        val verifierInput = keyParams.decrypt(keyFor(BLOCK_VERIFIER_INPUT), iv, b64(encryptor, "encryptedVerifierHashInput"))
            .copyOf(keyParams.salt.size)
        val verifierHash = keyParams.decrypt(keyFor(BLOCK_VERIFIER_HASH), iv, b64(encryptor, "encryptedVerifierHashValue"))
            .copyOf(keyParams.hashSize)
        if (!MessageDigest.isEqual(keyParams.digest().digest(verifierInput), verifierHash)) {
            throw OfficeReadException("Wrong password", reason = Reason.WRONG_PASSWORD)
        }
        val secretKey = keyParams.decrypt(keyFor(BLOCK_KEY), iv, b64(encryptor, "encryptedKeyValue"))
            .copyOf(keyData.keyBytes)

        // The package: an 8-byte size, then 4096-byte segments, each with its own IV.
        if (pkg.size < 8) throw damaged("EncryptedPackage is too short")
        val size = le64(pkg, 0)
        if (size < 0 || size > pkg.size - 8) throw damaged("Bad package size $size")
        val out = ByteArray(size.toInt())
        val segMd = keyData.digest()
        var src = 8
        var dst = 0
        var segment = 0
        while (dst < out.size && src < pkg.size) {
            var len = minOf(SEGMENT, pkg.size - src)
            len -= len % keyData.blockSize
            if (len <= 0) break
            segMd.update(keyData.salt)
            segMd.update(le32(segment))
            val segIv = fit(segMd.digest(), keyData.blockSize)
            val plain = keyData.cipher(secretKey, segIv).doFinal(pkg, src, len)
            val n = minOf(plain.size, out.size - dst)
            System.arraycopy(plain, 0, out, dst, n)
            src += len
            dst += n
            segment++
        }
        if (dst < out.size) throw damaged("EncryptedPackage is cut short")
        return out
    }

    /** Cipher and hash settings of keyData or a password key encryptor. */
    private class Params(
        val salt: ByteArray,
        val blockSize: Int,
        val keyBytes: Int,
        val hashSize: Int,
        private val hashName: String,
    ) {
        fun digest(): MessageDigest = MessageDigest.getInstance(hashName)

        fun cipher(key: ByteArray, iv: ByteArray): Cipher =
            Cipher.getInstance("AES/CBC/NoPadding").apply {
                init(Cipher.DECRYPT_MODE, SecretKeySpec(key, "AES"), IvParameterSpec(iv))
            }

        fun decrypt(key: ByteArray, iv: ByteArray, data: ByteArray): ByteArray {
            if (data.isEmpty() || data.size % blockSize != 0) throw damaged("Bad encrypted value length ${data.size}")
            return cipher(key, iv).doFinal(data)
        }

        companion object {
            fun of(e: XElement): Params {
                val cipher = e.attr("cipherAlgorithm")
                if (cipher != "AES") throw unsupported("Cipher $cipher is not supported")
                val chaining = e.attr("cipherChaining")
                if (chaining != "ChainingModeCBC") throw unsupported("Chaining $chaining is not supported")
                val hashName = when (e.attr("hashAlgorithm")) {
                    "SHA1", "SHA-1" -> "SHA-1"
                    "SHA256" -> "SHA-256"
                    "SHA384" -> "SHA-384"
                    "SHA512" -> "SHA-512"
                    "MD5" -> "MD5"
                    else -> throw unsupported("Hash ${e.attr("hashAlgorithm")} is not supported")
                }
                val keyBits = e.attr("keyBits")?.toIntOrNull() ?: throw damaged("Missing keyBits")
                if (keyBits !in setOf(128, 192, 256)) throw unsupported("AES key size $keyBits is not supported")
                val blockSize = e.attr("blockSize")?.toIntOrNull() ?: 16
                if (blockSize != 16) throw damaged("Bad AES block size $blockSize")
                return Params(
                    salt = b64(e, "saltValue"),
                    blockSize = blockSize,
                    keyBytes = keyBits / 8,
                    hashSize = e.attr("hashSize")?.toIntOrNull() ?: MessageDigest.getInstance(hashName).digestLength,
                    hashName = hashName,
                )
            }
        }
    }

    private const val SEGMENT = 4096
    private val BLOCK_VERIFIER_INPUT = bytes(0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79)
    private val BLOCK_VERIFIER_HASH = bytes(0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e)
    private val BLOCK_KEY = bytes(0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6)

    private fun bytes(vararg v: Int) = ByteArray(v.size) { v[it].toByte() }

    /** Truncates [b] to [n] bytes, or pads it with 0x36 (MS-OFFCRYPTO 2.3.4.11). */
    private fun fit(b: ByteArray, n: Int): ByteArray =
        if (b.size >= n) b.copyOf(n) else b + ByteArray(n - b.size) { 0x36 }

    private fun u16(b: ByteArray, o: Int) = (b[o].toInt() and 0xFF) or ((b[o + 1].toInt() and 0xFF) shl 8)

    private fun le32(v: Int) = byteArrayOf(v.toByte(), (v shr 8).toByte(), (v shr 16).toByte(), (v shr 24).toByte())

    private fun le64(b: ByteArray, o: Int): Long {
        var v = 0L
        for (i in 7 downTo 0) v = (v shl 8) or (b[o + i].toLong() and 0xFF)
        return v
    }

    private fun b64(e: XElement, attr: String): ByteArray =
        Base64.decode(e.attr(attr) ?: throw damaged("Missing $attr")) ?: throw damaged("Bad base64 in $attr")

    private fun damaged(msg: String) = OfficeReadException(msg, reason = Reason.DAMAGED)

    private fun unsupported(msg: String, cause: Throwable? = null) =
        OfficeReadException(msg, cause, Reason.ENCRYPTION_UNSUPPORTED)
}

/** Standard base64 decoding; java.util.Base64 needs API 26 and android.util.Base64 is absent in unit tests. */
internal object Base64 {
    fun decode(s: String): ByteArray? {
        val out = java.io.ByteArrayOutputStream(s.length * 3 / 4)
        var buf = 0
        var bits = 0
        for (c in s) {
            val v = when (c) {
                in 'A'..'Z' -> c - 'A'
                in 'a'..'z' -> c - 'a' + 26
                in '0'..'9' -> c - '0' + 52
                '+', '-' -> 62
                '/', '_' -> 63
                '=' -> break
                ' ', '\n', '\r', '\t' -> continue
                else -> return null
            }
            buf = (buf shl 6) or v
            bits += 6
            if (bits >= 8) {
                bits -= 8
                out.write((buf shr bits) and 0xFF)
            }
        }
        return out.toByteArray()
    }
}
