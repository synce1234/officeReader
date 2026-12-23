package com.officeviewer.internal.crypto

import com.officeviewer.OfficeReadException
import com.officeviewer.OfficeReadException.Reason
import com.officeviewer.internal.crypto.AgileSpec.derive
import com.officeviewer.internal.crypto.AgileSpec.fit
import com.officeviewer.internal.crypto.AgileSpec.le32
import com.officeviewer.internal.xml.XElement
import com.officeviewer.internal.xml.Xml
import java.io.ByteArrayInputStream
import java.security.GeneralSecurityException
import java.security.MessageDigest
import javax.crypto.Cipher
import javax.crypto.Mac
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

        val md = keyParams.digest()
        val spin = encryptor.attr("spinCount")?.toIntOrNull() ?: 100_000
        if (spin !in 0..10_000_000) throw damaged("Bad spinCount $spin")
        val h = AgileSpec.passwordHash(md, keyParams.salt, password, spin)
        fun keyFor(block: ByteArray): ByteArray = derive(md, h, block, keyParams.keyBytes)
        val iv = fit(keyParams.salt, keyParams.blockSize)

        val verifierInput = keyParams.decrypt(keyFor(AgileSpec.BLOCK_VERIFIER_INPUT), iv, b64(encryptor, "encryptedVerifierHashInput"))
            .copyOf(keyParams.salt.size)
        val verifierHash = keyParams.decrypt(keyFor(AgileSpec.BLOCK_VERIFIER_HASH), iv, b64(encryptor, "encryptedVerifierHashValue"))
            .copyOf(keyParams.hashSize)
        if (!MessageDigest.isEqual(keyParams.digest().digest(verifierInput), verifierHash)) {
            throw OfficeReadException("Wrong password", reason = Reason.WRONG_PASSWORD)
        }
        val secretKey = keyParams.decrypt(keyFor(AgileSpec.BLOCK_KEY), iv, b64(encryptor, "encryptedKeyValue"))
            .copyOf(keyData.keyBytes)

        root.child("dataIntegrity")?.let { checkIntegrity(it, keyData, secretKey, pkg) }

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
            var len = minOf(AgileSpec.SEGMENT, pkg.size - src)
            len -= len % keyData.blockSize
            if (len <= 0) break
            val segIv = derive(segMd, keyData.salt, le32(segment), keyData.blockSize)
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

    /** Refuses a package that was changed or damaged after it was encrypted, as Office does (2.3.4.14). */
    private fun checkIntegrity(e: XElement, keyData: Params, secretKey: ByteArray, pkg: ByteArray) {
        fun value(block: ByteArray, attr: String): ByteArray =
            keyData.decrypt(secretKey, derive(keyData.digest(), keyData.salt, block, keyData.blockSize), b64(e, attr)).copyOf(keyData.hashSize)
        val mac = keyData.mac(value(AgileSpec.BLOCK_HMAC_KEY, "encryptedHmacKey"))
        if (!MessageDigest.isEqual(mac.doFinal(pkg), value(AgileSpec.BLOCK_HMAC_VALUE, "encryptedHmacValue"))) {
            throw damaged("The encrypted package does not match its integrity data")
        }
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

        fun mac(key: ByteArray): Mac {
            val name = "Hmac" + hashName.replace("-", "")
            return Mac.getInstance(name).apply { init(SecretKeySpec(key, name)) }
        }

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

    private fun u16(b: ByteArray, o: Int) = (b[o].toInt() and 0xFF) or ((b[o + 1].toInt() and 0xFF) shl 8)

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

/** Standard base64; java.util.Base64 needs API 26 and android.util.Base64 is absent in unit tests. */
internal object Base64 {
    fun encode(b: ByteArray): String = buildString(b.size * 4 / 3 + 4) {
        for (i in b.indices step 3) {
            fun at(k: Int) = if (k < b.size) b[k].toInt() and 0xFF else 0
            val v = (at(i) shl 16) or (at(i + 1) shl 8) or at(i + 2)
            append(ALPHABET[v shr 18]).append(ALPHABET[(v shr 12) and 63])
            append(if (i + 1 < b.size) ALPHABET[(v shr 6) and 63] else '=')
            append(if (i + 2 < b.size) ALPHABET[v and 63] else '=')
        }
    }

    private const val ALPHABET = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/"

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
