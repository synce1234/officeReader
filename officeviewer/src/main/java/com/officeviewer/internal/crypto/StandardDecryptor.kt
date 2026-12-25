package com.officeviewer.internal.crypto

import com.officeviewer.OfficeReadException
import com.officeviewer.OfficeReadException.Reason
import com.officeviewer.internal.crypto.AgileSpec.le32
import com.officeviewer.internal.ole.LE
import java.security.GeneralSecurityException
import java.security.MessageDigest
import javax.crypto.Cipher
import javax.crypto.spec.SecretKeySpec

/**
 * Decrypts a DOCX, XLSX or PPTX protected with Standard encryption (MS-OFFCRYPTO 2.3.4.5-9), as
 * Office 2007 writes it: AES in ECB mode, with a key made from the password with SHA-1. Unlike
 * Agile encryption it has nothing to tell a damaged package by.
 */
internal object StandardDecryptor {

    /** Excel encrypts some files, such as workbooks with a protected structure, with this and opens them without asking. */
    private const val DEFAULT_PASSWORD = "VelvetSweatshop"

    private const val SPIN = 50_000
    private const val FLAG_EXTERNAL = 0x10
    private const val FLAG_AES = 0x20
    private const val SHA1 = 0x8004
    private const val BLOCK = 16
    private const val VERIFIER_HASH = 32

    /** Whether [info], an EncryptionInfo stream, says that Standard encryption is used. */
    fun handles(info: ByteArray): Boolean = info.size >= 8 && LE.u16(info, 0) in 2..4 && LE.u16(info, 2) == 2

    /** Returns the decrypted package (a ZIP). Without a [password], only a file with Excel's default one opens. */
    fun decrypt(info: ByteArray, pkg: ByteArray, password: String?): ByteArray {
        val given = !password.isNullOrEmpty()
        try {
            return decryptOrThrow(info, pkg, if (given) password!! else DEFAULT_PASSWORD)
        } catch (e: OfficeReadException) {
            // Without a password to try, the first thing to say is that one is needed.
            if (given || e.reason != Reason.WRONG_PASSWORD) throw e
            throw OfficeReadException("The file is password protected", reason = Reason.PASSWORD_PROTECTED)
        } catch (e: GeneralSecurityException) {
            throw unsupported("Cipher not available: ${e.message}", e)
        } catch (e: Exception) {
            throw OfficeReadException("Cannot read the encryption data: ${e.message}", e, Reason.DAMAGED)
        }
    }

    private fun decryptOrThrow(info: ByteArray, pkg: ByteArray, password: String): ByteArray {
        // EncryptionInfo: version, flags, header size, header, verifier.
        val headerSize = LE.i32(info, 8)
        val header = 12
        if (headerSize < 32 || headerSize > info.size - header) throw damaged("Bad encryption header size $headerSize")
        val flags = LE.i32(info, header)
        val algorithm = LE.i32(info, header + 8)
        val hash = LE.i32(info, header + 12)
        val statedBits = LE.i32(info, header + 16)
        if (flags and FLAG_EXTERNAL != 0) throw unsupported("External encryption is not supported")
        val keyBits = when (algorithm) {
            0x660E -> 128
            0x660F -> 192
            0x6610 -> 256
            0 -> if (flags and FLAG_AES != 0) 128 else throw unsupported("The cipher is not named")
            else -> throw unsupported("Cipher 0x${algorithm.toString(16)} is not supported")
        }
        if (statedBits != 0 && statedBits != keyBits) throw damaged("Bad AES key size $statedBits")
        if (hash != 0 && hash != SHA1) throw unsupported("Hash 0x${hash.toString(16)} is not supported")

        val verifier = header + headerSize
        if (info.size < verifier + 4 + BLOCK + BLOCK + 4 + VERIFIER_HASH) throw damaged("The password verifier is cut short")
        if (LE.i32(info, verifier) != BLOCK) throw damaged("Bad salt size")
        val salt = info.copyOfRange(verifier + 4, verifier + 4 + BLOCK)
        val input = verifier + 4 + BLOCK
        val inputHash = input + BLOCK + 4

        val sha1 = MessageDigest.getInstance("SHA-1")
        val cipher = Cipher.getInstance("AES/ECB/NoPadding")
        cipher.init(Cipher.DECRYPT_MODE, SecretKeySpec(key(sha1, salt, password, keyBits / 8), "AES"))
        val expected = sha1.digest(cipher.doFinal(info, input, BLOCK))
        val stated = cipher.doFinal(info, inputHash, VERIFIER_HASH).copyOf(expected.size)
        if (!MessageDigest.isEqual(expected, stated)) throw OfficeReadException("Wrong password", reason = Reason.WRONG_PASSWORD)

        // The package: an 8-byte size, then whole blocks; what is beyond the size, or not a whole block, is padding.
        if (pkg.size < 8) throw damaged("EncryptedPackage is too short")
        val size = LE.i32(pkg, 0)
        val blocks = (pkg.size - 8) / BLOCK * BLOCK
        if (size < 0 || LE.i32(pkg, 4) != 0 || size > blocks) throw damaged("EncryptedPackage is cut short")
        return cipher.doFinal(pkg, 8, blocks).copyOf(size)
    }

    /** The key for [password] (2.3.4.7): its hash, stretched the way CryptoAPI's CryptDeriveKey does. */
    private fun key(sha1: MessageDigest, salt: ByteArray, password: String, bytes: Int): ByteArray {
        val h = sha1.digest(AgileSpec.passwordHash(sha1, salt, password, SPIN) + le32(0))
        fun half(fill: Int): ByteArray {
            val block = ByteArray(64) { i -> (fill xor if (i < h.size) h[i].toInt() else 0).toByte() }
            return sha1.digest(block)
        }
        return (half(0x36) + half(0x5C)).copyOf(bytes)
    }

    private fun damaged(msg: String) = OfficeReadException(msg, reason = Reason.DAMAGED)

    private fun unsupported(msg: String, cause: Throwable? = null) =
        OfficeReadException(msg, cause, Reason.ENCRYPTION_UNSUPPORTED)
}
