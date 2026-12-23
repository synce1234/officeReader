package com.officeviewer.internal.crypto

import com.officeviewer.internal.crypto.AgileSpec.derive
import com.officeviewer.internal.crypto.AgileSpec.le32
import com.officeviewer.internal.ole.CompoundFileWriter
import com.officeviewer.internal.ole.CompoundFileWriter.Storage
import com.officeviewer.internal.ole.CompoundFileWriter.Stream
import java.io.ByteArrayOutputStream
import java.io.File
import java.io.IOException
import java.io.InputStream
import java.security.MessageDigest
import java.security.SecureRandom
import javax.crypto.Cipher
import javax.crypto.Mac
import javax.crypto.spec.IvParameterSpec
import javax.crypto.spec.SecretKeySpec

/**
 * Protects a DOCX, XLSX or PPTX with a password the way Office 2010 and later do by default:
 * Agile encryption with AES-256 in CBC mode and SHA-512, in a compound file. Every call uses new
 * random salts and keys.
 */
internal object AgileEncryptor {
    /** The longest password Office takes. */
    const val MAX_PASSWORD = 255

    private const val SPIN_COUNT = 100_000
    private const val BLOCK = 16
    private const val KEY = 32
    private const val HASH = 64
    private val random = SecureRandom()

    /** Writes the package [zip] to [target] encrypted with [password]; [tempDir] holds only encrypted data. */
    fun encrypt(zip: File, target: File, password: String, tempDir: File?) {
        require(password.length in 1..MAX_PASSWORD) { "The password must have 1 to $MAX_PASSWORD characters" }
        val salt = randomBytes(BLOCK)
        val key = randomBytes(KEY)
        val hmacKey = randomBytes(HASH)
        val encrypted = File.createTempFile("office_enc_", ".tmp", tempDir)
        try {
            val mac = Mac.getInstance("HmacSHA512").apply { init(SecretKeySpec(hmacKey, "HmacSHA512")) }
            encryptPackage(zip, encrypted, key, salt, mac)
            val info = encryptionInfo(password, key, salt, hmacKey, mac.doFinal())
            CompoundFileWriter.write(
                target,
                listOf(
                    dataSpaces(),
                    Stream("EncryptionInfo", info),
                    Stream("EncryptedPackage", encrypted.length()) { encrypted.inputStream() },
                ),
            )
        } finally {
            encrypted.delete()
        }
    }

    /** The size, then the segments, the last filled up to a whole block; [mac] hears all of it. */
    private fun encryptPackage(zip: File, out: File, key: ByteArray, salt: ByteArray, mac: Mac) {
        val size = zip.length()
        if (size > Int.MAX_VALUE - 1024 * 1024) throw IOException("The document is too large to protect with a password")
        val sha = sha512()
        out.outputStream().buffered().use { o ->
            fun put(b: ByteArray) {
                mac.update(b)
                o.write(b)
            }
            put(le32(size.toInt()) + ByteArray(4))
            zip.inputStream().use { input ->
                val buffer = ByteArray(AgileSpec.SEGMENT)
                var left = size
                var segment = 0
                while (left > 0) {
                    val n = input.readFully(buffer)
                    if (n <= 0 || n > left) throw IOException("The document changed while it was being saved")
                    val padded = (n + BLOCK - 1) / BLOCK * BLOCK
                    buffer.fill(0, n, padded)
                    put(aes(key, derive(sha, salt, le32(segment++), BLOCK)).doFinal(buffer, 0, padded))
                    left -= n
                }
            }
        }
    }

    private fun InputStream.readFully(buffer: ByteArray): Int {
        var n = 0
        while (n < buffer.size) {
            val r = read(buffer, n, buffer.size - n)
            if (r < 0) break
            n += r
        }
        return n
    }

    private fun encryptionInfo(password: String, key: ByteArray, salt: ByteArray, hmacKey: ByteArray, hmac: ByteArray): ByteArray {
        val sha = sha512()
        val passwordSalt = randomBytes(BLOCK)
        val hash = AgileSpec.passwordHash(sha, passwordSalt, password, SPIN_COUNT)
        fun byPassword(block: ByteArray, value: ByteArray) =
            Base64.encode(aes(derive(sha, hash, block, KEY), passwordSalt).doFinal(value))
        fun byKey(block: ByteArray, value: ByteArray) =
            Base64.encode(aes(key, derive(sha, salt, block, BLOCK)).doFinal(value))
        val verifier = randomBytes(BLOCK)
        val cipher = """blockSize="$BLOCK" keyBits="${KEY * 8}" hashSize="$HASH" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512""""
        val xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>""" + "\r\n" +
            """<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password">""" +
            """<keyData saltSize="$BLOCK" $cipher saltValue="${Base64.encode(salt)}"/>""" +
            """<dataIntegrity encryptedHmacKey="${byKey(AgileSpec.BLOCK_HMAC_KEY, hmacKey)}" encryptedHmacValue="${byKey(AgileSpec.BLOCK_HMAC_VALUE, hmac)}"/>""" +
            """<keyEncryptors><keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password">""" +
            """<p:encryptedKey spinCount="$SPIN_COUNT" saltSize="$BLOCK" $cipher saltValue="${Base64.encode(passwordSalt)}"""" +
            """ encryptedVerifierHashInput="${byPassword(AgileSpec.BLOCK_VERIFIER_INPUT, verifier)}"""" +
            """ encryptedVerifierHashValue="${byPassword(AgileSpec.BLOCK_VERIFIER_HASH, sha512().digest(verifier))}"""" +
            """ encryptedKeyValue="${byPassword(AgileSpec.BLOCK_KEY, key)}"/></keyEncryptor></keyEncryptors></encryption>"""
        // Version 4.4, and the flag for Agile encryption.
        return byteArrayOf(4, 0, 4, 0, 0x40, 0, 0, 0) + xml.toByteArray(Charsets.UTF_8)
    }

    /** Says that EncryptedPackage is encrypted (2.1, 2.3.4.1-4): always the same, and Office writes it. */
    private fun dataSpaces(): Storage {
        val version = byteArrayOf(1, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0)
        val space = "StrongEncryptionDataSpace"
        val transform = "StrongEncryptionTransform"
        val entry = le32(1) + le32(0) + text("EncryptedPackage") + text(space)
        val id = text("{FF9A3F03-56EF-4613-BDD5-5A41C1D07246}")
        return Storage(
            "\u0006DataSpaces",
            listOf(
                Stream("Version", text("Microsoft.Container.DataSpaces") + version),
                Stream("DataSpaceMap", le32(8) + le32(1) + le32(4 + entry.size) + entry),
                Storage("DataSpaceInfo", listOf(Stream(space, le32(8) + le32(1) + text(transform)))),
                Storage(
                    "TransformInfo",
                    listOf(
                        Storage(
                            transform,
                            listOf(
                                Stream(
                                    "\u0006Primary",
                                    le32(8 + id.size) + le32(1) + id + text("Microsoft.Container.EncryptionTransform") + version +
                                        ByteArray(12) + le32(4),
                                ),
                            ),
                        ),
                    ),
                ),
            ),
        )
    }

    /** UNICODE-LP-P4: the length in bytes, then UTF-16 filled up to a multiple of four bytes. */
    private fun text(s: String): ByteArray {
        val b = s.toByteArray(Charsets.UTF_16LE)
        return ByteArrayOutputStream().apply {
            write(le32(b.size))
            write(b)
            write(ByteArray((4 - b.size % 4) % 4))
        }.toByteArray()
    }

    private fun aes(key: ByteArray, iv: ByteArray): Cipher =
        Cipher.getInstance("AES/CBC/NoPadding").apply { init(Cipher.ENCRYPT_MODE, SecretKeySpec(key, "AES"), IvParameterSpec(iv)) }

    private fun sha512() = MessageDigest.getInstance("SHA-512")

    private fun randomBytes(n: Int) = ByteArray(n).also { random.nextBytes(it) }
}
