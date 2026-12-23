package com.officeviewer.internal.crypto

import java.security.MessageDigest

/** What reading and writing Agile encryption (MS-OFFCRYPTO 2.3.4.10-15) share. */
internal object AgileSpec {
    /** The package is encrypted in pieces of this many bytes, each with its own IV. */
    const val SEGMENT = 4096

    val BLOCK_VERIFIER_INPUT = bytes(0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79)
    val BLOCK_VERIFIER_HASH = bytes(0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e)
    val BLOCK_KEY = bytes(0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6)
    val BLOCK_HMAC_KEY = bytes(0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6)
    val BLOCK_HMAC_VALUE = bytes(0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33)

    /** H0 = H(salt + password), then [spinCount] rounds of H(round + H). */
    fun passwordHash(md: MessageDigest, salt: ByteArray, password: String, spinCount: Int): ByteArray {
        md.update(salt)
        var h = md.digest(password.toByteArray(Charsets.UTF_16LE))
        for (i in 0 until spinCount) {
            md.update(le32(i))
            md.update(h)
            h = md.digest()
        }
        return h
    }

    /** The hash of [a] and [b] made [size] bytes long: a key or an IV. */
    fun derive(md: MessageDigest, a: ByteArray, b: ByteArray, size: Int): ByteArray {
        md.update(a)
        md.update(b)
        return fit(md.digest(), size)
    }

    /** Truncates [b] to [n] bytes, or pads it with 0x36 (2.3.4.11). */
    fun fit(b: ByteArray, n: Int): ByteArray =
        if (b.size >= n) b.copyOf(n) else b + ByteArray(n - b.size) { 0x36 }

    fun le32(v: Int) = byteArrayOf(v.toByte(), (v shr 8).toByte(), (v shr 16).toByte(), (v shr 24).toByte())

    private fun bytes(vararg v: Int) = ByteArray(v.size) { v[it].toByte() }
}
