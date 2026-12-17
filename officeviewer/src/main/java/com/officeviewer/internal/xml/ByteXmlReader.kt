package com.officeviewer.internal.xml

import java.io.InputStream
import java.io.UnsupportedEncodingException

/**
 * A fast, forward-only reader for the big, simple XML parts of a workbook: worksheet cells and
 * shared strings. It works on the UTF-8 bytes and allocates a String only for the text and
 * attribute values asked for, which makes it many times faster than XmlPullParser on Android.
 *
 * Names are matched by local name (any prefix is dropped). [attr] reads attributes without a
 * prefix and [prefixedAttr] those with one, such as r:id. Comments, processing instructions and
 * DOCTYPE are skipped; CDATA is returned as text. UTF-16 input throws
 * [UnsupportedEncodingException] so the caller can fall back to a full XML parser.
 */
internal class ByteXmlReader(
    private val input: InputStream,
    /** Called after each read from [input] with the number of bytes read so far. */
    private val onRead: ((Long) -> Unit)? = null,
) {
    private var buf = ByteArray(1 shl 16)
    private var pos = 0
    private var end = 0
    private var eof = false
    private var started = false

    /** Bytes read from the input so far. */
    var bytesRead = 0L
        private set

    /** The current event: [START], [END], [TEXT] or [EOF]. */
    var event = NONE
        private set

    // Regions of the current tag in [buf]; valid until the next call to [next].
    private var nameStart = 0
    private var nameEnd = 0
    private var attrStart = 0
    private var attrEnd = 0
    private var selfClosing = false

    private var text = ByteArray(256)
    private var textLen = 0
    private var textRaw = false

    /** Moves to the next event and returns it. */
    fun next(): Int {
        if (selfClosing) {
            selfClosing = false
            event = END
            return END
        }
        if (!started) start()
        while (true) {
            if (pos >= end && !fill()) {
                event = EOF
                return EOF
            }
            if (buf[pos] != LT) {
                readText()
                event = TEXT
                return TEXT
            }
            val gt = tagEnd()
            val b1 = buf[pos + 1]
            when {
                b1 == SLASH -> {
                    setName(pos + 2, gt)
                    pos = gt + 1
                    event = END
                    return END
                }
                b1 == BANG && startsWith(pos, CDATA) -> {
                    textLen = 0
                    appendText(pos + CDATA.size, gt - 2)
                    textRaw = true
                    pos = gt + 1
                    event = TEXT
                    return TEXT
                }
                b1 == BANG || b1 == QUESTION -> pos = gt + 1 // comment, DOCTYPE, processing instruction
                else -> {
                    val close = if (buf[gt - 1] == SLASH) gt - 1 else gt
                    setName(pos + 1, close)
                    attrStart = nameEnd
                    attrEnd = close
                    selfClosing = close != gt
                    pos = gt + 1
                    event = START
                    return START
                }
            }
        }
    }

    /**
     * The element whose start tag is current, read whole into a small tree with local names; the
     * reader is left on its end tag. For the few small elements a fast loop wants to look into.
     */
    fun element(): XElement {
        val stack = ArrayList<XElement>()
        val texts = ArrayList<StringBuilder?>()
        var root: XElement? = null
        while (true) {
            when (event) {
                START -> {
                    val e = XElement("", String(buf, nameStart, nameEnd - nameStart, Charsets.UTF_8))
                    setAttributes(e)
                    if (stack.isEmpty()) root = e else stack.last().children.add(e)
                    stack.add(e)
                    texts.add(null)
                }
                TEXT -> if (stack.isNotEmpty()) {
                    val i = texts.size - 1
                    (texts[i] ?: StringBuilder().also { texts[i] = it }).append(text())
                }
                END -> {
                    val e = stack.removeAt(stack.size - 1)
                    val sb = texts.removeAt(texts.size - 1)
                    if (e.children.isEmpty() && sb != null) e.text = sb.toString()
                    if (stack.isEmpty()) return root!!
                }
                EOF -> return root ?: XElement("", "empty")
            }
            next()
        }
    }

    /** Copies the current start tag's attributes to [e]: a prefixed one keeps its prefix as namespace. */
    private fun setAttributes(e: XElement) {
        val ns = ArrayList<String>()
        val names = ArrayList<String>()
        val values = ArrayList<String>()
        var i = attrStart
        val end = attrEnd
        while (i < end) {
            val c = buf[i]
            if (c == SPACE || c == TAB || c == LF || c == CR) {
                i++
                continue
            }
            val ns0 = i
            var local = i
            while (i < end && buf[i] != EQ && buf[i] != SPACE && buf[i] != TAB && buf[i] != LF && buf[i] != CR) {
                if (buf[i] == COLON) local = i + 1
                i++
            }
            val ne = i
            while (i < end && buf[i] != QUOT && buf[i] != APOS) i++
            if (i >= end) break
            val q = buf[i]
            val vs = i + 1
            var ve = vs
            while (ve < end && buf[ve] != q) ve++
            i = ve + 1
            val prefix = if (local > ns0) String(buf, ns0, local - 1 - ns0, Charsets.UTF_8) else ""
            if (prefix == "xmlns" || (prefix.isEmpty() && ne - ns0 == 5 && startsWith(ns0, XMLNS))) continue
            ns.add(prefix)
            names.add(String(buf, local, ne - local, Charsets.UTF_8))
            values.add(decode(buf, vs, ve - vs))
        }
        if (names.isNotEmpty()) e.setAttributes(ns.toTypedArray(), names.toTypedArray(), values.toTypedArray())
    }

    /** Whether the current tag's local name is [name] (see [name]). */
    fun isName(name: ByteArray): Boolean {
        if (nameEnd - nameStart != name.size) return false
        for (i in name.indices) if (buf[nameStart + i] != name[i]) return false
        return true
    }

    /** Value of the attribute [name] with no prefix on the current start tag. */
    fun attr(name: ByteArray): String? {
        val r = findAttr(name, prefixed = false)
        return if (r < 0) null else decode(buf, start(r), end(r) - start(r))
    }

    /** Value of the attribute with local name [name] and some prefix, such as r:id. */
    fun prefixedAttr(name: ByteArray): String? {
        val r = findAttr(name, prefixed = true)
        return if (r < 0) null else decode(buf, start(r), end(r) - start(r))
    }

    /**
     * Which of [values] the attribute [name] holds: its index, [MISSING] when there is no such
     * attribute, or [OTHER] for another value.
     */
    fun attrIndex(name: ByteArray, values: Array<ByteArray>): Int {
        val r = findAttr(name, prefixed = false)
        if (r < 0) return MISSING
        val s = start(r)
        val len = end(r) - s
        outer@ for (k in values.indices) {
            val v = values[k]
            if (v.size != len) continue
            for (i in 0 until len) if (buf[s + i] != v[i]) continue@outer
            return k
        }
        return OTHER
    }

    /** The attribute [name] read as a non-negative whole number, or -1 when missing or not one. */
    fun attrInt(name: ByteArray): Int {
        val r = findAttr(name, prefixed = false)
        if (r < 0) return -1
        val s = start(r)
        val e = end(r)
        if (s == e || e - s > 9) return -1
        var v = 0
        for (i in s until e) {
            val d = buf[i] - ZERO
            if (d !in 0..9) return -1
            v = v * 10 + d
        }
        return v
    }

    /**
     * The attribute [name] read as a cell reference such as "B12" ("$" allowed), packed as
     * row shl 32 or column, both from 0; -1 when missing or not a reference.
     */
    fun attrCellRef(name: ByteArray): Long {
        val r = findAttr(name, prefixed = false)
        if (r < 0) return -1
        val e = end(r)
        var i = start(r)
        if (i < e && buf[i] == DOLLAR) i++
        var col = 0
        val colStart = i
        while (i < e) {
            val c = buf[i].toInt() or 0x20 // lower case
            if (c !in 'a'.code..'z'.code) break
            col = col * 26 + (c - 'a'.code + 1)
            if (col > 1_000_000) return -1
            i++
        }
        if (i == colStart) return -1
        if (i < e && buf[i] == DOLLAR) i++
        var row = 0
        val rowStart = i
        while (i < e) {
            val d = buf[i] - ZERO
            if (d !in 0..9 || row > 100_000_000) return -1
            row = row * 10 + d
            i++
        }
        if (i == rowStart || row == 0) return -1
        return ((row - 1).toLong() shl 32) or (col - 1).toLong()
    }

    /** The current text, with entities decoded. */
    fun text(): String = if (textRaw) String(text, 0, textLen, Charsets.UTF_8) else decode(text, 0, textLen)

    // ---------------------------------------------------------------- reading

    private fun start() {
        started = true
        while (end < 4 && fill()) Unit
        if (end >= 2) {
            val b0 = buf[0].toInt() and 0xFF
            val b1 = buf[1].toInt() and 0xFF
            if ((b0 == 0xFE && b1 == 0xFF) || (b0 == 0xFF && b1 == 0xFE) || b0 == 0 || b1 == 0) {
                throw UnsupportedEncodingException("UTF-16 XML")
            }
        }
        if (end >= 3 && buf[0] == 0xEF.toByte() && buf[1] == 0xBB.toByte() && buf[2] == 0xBF.toByte()) pos = 3
    }

    /** Reads more input after the unread bytes; false at the end of the input. */
    private fun fill(): Boolean {
        if (eof) return false
        if (pos > 0) {
            System.arraycopy(buf, pos, buf, 0, end - pos)
            end -= pos
            pos = 0
        }
        if (end == buf.size) buf = buf.copyOf(buf.size * 2)
        val n = input.read(buf, end, buf.size - end)
        if (n < 0) {
            eof = true
            return false
        }
        end += n
        bytesRead += n
        onRead?.invoke(bytesRead)
        return true
    }

    /** Index of the '>' that ends the markup at [pos], reading more input as needed. */
    private fun tagEnd(): Int {
        var from = pos + 1
        while (true) {
            val gt = scanTagEnd(from)
            if (gt >= 0) return gt
            val consumed = pos
            from = maxOf(pos + 1, end - 2)
            if (!fill()) throw IllegalStateException("Unexpected end of XML")
            from -= consumed
        }
    }

    /** Finds the end of the markup at [pos] in bytes already read, or -1. */
    private fun scanTagEnd(from0: Int): Int {
        if (pos + 1 >= end) return -1
        val b1 = buf[pos + 1]
        if (b1 == BANG) {
            if (pos + 4 > end) return -1
            if (startsWith(pos, COMMENT)) return find(maxOf(from0, pos + 4), DASH, DASH, GT)
            if (pos + CDATA.size > end) return -1
            if (startsWith(pos, CDATA)) return find(maxOf(from0, pos + CDATA.size), RBRACKET, RBRACKET, GT)
        }
        if (b1 == QUESTION) return find(maxOf(from0, pos + 2), QUESTION, GT)
        // A start or end tag: the first '>' outside quoted attribute values.
        var quote: Byte = 0
        var i = pos + 1
        while (i < end) {
            val c = buf[i]
            if (quote != 0.toByte()) {
                if (c == quote) quote = 0
            } else if (c == QUOT || c == APOS) {
                quote = c
            } else if (c == GT) {
                return i
            }
            i++
        }
        return -1
    }

    /** Index of the last byte of the first match of [seq] at or after [from], or -1. */
    private fun find(from: Int, vararg seq: Byte): Int {
        var i = from
        while (i + seq.size <= end) {
            var ok = true
            for (k in seq.indices) {
                if (buf[i + k] != seq[k]) {
                    ok = false
                    break
                }
            }
            if (ok) return i + seq.size - 1
            i++
        }
        return -1
    }

    private fun startsWith(at: Int, seq: ByteArray): Boolean {
        if (at + seq.size > end) return false
        for (k in seq.indices) if (buf[at + k] != seq[k]) return false
        return true
    }

    /** Sets the name region from [from] up to whitespace, '/' or [limit], dropping a prefix. */
    private fun setName(from: Int, limit: Int) {
        var i = from
        var start = from
        while (i < limit) {
            val c = buf[i]
            if (c == SPACE || c == TAB || c == LF || c == CR || c == SLASH || c == GT) break
            if (c == COLON) start = i + 1
            i++
        }
        nameStart = start
        nameEnd = i
    }

    private fun readText() {
        textLen = 0
        textRaw = false
        while (true) {
            var i = pos
            while (i < end && buf[i] != LT) i++
            appendText(pos, i)
            pos = i
            if (i < end || !fill()) return
        }
    }

    private fun appendText(from: Int, to: Int) {
        val n = to - from
        if (n <= 0) return
        if (textLen + n > text.size) text = text.copyOf(maxOf(text.size * 2, textLen + n))
        System.arraycopy(buf, from, text, textLen, n)
        textLen += n
    }

    private fun start(region: Long) = (region ushr 32).toInt()
    private fun end(region: Long) = region.toInt()

    /** Start shl 32 or end of the value of an attribute on the current start tag; -1 when missing. */
    private fun findAttr(name: ByteArray, prefixed: Boolean): Long {
        if (event != START) return -1
        var i = attrStart
        val e = attrEnd
        while (i < e) {
            val c = buf[i]
            if (c == SPACE || c == TAB || c == LF || c == CR) {
                i++
                continue
            }
            // The attribute's name, then its quoted value.
            val ns = i
            var local = i
            while (i < e && buf[i] != EQ && buf[i] != SPACE && buf[i] != TAB && buf[i] != LF && buf[i] != CR) {
                if (buf[i] == COLON) local = i + 1
                i++
            }
            val ne = i
            while (i < e && buf[i] != QUOT && buf[i] != APOS) i++
            if (i >= e) return -1
            val q = buf[i]
            val vs = i + 1
            var ve = vs
            while (ve < e && buf[ve] != q) ve++
            i = ve + 1
            val hasPrefix = local != ns
            if (hasPrefix != prefixed || ne - local != name.size) continue
            if (hasPrefix && local - ns == XMLNS.size + 1 && startsWith(ns, XMLNS)) continue
            var match = true
            for (k in name.indices) {
                if (buf[local + k] != name[k]) {
                    match = false
                    break
                }
            }
            if (match) return (vs.toLong() shl 32) or ve.toLong()
        }
        return -1
    }

    companion object {
        const val NONE = 0
        const val START = 1
        const val END = 2
        const val TEXT = 3
        const val EOF = 4

        /** [attrIndex]: no such attribute. */
        const val MISSING = -1

        /** [attrIndex]: a value not in the list. */
        const val OTHER = -2

        /** A name to match with [isName] and the attribute functions. */
        fun name(s: String): ByteArray = s.toByteArray(Charsets.UTF_8)

        private const val LT = '<'.code.toByte()
        private const val GT = '>'.code.toByte()
        private const val SLASH = '/'.code.toByte()
        private const val BANG = '!'.code.toByte()
        private const val QUESTION = '?'.code.toByte()
        private const val QUOT = '"'.code.toByte()
        private const val APOS = '\''.code.toByte()
        private const val EQ = '='.code.toByte()
        private const val COLON = ':'.code.toByte()
        private const val SPACE = ' '.code.toByte()
        private const val TAB = '\t'.code.toByte()
        private const val LF = '\n'.code.toByte()
        private const val CR = '\r'.code.toByte()
        private const val DASH = '-'.code.toByte()
        private const val RBRACKET = ']'.code.toByte()
        private const val DOLLAR = '$'.code.toByte()
        private const val AMP = '&'.code.toByte()
        private const val ZERO: Byte = '0'.code.toByte()
        private val COMMENT = name("<!--")
        private val CDATA = name("<![CDATA[")
        private val XMLNS = name("xmlns")

        /** Decodes UTF-8 bytes and the XML entities in them. */
        fun decode(b: ByteArray, off: Int, len: Int): String {
            var amp = false
            for (i in off until off + len) {
                if (b[i] == AMP) {
                    amp = true
                    break
                }
            }
            val s = String(b, off, len, Charsets.UTF_8)
            return if (amp) unescape(s) else s
        }

        private fun unescape(s: String): String {
            val sb = StringBuilder(s.length)
            var i = 0
            while (i < s.length) {
                val c = s[i]
                val semi = if (c == '&') s.indexOf(';', i) else -1
                if (semi < 0 || semi - i > 10) {
                    sb.append(c)
                    i++
                    continue
                }
                val ent = s.substring(i + 1, semi)
                val rep: String? = when {
                    ent == "lt" -> "<"
                    ent == "gt" -> ">"
                    ent == "amp" -> "&"
                    ent == "quot" -> "\""
                    ent == "apos" -> "'"
                    ent.startsWith("#x") || ent.startsWith("#X") -> ent.substring(2).toIntOrNull(16)?.let { codePoint(it) }
                    ent.startsWith("#") -> ent.substring(1).toIntOrNull()?.let { codePoint(it) }
                    else -> null
                }
                if (rep == null) {
                    sb.append(c)
                    i++
                } else {
                    sb.append(rep)
                    i = semi + 1
                }
            }
            return sb.toString()
        }

        private fun codePoint(cp: Int): String? =
            if (cp in 0..0x10FFFF) String(Character.toChars(cp)) else null
    }
}
