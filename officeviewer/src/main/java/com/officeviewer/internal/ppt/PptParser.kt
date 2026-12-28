package com.officeviewer.internal.ppt

import com.officeviewer.OfficeReadException
import com.officeviewer.internal.ColorResolver
import com.officeviewer.internal.Colors
import com.officeviewer.internal.Theme
import com.officeviewer.internal.chart.ChartParts
import com.officeviewer.internal.chart.EmbeddedChart
import com.officeviewer.internal.crypto.LegacyCipher
import com.officeviewer.internal.diagram.OfficeArt
import com.officeviewer.internal.diagram.SavedDiagram
import com.officeviewer.internal.doc.Blip
import com.officeviewer.internal.docx.DocxParser
import com.officeviewer.internal.ole.CompoundFile
import com.officeviewer.internal.ole.LE
import com.officeviewer.internal.xml.Xml
import com.officeviewer.model.Bullet
import com.officeviewer.model.ChartElement
import com.officeviewer.model.Fill
import com.officeviewer.model.Geometry
import com.officeviewer.model.HAlign
import com.officeviewer.model.ImageData
import com.officeviewer.model.LineStyle
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.PictureElement
import com.officeviewer.model.Presentation
import com.officeviewer.model.ShapeElement
import com.officeviewer.model.Slide
import com.officeviewer.model.SlideDiagram
import com.officeviewer.model.SlideElement
import com.officeviewer.model.Spacing
import com.officeviewer.model.TextBody
import com.officeviewer.model.TextParagraph
import com.officeviewer.model.TextRun
import com.officeviewer.model.Transform
import com.officeviewer.model.VAlign
import java.io.ByteArrayOutputStream
import java.util.zip.DataFormatException
import java.util.zip.Inflater

/** Parses PowerPoint 97-2003 (MS-PPT) presentations. Of embedded objects only charts are read, with SmartArt saved as a picture; animations are not. */
internal class PptParser(
    private val cf: CompoundFile,
    private val password: String? = null,
    /** Whether a converted copy is being made: charts then keep what it needs of them. */
    private val copying: Boolean = false,
) {
    private val doc: ByteArray = cf.stream("PowerPoint Document")
        ?: throw OfficeReadException("Missing PowerPoint Document stream")
    private val pictures: ByteArray? = cf.stream("Pictures")

    /** A record header; [body] is the offset of its data in [doc]. */
    private class R(val type: Int, val inst: Int, val ver: Int, val body: Int, val len: Int) {
        val end: Int get() = body + len
    }

    private fun rec(p: Int): R? {
        if (p < 0 || p + 8 > doc.size) return null
        val vi = LE.u16(doc, p)
        val len = LE.i32(doc, p + 4)
        if (len < 0) return null
        return R(LE.u16(doc, p + 2), vi ushr 4, vi and 0xF, p + 8, len.coerceAtMost(doc.size - p - 8))
    }

    private fun children(r: R): List<R> {
        val out = ArrayList<R>()
        var p = r.body
        while (p + 8 <= r.end) {
            val c = rec(p) ?: break
            out.add(c)
            p = c.end
        }
        return out
    }

    private fun child(r: R?, type: Int): R? = r?.let { children(it).firstOrNull { c -> c.type == type } }

    // ---------------------------------------------------------------- text style exceptions

    private data class Pf(
        val bullet: Boolean? = null,
        val bulletChar: Int? = null,
        val bulletFont: Int? = null,
        val bulletSize: Int? = null,
        val bulletColor: Int? = null,
        val align: Int? = null,
        val lineSpacing: Int? = null,
        val spaceBefore: Int? = null,
        val spaceAfter: Int? = null,
        val leftMargin: Int? = null,
        val indent: Int? = null,
    ) {
        fun over(o: Pf) = Pf(
            o.bullet ?: bullet, o.bulletChar ?: bulletChar, o.bulletFont ?: bulletFont,
            o.bulletSize ?: bulletSize, o.bulletColor ?: bulletColor, o.align ?: align,
            o.lineSpacing ?: lineSpacing, o.spaceBefore ?: spaceBefore, o.spaceAfter ?: spaceAfter,
            o.leftMargin ?: leftMargin, o.indent ?: indent,
        )
    }

    private data class Cf(
        val bold: Boolean? = null,
        val italic: Boolean? = null,
        val underline: Boolean? = null,
        val font: Int? = null,
        val size: Int? = null,
        val color: Int? = null,
        val position: Int? = null,
    ) {
        fun over(o: Cf) = Cf(
            o.bold ?: bold, o.italic ?: italic, o.underline ?: underline, o.font ?: font,
            o.size ?: size, o.color ?: color, o.position ?: position,
        )
    }

    private fun parsePf(p0: Int): Pair<Pf, Int> {
        var p = p0
        val m = LE.i32(doc, p)
        p += 4
        fun has(bit: Int) = m and bit != 0
        fun u16(): Int = LE.u16(doc, p).also { p += 2 }
        fun i16(): Int = LE.i16(doc, p).also { p += 2 }
        var bullet: Boolean? = null
        if (m and 0xF != 0) {
            val f = u16()
            if (has(0x1)) bullet = f and 1 != 0
        }
        val bulletChar = if (has(0x80)) u16() else null
        val bulletFont = if (has(0x10)) u16() else null
        val bulletSize = if (has(0x40)) i16() else null
        val bulletColor = if (has(0x20)) LE.i32(doc, p).also { p += 4 } else null
        val align = if (has(0x800)) u16() else null
        val lineSpacing = if (has(0x1000)) i16() else null
        val spaceBefore = if (has(0x2000)) i16() else null
        val spaceAfter = if (has(0x4000)) i16() else null
        val leftMargin = if (has(0x100)) u16() else null
        val indent = if (has(0x400)) u16() else null
        if (has(0x8000)) p += 2
        if (has(0x100000)) {
            val n = LE.u16(doc, p)
            p += 2 + n * 4
        }
        if (has(0x10000)) p += 2
        if (m and 0xE0000 != 0) p += 2
        if (has(0x200000)) p += 2
        return Pf(bullet, bulletChar, bulletFont, bulletSize, bulletColor, align, lineSpacing, spaceBefore, spaceAfter, leftMargin, indent) to p
    }

    private fun parseCf(p0: Int): Pair<Cf, Int> {
        var p = p0
        val m = LE.i32(doc, p)
        p += 4
        fun has(bit: Int) = m and bit != 0
        var bold: Boolean? = null
        var italic: Boolean? = null
        var underline: Boolean? = null
        if (m and 0xFFFF != 0) {
            val s = LE.u16(doc, p)
            p += 2
            if (has(0x1)) bold = s and 0x1 != 0
            if (has(0x2)) italic = s and 0x2 != 0
            if (has(0x4)) underline = s and 0x4 != 0
        }
        val font = if (has(0x10000)) LE.u16(doc, p).also { p += 2 } else null
        if (has(0x200000)) p += 2
        if (has(0x400000)) p += 2
        if (has(0x800000)) p += 2
        val size = if (has(0x20000)) LE.u16(doc, p).also { p += 2 } else null
        val color = if (has(0x40000)) LE.i32(doc, p).also { p += 4 } else null
        val position = if (has(0x80000)) LE.i16(doc, p).also { p += 2 } else null
        if (has(0x100000)) p += 4
        if (has(0x1000000)) p += 2
        if (has(0x2000000)) p += 2
        if (has(0x4000000)) p += 4
        return Cf(bold, italic, underline, font, size, color, position) to p
    }

    // ---------------------------------------------------------------- document state

    private val persist = HashMap<Int, Int>()
    private val fonts = ArrayList<String>()
    private val blipRecords = ArrayList<Int>()
    private val blipCache = HashMap<Int, ImageData?>()
    private var defaults: Map<Int, Int> = emptyMap()
    private val masterRecBySlideId = HashMap<Int, Int>()
    private val masters = HashMap<Int, Master>()

    private class TextGroup(val type: Int, val text: String, val style: R?, val slideNumbers: Set<Int>)

    private class SlideRef(val offset: Int, val texts: List<TextGroup>)

    private inner class Master(val r: R, val parent: Master?) {
        val atom: R? = child(r, 0x03EF)
        val flags: Int = atom?.let { LE.u16(doc, it.body + 20) } ?: 0
        val scheme: IntArray = schemeOf(r) ?: parent?.scheme ?: DEFAULT_SCHEME
        val styles: Map<Int, List<Pair<Pf, Cf>>> = readMasterStyles(r)

        /** The theme and color map PowerPoint 2007 and later keep here for themselves. */
        val savedTheme: Pair<Theme, Map<String, String>>? by lazy {
            child(r, 0x040E)?.let { SavedDiagram.theme(doc.copyOfRange(it.body, it.end)) }?.let { theme ->
                val names = child(r, 0x040F)?.let { runCatching { Xml.parse(doc.copyOfRange(it.body, it.end).inputStream()) }.getOrNull() }
                theme to ColorResolver.parseClrMap(names)
            }
        }

        fun style(textType: Int, level: Int): Pair<Pf, Cf> {
            if (styles.isEmpty()) return parent?.style(textType, level) ?: (Pf() to Cf())
            val base = when (textType) {
                0, 6 -> 0
                1, 5, 7, 8 -> 1
                2 -> 2
                else -> 4
            }
            var pf = Pf()
            var cf = Cf()
            fun apply(type: Int) {
                val levels = styles[type] ?: return
                levels.firstOrNull()?.let {
                    pf = pf.over(it.first)
                    cf = cf.over(it.second)
                }
                if (level > 0) levels.getOrNull(level.coerceAtMost(levels.size - 1))?.let {
                    pf = pf.over(it.first)
                    cf = cf.over(it.second)
                }
            }
            apply(base)
            if (textType != base) apply(textType)
            return pf to cf
        }
    }

    private fun readMasterStyles(r: R): Map<Int, List<Pair<Pf, Cf>>> {
        val out = HashMap<Int, List<Pair<Pf, Cf>>>()
        for (c in children(r)) {
            if (c.type != 0x0FA3) continue
            try {
                val n = LE.u16(doc, c.body).coerceAtMost(5)
                var p = c.body + 2
                val levels = ArrayList<Pair<Pf, Cf>>()
                repeat(n) {
                    if (c.inst >= 5) p += 2
                    val (pf, p1) = parsePf(p)
                    val (cf, p2) = parseCf(p1)
                    p = p2
                    if (p <= c.end) levels.add(pf to cf)
                }
                out[c.inst] = levels
            } catch (_: Exception) {
                // Malformed style atom: fall back to defaults for this text type.
            }
        }
        return out
    }

    private fun schemeOf(r: R): IntArray? {
        val kids = children(r)
        val atom = kids.firstOrNull { it.type == 0x07F0 && it.inst == 1 }
            ?: kids.firstOrNull { it.type == 0x07F0 } ?: return null
        return IntArray(8) { i ->
            val o = atom.body + i * 4
            Colors.rgb(LE.u8(doc, o), LE.u8(doc, o + 1), LE.u8(doc, o + 2))
        }
    }

    fun parse(): Presentation = document.let { if (it != null) buildFromDocument(it) else buildFromScan() }

    /** The compound file with the macros of the presentation; null when it has none. */
    fun macros(): ByteArray? {
        val atom = child(child(child(document ?: return null, 0x07D0), 0x03FF), 0x0400) ?: return null
        val hasMacros = LE.i32(doc, atom.body + 4) != 0
        return if (hasMacros) persist[LE.i32(doc, atom.body)]?.let { rec(it) }?.takeIf { it.type == 0x1011 }?.let { objectFile(it) } else null
    }

    /** The record of the document, with what else there is made readable; null when its place is not known. */
    private val document: R? by lazy {
        val cu = cf.stream("Current User")
        if (cu != null && cu.size >= 20 && LE.i32(cu, 12) == 0xF3D1C4DF.toInt()) {
            decryptPresentation(cu)
        } else if (cf.has("EncryptedSummary")) {
            throw OfficeReadException("Legacy binary encryption is not supported", reason = OfficeReadException.Reason.ENCRYPTION_UNSUPPORTED)
        }

        try {
            readPersist(cu)
        } catch (e: Exception) {
            null
        }
    }

    /**
     * Decrypts a password-protected PPT (MS-OFFCRYPTO 2.3.5.4): UserEditAtom and PersistDirectoryAtom
     * stay in plaintext; each persist object is encrypted with block = persistId, and each BLIP record
     * in the Pictures stream resets RC4 with block = 0.
     */
    private fun decryptPresentation(cu: ByteArray) {
        var off = LE.i32(cu, 16)
        var encRef = -1
        val objects = HashMap<Int, Int>()
        val seen = HashSet<Int>()
        while (off >= 0 && seen.add(off)) {
            val ue = rec(off) ?: break
            if (ue.type != 0x0FF5 || ue.len < 28) break
            if (encRef < 0 && ue.len >= 32) encRef = LE.i32(doc, ue.body + 28)
            val pdOff = LE.i32(doc, ue.body + 12)
            val pd = rec(pdOff)
            if (pd != null && pd.type == 0x1772) {
                var p = pd.body
                while (p + 4 <= pd.end) {
                    val h = LE.i32(doc, p)
                    p += 4
                    val id = h and 0xFFFFF
                    val count = (h ushr 20) and 0xFFF
                    for (k in 0 until count) {
                        if (p + 4 > pd.end) break
                        objects.putIfAbsent(id + k, LE.i32(doc, p))
                        p += 4
                    }
                }
            }
            val prev = LE.i32(doc, ue.body + 8)
            if (prev == 0) break
            off = prev
        }
        val cryptOff = objects[encRef]
            ?: throw OfficeReadException("Missing CryptSession10Container", reason = OfficeReadException.Reason.DAMAGED)
        val cryptRec = rec(cryptOff)?.takeIf { it.type == 0x2F14 }
            ?: throw OfficeReadException("Invalid CryptSession10Container", reason = OfficeReadException.Reason.DAMAGED)
        val cipher = LegacyCipher.open(doc, cryptRec.body, cryptRec.len, password)

        for ((pid, objOff) in objects) {
            if (pid == encRef || objOff < 0 || objOff + 8 > doc.size) continue
            val hdr = doc.copyOfRange(objOff, objOff + 8)
            cipher.decryptRange(hdr, 0, 8, block = pid)
            val len = LE.i32(hdr, 4)
            if (len < 0 || objOff + 8 + len > doc.size) continue
            cipher.decryptRange(doc, objOff, 8 + len, block = pid)
        }
        val pics = pictures ?: return
        var p = 0
        while (p + 8 <= pics.size) {
            cipher.decryptRange(pics, p, 8, block = 0)
            val inst = LE.u16(pics, p) ushr 4
            val type = LE.u16(pics, p + 2)
            val len = LE.i32(pics, p + 4)
            if (len < 0 || p + 8 + len > pics.size) break
            val end = p + 8 + len
            var q = p + 8
            // MS-PPT Pictures stream resets RC4(block=0) per BLIP field: header, each 16B UID, metafile header/tag, payload.
            val uids = if (inst in TWO_UID_INSTS) 2 else 1
            repeat(uids) {
                if (q + 16 <= end) {
                    cipher.decryptRange(pics, q, 16, block = 0)
                    q += 16
                }
            }
            val meta = if (type in 0xF01A..0xF01C) 34 else 1
            if (q + meta <= end) {
                cipher.decryptRange(pics, q, meta, block = 0)
                q += meta
            }
            if (q < end) cipher.decryptRange(pics, q, end - q, block = 0)
            p = end
        }
    }

    /** Follows the user-edit chain to build the persist-object directory; returns the Document record. */
    private fun readPersist(cu: ByteArray?): R? {
        if (cu == null || cu.size < 20) return null
        var off = LE.i32(cu, 16)
        var docRef = -1
        val seen = HashSet<Int>()
        while (off > 0 && seen.add(off)) {
            val ue = rec(off) ?: break
            if (ue.type != 0x0FF5) break
            if (docRef < 0) docRef = LE.i32(doc, ue.body + 16)
            val dir = rec(LE.i32(doc, ue.body + 12))
            if (dir != null && dir.type == 0x1772) {
                var p = dir.body
                while (p + 4 <= dir.end) {
                    val h = LE.i32(doc, p)
                    val start = h and 0xFFFFF
                    val count = h ushr 20
                    p += 4
                    for (i in 0 until count) {
                        if (p + 4 > dir.end) break
                        persist.putIfAbsent(start + i, LE.i32(doc, p))
                        p += 4
                    }
                }
            }
            off = LE.i32(doc, ue.body + 8)
        }
        val d = persist[docRef]?.let { rec(it) } ?: return null
        return if (d.type == 0x03E8) d else null
    }

    /** An object embedded in the presentation: the offset of its storage in [doc], and the name of its kind. */
    private class Embedded(val offset: Int?, val name: String)

    private val embedded = HashMap<Int, Embedded>()
    private val embeddedCharts = HashMap<Int, EmbeddedChart?>()

    private fun readEmbedded(d: R) {
        for (c in child(d, 0x0409)?.let { children(it) }.orEmpty()) {
            if (c.type != 0x0FCC) continue
            val atom = child(c, 0x0FC3) ?: continue
            // An object shown as an icon has only the icon to show.
            if (LE.i32(doc, atom.body) == 4) continue
            val name = children(c).firstOrNull { it.type == 0x0FBA && it.inst == 2 }?.let { LE.utf16(doc, it.body, it.len / 2) }
            val kind = when (LE.i32(doc, atom.body + 12)) {
                4 -> "MSGraph.Chart"
                14 -> "Excel.Chart"
                else -> ""
            }
            embedded[LE.i32(doc, atom.body + 8)] = Embedded(persist[LE.i32(doc, atom.body + 16)], name ?: kind)
        }
    }

    /** The chart that is the object shape [sp] shows; null for any other object. */
    private fun embeddedChart(sp: R): EmbeddedChart? {
        val id = child(child(sp, 0xF011), 0x0BC1)?.let { LE.i32(doc, it.body) } ?: return null
        val e = embedded[id] ?: return null
        return embeddedCharts.getOrPut(id) {
            val file = e.offset?.let { rec(it) }?.takeIf { it.type == 0x1011 }?.let { objectFile(it) }
            val storage = try {
                file?.let { CompoundFile(it).root }
            } catch (_: Exception) {
                null
            }
            EmbeddedChart.of(storage, e.name)
        }
    }

    /** The compound file of an object; what there is of it when it is cut short, null when too large to read. */
    private fun objectFile(r: R): ByteArray? {
        if (r.inst != 1) return doc.copyOfRange(r.body, r.end)
        val inflater = Inflater()
        try {
            inflater.setInput(doc, (r.body + 4).coerceAtMost(r.end), (r.len - 4).coerceAtLeast(0))
            val out = ByteArrayOutputStream()
            val buffer = ByteArray(16384)
            while (true) {
                val n = inflater.inflate(buffer)
                if (n <= 0) break
                out.write(buffer, 0, n)
                if (out.size() > MAX_OBJECT_BYTES) return null
            }
            return out.toByteArray()
        } catch (_: DataFormatException) {
            return null
        } finally {
            inflater.end()
        }
    }

    private fun readDocumentInfo(d: R): Pair<Float, Float> {
        readEmbedded(d)
        val atom = child(d, 0x03E9)
        val w = atom?.let { LE.i32(doc, it.body) } ?: 5760
        val h = atom?.let { LE.i32(doc, it.body + 4) } ?: 4320
        child(child(d, 0x03F2), 0x07D5)?.let { fc ->
            for (c in children(fc)) if (c.type == 0x0FB7) fonts.add(LE.utf16z(doc, c.body, 32))
        }
        child(d, 0x040B)?.let { dg ->
            val dgg = child(dg, 0xF000)
            child(dgg, 0xF00B)?.let { defaults = props(it) }
            child(dgg, 0xF001)?.let { bs -> children(bs).forEach { blipRecords.add(it.body - 8) } }
        }
        return w * EMU_PER_MASTER to h * EMU_PER_MASTER
    }

    /** Entries of a SlideListWithText: (persistIdRef, slideId, text groups). */
    private fun slideList(d: R, inst: Int): List<Triple<Int, Int, List<TextGroup>>> {
        val slwt = children(d).firstOrNull { it.type == 0x0FF0 && it.inst == inst } ?: return emptyList()
        val out = ArrayList<Triple<Int, Int, List<TextGroup>>>()
        var persistId = -1
        var slideId = 0
        var groupRecs = ArrayList<R>()
        var texts = ArrayList<TextGroup>()
        fun endGroup() {
            if (groupRecs.isNotEmpty()) textGroup(groupRecs)?.let { texts.add(it) }
            groupRecs = ArrayList()
        }
        fun endSlide() {
            endGroup()
            if (persistId >= 0) out.add(Triple(persistId, slideId, texts))
            texts = ArrayList()
        }
        for (c in children(slwt)) {
            when (c.type) {
                0x03F3 -> {
                    endSlide()
                    persistId = LE.i32(doc, c.body)
                    slideId = LE.i32(doc, c.body + 12)
                }
                0x0F9F -> {
                    endGroup()
                    groupRecs.add(c)
                }
                else -> if (groupRecs.isNotEmpty()) groupRecs.add(c)
            }
        }
        endSlide()
        return out
    }

    private fun textGroup(recs: List<R>): TextGroup? {
        var type = 4
        var text: String? = null
        var style: R? = null
        val nums = HashSet<Int>()
        for (c in recs) when (c.type) {
            0x0F9F -> type = LE.i32(doc, c.body)
            0x0FA0 -> text = LE.utf16(doc, c.body, c.len / 2)
            0x0FA8 -> text = String(CharArray(c.len) { (doc[c.body + it].toInt() and 0xFF).toChar() })
            0x0FA1 -> style = c
            0x0FD8 -> nums.add(LE.i32(doc, c.body))
        }
        return TextGroup(type, text ?: return null, style, nums)
    }

    private fun master(offset: Int, depth: Int = 0): Master? {
        masters[offset]?.let { return it }
        val r = rec(offset) ?: return null
        // A title master is a slide container whose own master is the main master.
        val parent = if (r.type == 0x03EE && depth < 2) {
            child(r, 0x03EF)?.let { a -> masterRecBySlideId[LE.i32(doc, a.body + 12)]?.let { master(it, depth + 1) } }
        } else {
            null
        }
        val m = Master(r, parent)
        masters[offset] = m
        return m
    }

    private fun buildFromDocument(d: R): Presentation {
        val (w, h) = readDocumentInfo(d)
        for ((pid, slideId, _) in slideList(d, 1)) persist[pid]?.let { masterRecBySlideId[slideId] = it }
        for ((pid, notesId, texts) in slideList(d, 2)) persist[pid]?.let { notesById[notesId] = it to texts }
        val refs = slideList(d, 0).mapNotNull { (pid, _, texts) -> persist[pid]?.let { SlideRef(it, texts) } }
        val slides = ArrayList<Slide>()
        for (ref in refs) {
            val r = rec(ref.offset) ?: continue
            if (r.type != 0x03EE) continue
            slides.add(buildSlide(r, ref.texts, slides.size + 1))
        }
        return Presentation(OfficeFormat.PPT, w, h, slides)
    }

    /** Used when the edit chain is damaged: walks the top-level records in stream order. */
    private fun buildFromScan(): Presentation {
        var p = 0
        var d: R? = null
        val slideRecs = ArrayList<R>()
        var firstMaster: Int? = null
        while (p + 8 <= doc.size) {
            val r = rec(p) ?: break
            when (r.type) {
                0x03E8 -> d = r
                0x03EE -> slideRecs.add(r)
                0x03F8 -> if (firstMaster == null) firstMaster = p
            }
            p = r.end
        }
        val size = d?.let { readDocumentInfo(it) } ?: (5760 * EMU_PER_MASTER to 4320 * EMU_PER_MASTER)
        val texts = d?.let { slideList(it, 0).map { e -> e.third } } ?: emptyList()
        val slides = slideRecs.mapIndexed { i, r -> buildSlide(r, texts.getOrElse(i) { emptyList() }, i + 1, firstMaster) }
        if (slides.isEmpty()) throw OfficeReadException("No slides found")
        return Presentation(OfficeFormat.PPT, size.first, size.second, slides)
    }

    private class Ctx(val scheme: IntArray, val master: Any?, val texts: List<TextGroup>, val slideNumber: Int)

    private fun Ctx.masterStyle(type: Int, level: Int): Pair<Pf, Cf> =
        (master as? Master)?.style(type, level) ?: (Pf() to Cf())

    /** Notes pages by their id: the NotesContainer's offset and the text groups listed for it. */
    private val notesById = HashMap<Int, Pair<Int, List<TextGroup>>>()

    /** Records of [type] anywhere inside container [r]. */
    private fun descendants(r: R, type: Int, out: MutableList<R> = ArrayList(), depth: Int = 0): List<R> {
        if (r.ver != 0xF || depth > 32) return out
        for (c in children(r)) {
            if (c.type == type) out.add(c) else descendants(c, type, out, depth + 1)
        }
        return out
    }

    /** The notes text (text type 2) of the notes page [notesId], if it holds any. */
    private fun notes(notesId: Int, number: Int): TextBody? {
        val (offset, texts) = notesById[notesId] ?: return null
        val r = rec(offset)?.takeIf { it.type == 0x03F0 } ?: return null
        val ctx = Ctx(DEFAULT_SCHEME, null, texts, number)
        val groups = descendants(r, 0xF00D).mapNotNull { tb ->
            val recs = children(tb)
            val ref = recs.firstOrNull { it.type == 0x0F9E }
            if (ref != null) texts.getOrNull(LE.i32(doc, ref.body)) else textGroup(recs)
        }
        val paras = groups.filter { it.type == 2 }.flatMap { paragraphs(it, ctx) }
        return if (paras.any { p -> p.runs.any { it.text.isNotBlank() } }) TextBody(paras) else null
    }

    private fun buildSlide(r: R, texts: List<TextGroup>, number: Int, fallbackMaster: Int? = null): Slide {
        val atom = child(r, 0x03EF)
        val flags = atom?.let { LE.u16(doc, it.body + 20) } ?: 0x7
        val master = atom?.let { masterRecBySlideId[LE.i32(doc, it.body + 12)] }?.let { master(it) }
            ?: fallbackMaster?.let { master(it) }
        val scheme = (if (flags and 0x2 != 0) null else schemeOf(r)) ?: master?.scheme ?: DEFAULT_SCHEME
        val ctx = Ctx(scheme, master, texts, number)

        val bg = if (flags and 0x4 != 0 && master != null) {
            var m: Master? = master
            var found: Fill? = null
            while (m != null && found == null) {
                found = background(m.r, scheme)
                m = if (m.flags and 0x4 != 0) m.parent else null
            }
            found
        } else {
            background(r, scheme)
        }

        val elements = ArrayList<SlideElement>()
        if (flags and 0x1 != 0 && master != null) {
            val chain = ArrayList<Master>()
            var m: Master? = master
            while (m != null) {
                chain.add(0, m)
                m = if (m.flags and 0x1 != 0) m.parent else null
            }
            for (mm in chain) drawing(mm.r, Ctx(scheme, mm, emptyList(), number), elements, skipPlaceholders = true)
        }
        drawing(r, ctx, elements, skipPlaceholders = false)
        val smartArt = diagrams.toList()
        diagrams.clear()
        val notesId = atom?.let { LE.i32(doc, it.body + 16) } ?: 0
        return Slide(bg ?: Fill.Solid(scheme[0]), elements, if (notesId != 0) notes(notesId, number) else null).also { it.diagrams = smartArt }
    }

    // ---------------------------------------------------------------- drawing

    private fun props(fopt: R): Map<Int, Int> {
        val out = HashMap<Int, Int>()
        for (i in 0 until fopt.inst) {
            val o = fopt.body + i * 6
            if (o + 6 > fopt.end) break
            out[LE.u16(doc, o) and 0x3FFF] = LE.i32(doc, o + 2)
        }
        return out
    }

    private fun dgContainer(r: R): R? = child(child(r, 0x040C), 0xF002)

    private fun background(r: R, scheme: IntArray): Fill? {
        val dg = dgContainer(r) ?: return null
        val sp = children(dg).firstOrNull { it.type == 0xF004 } ?: return null
        val own = child(sp, 0xF00B)?.let { props(it) } ?: return null
        return fill(own, defaults + own, scheme, true)
    }

    private fun drawing(r: R, ctx: Ctx, out: MutableList<SlideElement>, skipPlaceholders: Boolean) {
        val dg = dgContainer(r) ?: return
        val spgr = child(dg, 0xF003) ?: return
        group(spgr, { rc -> FloatArray(4) { rc[it] * EMU_PER_MASTER } }, ctx, out, skipPlaceholders, 0)
    }

    private fun group(
        spgr: R,
        map: (FloatArray) -> FloatArray,
        ctx: Ctx,
        out: MutableList<SlideElement>,
        skip: Boolean,
        depth: Int,
    ) {
        if (depth > 16) return
        children(spgr).forEachIndexed { i, c ->
            if (i == 0) return@forEachIndexed // the group's own shape
            when (c.type) {
                0xF004 -> shape(c, map, ctx, out, skip)
                0xF003 -> {
                    val head = children(c).firstOrNull { it.type == 0xF004 } ?: return@forEachIndexed
                    val own = child(head, 0xF00B)?.let { props(it) } ?: emptyMap()
                    if (isHidden(own)) return@forEachIndexed
                    val anchor = anchor(head) ?: return@forEachIndexed
                    val target = map(anchor)
                    val fspgr = child(head, 0xF009)
                    val space = if (fspgr != null) {
                        floatArrayOf(
                            LE.i32(doc, fspgr.body).toFloat(), LE.i32(doc, fspgr.body + 4).toFloat(),
                            LE.i32(doc, fspgr.body + 8).toFloat(), LE.i32(doc, fspgr.body + 12).toFloat(),
                        )
                    } else {
                        anchor
                    }
                    val sw = (space[2] - space[0]).takeIf { it != 0f } ?: 1f
                    val sh = (space[3] - space[1]).takeIf { it != 0f } ?: 1f
                    val kx = (target[2] - target[0]) / sw
                    val ky = (target[3] - target[1]) / sh
                    val childMap = { rc: FloatArray ->
                        floatArrayOf(
                            target[0] + (rc[0] - space[0]) * kx, target[1] + (rc[1] - space[1]) * ky,
                            target[0] + (rc[2] - space[0]) * kx, target[1] + (rc[3] - space[1]) * ky,
                        )
                    }
                    group(c, childMap, ctx, out, skip, depth + 1)
                }
            }
        }
    }

    /** Anchor as (left, top, right, bottom) in the parent's coordinate space. */
    private fun anchor(sp: R): FloatArray? {
        child(sp, 0xF00F)?.let { a ->
            return floatArrayOf(
                LE.i32(doc, a.body).toFloat(), LE.i32(doc, a.body + 4).toFloat(),
                LE.i32(doc, a.body + 8).toFloat(), LE.i32(doc, a.body + 12).toFloat(),
            )
        }
        val a = child(sp, 0xF010) ?: return null
        // ClientAnchor stores top, left, right, bottom.
        return if (a.len >= 16) {
            floatArrayOf(
                LE.i32(doc, a.body + 4).toFloat(), LE.i32(doc, a.body).toFloat(),
                LE.i32(doc, a.body + 8).toFloat(), LE.i32(doc, a.body + 12).toFloat(),
            )
        } else {
            floatArrayOf(
                LE.i16(doc, a.body + 2).toFloat(), LE.i16(doc, a.body).toFloat(),
                LE.i16(doc, a.body + 4).toFloat(), LE.i16(doc, a.body + 6).toFloat(),
            )
        }
    }

    private fun isHidden(p: Map<Int, Int>): Boolean {
        val g = p[0x03BF] ?: return false
        return g and 0x20000 != 0 && g and 0x2 != 0
    }

    private fun shape(
        sp: R,
        map: (FloatArray) -> FloatArray,
        ctx: Ctx,
        out: MutableList<SlideElement>,
        skipPlaceholders: Boolean,
    ) {
        val fsp = child(sp, 0xF00A) ?: return
        val spt = fsp.inst
        val flags = LE.i32(doc, fsp.body + 4)
        if (flags and (0x8 or 0x4 or 0x400) != 0) return
        val own = child(sp, 0xF00B)?.let { props(it) } ?: emptyMap()
        if (isHidden(own)) return
        val all = defaults + own
        val placeholder = child(child(sp, 0xF011), 0x0BC3)
        if (placeholder != null && skipPlaceholders) return
        val a = map(anchor(sp) ?: return)

        var rot = ((own[0x0004] ?: 0) / 65536f) % 360f
        if (rot < 0) rot += 360f
        var x = minOf(a[0], a[2])
        var y = minOf(a[1], a[3])
        var w = kotlin.math.abs(a[2] - a[0])
        var h = kotlin.math.abs(a[3] - a[1])
        if (rot in 45f..135f || rot in 225f..315f) {
            // The stored rectangle is the unrotated box turned by 90 degrees.
            val cx = x + w / 2
            val cy = y + h / 2
            val t = w
            w = h
            h = t
            x = cx - w / 2
            y = cy - h / 2
        }
        val xf = Transform(x, y, w, h, rot, flags and 0x40 != 0, flags and 0x80 != 0)
        val plain = placeholder != null || spt == 202 || spt == 75

        fun crop(id: Int) = ((own[id] ?: 0) / 65536f).coerceIn(0f, 0.99f)
        val picture = own[0x0104]?.takeIf { it > 0 }?.let { blip(it) }?.let { img ->
            PictureElement(
                xf, img,
                cropLeft = crop(0x0102), cropTop = crop(0x0100),
                cropRight = crop(0x0103), cropBottom = crop(0x0101),
                line = line(own, all, ctx.scheme, false),
            )
        }
        embeddedChart(sp)?.let { source ->
            // Only the picture can show a part of the chart.
            val cropped = (0x0100..0x0103).any { crop(it) > 0.01f }
            val chart = if (cropped && picture != null) null else source.chart(w / EMU_PER_PT, h / EMU_PER_PT)
            if (chart != null || picture == null) {
                out.add(ChartElement(xf, chart ?: ChartParts.unsupported()).also {
                    it.preview = picture
                    if (copying) it.copy = { source.copy(w / EMU_PER_PT, h / EMU_PER_PT) }
                })
                return
            }
        }
        if (spt == PICTURE_SHAPE) {
            val turned = rot != 0f || xf.flipH || xf.flipV
            // Only the picture can show a part of the diagram, or turn.
            val shapes = if (turned || (0x0100..0x0103).any { crop(it) > 0.01f }) null else diagram(sp, xf, ctx)
            if (shapes != null) {
                out.addAll(shapes)
                return
            }
        }
        if (picture != null) {
            out.add(picture)
            return
        }

        val text = textBody(sp, all, ctx)
        val preset = preset(spt)
        val isLine = preset == "line" || preset.startsWith("bentConnector") || preset.startsWith("curvedConnector")
        val fill = if (isLine) null else fill(own, all, ctx.scheme, !plain)
        val line = line(own, all, ctx.scheme, !plain)
        val blank = text == null || text.paragraphs.all { p -> p.runs.all { it.text.isBlank() } }
        if (fill == null && line == null && blank) return
        val adjust = own[0x0147]?.let { v ->
            if (preset == "roundRect") mapOf("adj" to (v / 21600f * 100000f).coerceIn(0f, 50000f)) else null
        } ?: emptyMap()
        out.add(ShapeElement(xf, Geometry(preset, adjust), fill, line, text).also { it.isTitle = !blank && textGroupOf(sp, ctx)?.type in TITLE_TYPES })
    }

    /** SmartArt found on the slide being read, when a copy is being made. */
    private val diagrams = ArrayList<SlideDiagram>()

    /** The shapes of the SmartArt whose picture is [sp], at [at]; null for any other picture. */
    private fun diagram(sp: R, at: Transform, ctx: Ctx): List<SlideElement>? {
        val shape = OfficeArt.Shape(doc, sp.body, sp.end)
        if (!SavedDiagram.isDiagram(shape)) return null
        val (theme, names) = theme(ctx)
        val diagram = SavedDiagram.read(shape, at.w, at.h, theme, names, at.x, at.y, copying = copying) ?: return null
        // They are as fixed as everything else in the file.
        for (e in diagram.elements) if (e is ShapeElement) e.source = null else if (e is PictureElement) e.source = null
        diagram.copy?.let { copy ->
            val m = copy.margins
            val frame = Transform(at.x + m.left, at.y + m.top, diagram.widthEmu - m.left - m.right, diagram.heightEmu - m.top - m.bottom)
            diagrams.add(SlideDiagram(frame, diagram.elements, copy))
        }
        return diagram.elements
    }

    /** The theme later versions of PowerPoint keep with a master, and its color map; without one, a theme of the slide's colors. */
    private fun theme(ctx: Ctx): Pair<Theme, Map<String, String>> {
        var m = ctx.master as? Master
        while (m != null) {
            val saved = m.savedTheme
            if (saved != null) return saved
            m = m.parent
        }
        val names = listOf("lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "hlink", "folHlink")
        val colors = Theme.DEFAULT.colors + names.withIndex().associate { (i, name) -> name to ctx.scheme[i] }
        return Theme(colors, Theme.DEFAULT.majorFont, Theme.DEFAULT.minorFont) to ColorResolver.DEFAULT_MAP
    }

    private fun color(v: Int?, scheme: IntArray): Int? {
        if (v == null) return null
        val f = v ushr 24
        val r = v and 0xFF
        return when {
            f and 0x08 != 0 -> scheme.getOrNull(r)
            f and 0x10 != 0 -> null
            else -> Colors.rgb(r, (v ushr 8) and 0xFF, (v ushr 16) and 0xFF)
        }
    }

    private fun fill(own: Map<Int, Int>, all: Map<Int, Int>, scheme: IntArray, defaultOn: Boolean): Fill? {
        val bools = own[0x01BF] ?: if (defaultOn) defaults[0x01BF] else null
        val on = if (bools != null && bools and 0x100000 != 0) bools and 0x10 != 0 else defaultOn
        if (!on) return null
        val c0 = color(all[0x0181], scheme) ?: scheme[4]
        val opacity = all[0x0182]?.let { it / 65536f } ?: 1f
        val c = if (opacity < 1f) Colors.withAlpha(c0, opacity) else c0
        return when (all[0x0180] ?: 0) {
            2, 3 -> all[0x0186]?.let { blip(it) }?.let { Fill.Picture(it) } ?: Fill.Solid(c)
            4, 5, 6, 7, 8 -> {
                val back = color(all[0x0183], scheme) ?: Colors.WHITE
                val angle = (all[0x018B] ?: 0) / 65536f
                val focus = all[0x018C] ?: 0
                val stops = when (focus) {
                    50, -50 -> listOf(0f to back, 0.5f to c, 1f to back)
                    100, -100 -> listOf(0f to back, 1f to c)
                    else -> listOf(0f to c, 1f to back)
                }
                Fill.Gradient(stops, 90f - angle, radial = (all[0x0180] ?: 0) in 5..6)
            }
            9 -> Fill.Solid(scheme[0])
            else -> Fill.Solid(c)
        }
    }

    private fun line(own: Map<Int, Int>, all: Map<Int, Int>, scheme: IntArray, defaultOn: Boolean): LineStyle? {
        val bools = own[0x01FF] ?: if (defaultOn) defaults[0x01FF] else null
        val on = if (bools != null && bools and 0x80000 != 0) bools and 0x8 != 0 else defaultOn
        if (!on) return null
        return LineStyle(
            widthEmu = (all[0x01CB] ?: 9525).toFloat(),
            color = color(all[0x01C0], scheme) ?: scheme[1],
            dashed = (all[0x01CE] ?: 0) != 0,
            headArrow = (all[0x01D0] ?: 0) != 0,
            tailArrow = (all[0x01D1] ?: 0) != 0,
        )
    }

    private fun blip(index: Int): ImageData? = blipCache.getOrPut(index) {
        val at = blipRecords.getOrNull(index - 1) ?: return@getOrPut null
        val r = rec(at) ?: return@getOrPut null
        if (r.type != 0xF007) return@getOrPut Blip.decode(doc, at)
        val cbName = LE.u8(doc, r.body + 33)
        val embedded = r.body + 36 + cbName
        if (embedded + 8 <= r.end) return@getOrPut Blip.decode(doc, embedded)
        val pics = pictures ?: return@getOrPut null
        Blip.decode(pics, LE.i32(doc, r.body + 28))
    }

    // ---------------------------------------------------------------- text

    private fun textGroupOf(sp: R, ctx: Ctx): TextGroup? {
        val recs = children(child(sp, 0xF00D) ?: return null)
        val ref = recs.firstOrNull { it.type == 0x0F9E }
        return if (ref != null) ctx.texts.getOrNull(LE.i32(doc, ref.body)) else textGroup(recs)
    }

    private fun textBody(sp: R, all: Map<Int, Int>, ctx: Ctx): TextBody? {
        val group = textGroupOf(sp, ctx) ?: return null
        return TextBody(
            paragraphs = paragraphs(group, ctx),
            insetLeft = (all[0x0081] ?: 91440).toFloat(),
            insetTop = (all[0x0082] ?: 45720).toFloat(),
            insetRight = (all[0x0083] ?: 91440).toFloat(),
            insetBottom = (all[0x0084] ?: 45720).toFloat(),
            anchor = when (all[0x0087] ?: 0) {
                1, 4, 7 -> VAlign.CENTER
                2, 5, 8 -> VAlign.BOTTOM
                else -> VAlign.TOP
            },
            wrap = (all[0x0085] ?: 0) != 2,
        )
    }

    private class StyleRuns(val pf: List<Triple<Int, Int, Pf>>, val cf: List<Pair<Int, Cf>>)

    private fun styleRuns(style: R?, length: Int): StyleRuns {
        if (style == null) return StyleRuns(emptyList(), emptyList())
        val pfs = ArrayList<Triple<Int, Int, Pf>>()
        val cfs = ArrayList<Pair<Int, Cf>>()
        try {
            var p = style.body
            var total = 0
            while (total < length + 1 && p + 6 <= style.end) {
                val count = LE.i32(doc, p)
                val level = LE.u16(doc, p + 4)
                val (pf, np) = parsePf(p + 6)
                pfs.add(Triple(count, level, pf))
                total += count.coerceAtLeast(1)
                p = np
            }
            total = 0
            while (total < length + 1 && p + 4 <= style.end) {
                val count = LE.i32(doc, p)
                val (c, np) = parseCf(p + 4)
                cfs.add(count to c)
                total += count.coerceAtLeast(1)
                p = np
            }
        } catch (_: Exception) {
            // Truncated style runs: keep what was read.
        }
        return StyleRuns(pfs, cfs)
    }

    private fun textColor(raw: Int?, scheme: IntArray): Int? {
        if (raw == null) return null
        val index = raw ushr 24
        return when {
            index == 0xFE -> Colors.rgb(raw and 0xFF, (raw ushr 8) and 0xFF, (raw ushr 16) and 0xFF)
            index < 8 -> scheme[index]
            else -> null
        }
    }

    private fun runIndex(counts: List<Int>, i: Int): Int {
        var acc = 0
        counts.forEachIndexed { k, c ->
            acc += c
            if (i < acc) return k
        }
        return counts.size - 1
    }

    private fun paragraphs(g: TextGroup, ctx: Ctx): List<TextParagraph> {
        val text = g.text
        val runs = styleRuns(g.style, text.length)
        val pfCounts = runs.pf.map { it.first }
        val cfCounts = runs.cf.map { it.first }
        val isTitle = g.type in TITLE_TYPES
        val defaultColor = if (isTitle) ctx.scheme[3] else ctx.scheme[1]
        val out = ArrayList<TextParagraph>()
        var start = 0
        while (start <= text.length) {
            var end = text.indexOf('\r', start)
            if (end < 0) end = text.length
            val pfRun = runs.pf.getOrNull(runIndex(pfCounts, start))
            val level = (pfRun?.second ?: 0).coerceIn(0, 4)
            val (mpf, mcf) = ctx.masterStyle(g.type, level)
            val pf = mpf.over(pfRun?.third ?: Pf())

            fun runProps(i: Int): Cf = mcf.over(runs.cf.getOrNull(runIndex(cfCounts, i))?.second ?: Cf())

            val textRuns = ArrayList<TextRun>()
            val sb = StringBuilder()
            var curIndex = -2
            var cur: Cf? = null
            fun flush() {
                val c = cur ?: return
                if (sb.isEmpty()) return
                textRuns.add(makeRun(sb.toString(), c, ctx, defaultColor))
                sb.setLength(0)
            }
            for (i in start until end) {
                val k = runIndex(cfCounts, i)
                if (k != curIndex) {
                    flush()
                    curIndex = k
                    cur = runProps(i)
                }
                val ch = text[i]
                when {
                    i in g.slideNumbers -> sb.append(ctx.slideNumber)
                    ch == '\u000B' -> sb.append('\n')
                    else -> sb.append(ch)
                }
            }
            flush()
            val endCf = runProps(end.coerceAtMost((text.length - 1).coerceAtLeast(0)))

            val bullet = if (pf.bullet == true && end > start) {
                var ch = pf.bulletChar ?: 0x2022
                val fontName = pf.bulletFont?.let { fonts.getOrNull(it) }
                if (fontName != null && (fontName.contains("Wingdings", true) || fontName.contains("Symbol", true))) {
                    if (ch < 0x100) ch += 0xF000
                    ch = DocxParser.symbolChar(ch).code
                } else if (ch in 0xF000..0xF0FF) {
                    ch = DocxParser.symbolChar(ch).code
                }
                Bullet(
                    text = ch.toChar().toString(),
                    color = textColor(pf.bulletColor, ctx.scheme),
                    sizePct = pf.bulletSize?.takeIf { it > 0 }?.let { it / 100f } ?: 1f,
                )
            } else {
                null
            }
            val left = (pf.leftMargin ?: 0) * EMU_PER_MASTER
            val first = (pf.indent ?: 0) * EMU_PER_MASTER
            out.add(
                TextParagraph(
                    runs = textRuns,
                    align = when (pf.align) {
                        1 -> HAlign.CENTER
                        2 -> HAlign.RIGHT
                        3 -> HAlign.JUSTIFY
                        else -> HAlign.LEFT
                    },
                    // PPT stores the text start (leftMargin) and the bullet position (indent).
                    marginLeftEmu = left,
                    indentEmu = first - left,
                    spaceBefore = spacing(pf.spaceBefore),
                    spaceAfter = spacing(pf.spaceAfter),
                    lineSpacing = spacing(pf.lineSpacing),
                    bullet = bullet,
                    endSizePt = (endCf.size ?: 18).toFloat(),
                ),
            )
            if (end >= text.length) break
            start = end + 1
        }
        return out
    }

    private fun spacing(v: Int?): Spacing? = when {
        v == null -> null
        v >= 0 -> Spacing(percent = v / 100f)
        else -> Spacing(points = -v / 8f)
    }

    private fun makeRun(s: String, c: Cf, ctx: Ctx, defaultColor: Int): TextRun = TextRun(
        text = s,
        sizePt = (c.size ?: 18).toFloat(),
        bold = c.bold ?: false,
        italic = c.italic ?: false,
        underline = c.underline ?: false,
        color = textColor(c.color, ctx.scheme) ?: defaultColor,
        font = fonts.getOrNull(c.font ?: 0),
        baseline = (c.position ?: 0) / 100f,
    )

    private fun preset(spt: Int): String = when (spt) {
        2 -> "roundRect"
        3 -> "ellipse"
        4 -> "diamond"
        5 -> "triangle"
        6 -> "rtTriangle"
        7 -> "parallelogram"
        8 -> "trapezoid"
        9 -> "hexagon"
        10 -> "octagon"
        11 -> "plus"
        12 -> "star5"
        13 -> "rightArrow"
        15 -> "homePlate"
        16 -> "cube"
        20, 32 -> "line"
        21 -> "plaque"
        22 -> "can"
        23 -> "donut"
        33 -> "bentConnector2"
        34 -> "bentConnector3"
        37, 38 -> "curvedConnector3"
        55 -> "chevron"
        56 -> "pentagon"
        66 -> "leftArrow"
        67 -> "downArrow"
        68 -> "upArrow"
        69 -> "leftRightArrow"
        70 -> "upDownArrow"
        else -> "rect"
    }

    companion object {
        /** Master units are 576 per inch. */
        const val EMU_PER_MASTER = 1587.5f
        private const val EMU_PER_PT = 12700f

        /** The type of a shape that is a picture. */
        private const val PICTURE_SHAPE = 75

        /** Larger objects are left as the picture that goes with them. */
        private const val MAX_OBJECT_BYTES = 64 * 1024 * 1024

        val DEFAULT_SCHEME = intArrayOf(
            Colors.WHITE, Colors.BLACK, Colors.rgb(0x80, 0x80, 0x80), Colors.BLACK,
            Colors.rgb(0xBB, 0xE0, 0xE3), Colors.rgb(0x33, 0x33, 0x99),
            Colors.rgb(0x00, 0x99, 0x99), Colors.rgb(0x99, 0xCC, 0x00),
        )

        /** Kinds of text that are a slide's title. */
        private val TITLE_TYPES = setOf(0, 6)

        private val TWO_UID_INSTS = setOf(0x217, 0x3D5, 0x46B, 0x543, 0x6E1, 0x6E3, 0x6E5, 0x7A9)
    }
}
