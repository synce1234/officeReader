package com.officeviewer.internal.doc

import com.officeviewer.internal.Hyperlinks
import com.officeviewer.model.LinkTarget
import com.officeviewer.OfficeReadException
import com.officeviewer.internal.Colors
import com.officeviewer.internal.Theme
import com.officeviewer.internal.crypto.LegacyCipher
import com.officeviewer.internal.crypto.XorObfuscation
import com.officeviewer.internal.diagram.OfficeArt
import com.officeviewer.internal.diagram.SavedDiagram
import com.officeviewer.internal.docx.DocxParser
import com.officeviewer.internal.docx.DocxShapes
import com.officeviewer.internal.docx.Numbering
import com.officeviewer.internal.metafile.MetafileUtil
import com.officeviewer.internal.ole.CompoundFile
import java.io.ByteArrayOutputStream
import java.util.zip.Inflater
import com.officeviewer.internal.chart.ChartParts
import com.officeviewer.internal.chart.EmbeddedChart
import com.officeviewer.internal.ole.LE
import com.officeviewer.model.BorderLine
import com.officeviewer.model.Borders
import com.officeviewer.model.FieldType
import com.officeviewer.model.HAlign
import com.officeviewer.model.ImageData
import com.officeviewer.model.LineRule
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.PageSetup
import com.officeviewer.model.ParagraphProps
import com.officeviewer.model.PictureLook
import com.officeviewer.model.RunProps
import com.officeviewer.model.VAlign
import com.officeviewer.model.VMerge
import com.officeviewer.model.VertAlign
import com.officeviewer.model.WordBlock
import com.officeviewer.model.WordComment
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordListLevel
import com.officeviewer.model.WordListRef
import com.officeviewer.model.WordNote
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.WordTable
import com.officeviewer.model.WordTableCell
import com.officeviewer.model.WordTableRow
import java.nio.charset.Charset

/** Parses the Word 97-2003 binary format (MS-DOC). Of floating shapes only pictures are read, and of embedded objects only charts. SmartArt is a picture in it, read when what it was made from is kept too. */
internal class DocParser(
    private val cf: CompoundFile,
    private val password: String? = null,
    /** Whether a converted copy is being made: charts then keep what it needs of them. */
    private val copying: Boolean = false,
) {
    private val wd: ByteArray = cf.stream("WordDocument") ?: throw OfficeReadException("Missing WordDocument stream")
    private var table: ByteArray = ByteArray(0)
    private val dataStream: ByteArray? = cf.stream("Data")

    private class Run(val fcStart: Int, val fcEnd: Int, val grpprl: ByteArray, val istd: Int = 0)

    private var chpx: List<Run> = emptyList()
    private var papx: List<Run> = emptyList()
    private var fonts: List<String> = emptyList()
    private lateinit var styles: StyleSheet
    private lateinit var lists: ListTables
    private lateinit var page: PageSetup
    private lateinit var drawings: DocDrawings

    fun parse(): WordDocument {
        if (LE.u16(wd, 0) != 0xA5EC) throw OfficeReadException("Not a Word document")
        if (LE.u16(wd, 2) < 0xC0) throw OfficeReadException("Word 95 and older files are not supported", reason = OfficeReadException.Reason.OLD_VERSION)
        val flags = LE.u16(wd, 0x0A)
        table = cf.stream(if (flags and 0x0200 != 0) "1Table" else "0Table")
            ?: throw OfficeReadException("Missing table stream")
        if (flags and 0x0100 != 0) {
            if (flags and 0x8000 != 0) {
                val xor = XorObfuscation.open(key = LE.u16(wd, 0x10), verifier = LE.u16(wd, 0x0E), password)
                xor.decodeDoc(wd, 68)
                xor.decodeDoc(table, 0)
                dataStream?.let { xor.decodeDoc(it, 0) }
            } else {
                val lKey = LE.i32(wd, 0x0E)
                val cipher = LegacyCipher.open(table, 0, lKey, password)
                cipher.decryptStream(wd, 68, 512)
                cipher.decryptStream(table, lKey, 512)
                dataStream?.let { cipher.decryptStream(it, 0, 512) }
            }
        }

        // Text of the main document, then of each subdocument: footnotes, headers, macros, comments, endnotes...
        val ccp = IntArray(8) { LE.i32(wd, 76 + it * 4).coerceAtLeast(0) }
        val ccpText = ccp[0]
        fonts = readFonts()
        styles = StyleSheet(fcLcb(1))
        chpx = readBte(fcLcb(12), paragraph = false)
        papx = readBte(fcLcb(13), paragraph = true)
        lists = ListTables()

        val (text, fcs) = readText(ccp.sum())
        this.text = text
        this.fcs = fcs
        page = readPage()
        drawings = DocDrawings(wd, table, fcLcb(50), listOf(fcLcb(40) to 0, fcLcb(41) to ccpText + ccp[1]), page)
        footnotes = Notes(fcLcb(2), fcLcb(3), base = ccpText, end = ccpText + ccp[1], endnote = false)
        val hddBase = ccpText + ccp[1]
        val atnBase = hddBase + ccp[2] + ccp[3]
        val ednBase = atnBase + ccp[4]
        val boxBase = ednBase + ccp[5]
        bodyBoxes = TextBoxes(fcLcb(56), fcLcb(75), boxBase, boxBase + ccp[6])
        headerBoxes = TextBoxes(fcLcb(58), fcLcb(76), boxBase + ccp[6], boxBase + ccp[6] + ccp[7])
        val (header, footer) = readHeadersAndFooters(hddBase, hddBase + ccp[2])
        endnotes = Notes(fcLcb(46), fcLcb(47), base = ednBase, end = ednBase + ccp[5], endnote = true)
        val comments = readComments(atnBase, atnBase + ccp[4])
        val refs = HashMap<Int, Pair<Notes, Int>>()
        for (kind in listOf(footnotes, endnotes)) kind.refs.forEachIndexed { i, cp -> refs[cp] = kind to i }
        val blocks = Builder(0, ccpText, refs, comments = comments).build()
        return WordDocument(
            OfficeFormat.DOC, page, blocks,
            header = header, footer = footer,
            footnotes = footnotes.notes, endnotes = endnotes.notes, comments = comments.list,
        ).also { it.lists = lists.all() }
    }

    private var text = CharArray(0)
    private var fcs = IntArray(0)

    // ---------------------------------------------------------------- footnotes and endnotes

    /**
     * Footnotes or endnotes. [refPlc] gives the CP of each reference in the main text and whether Word numbers
     * it; [txtPlc] where each note's text starts in the subdocument at [base]. Numbered 1, 2... for footnotes and
     * i, ii... for endnotes, Word's defaults; a format chosen in the document is not read.
     */
    private inner class Notes(refPlc: Pair<Int, Int>, txtPlc: Pair<Int, Int>, val base: Int, val end: Int, val endnote: Boolean) {
        val refs: IntArray
        private val auto: BooleanArray
        private val starts: IntArray
        val notes = ArrayList<WordNote>()
        private var next = 1
        val tag = if (endnote) "Edn" else "Ftn"

        init {
            val (fc, lcb) = refPlc
            val n = if (lcb >= 10 && fc + lcb <= table.size) (lcb - 4) / 6 else 0
            refs = IntArray(n) { LE.i32(table, fc + it * 4) }
            auto = BooleanArray(n) { LE.i16(table, fc + (n + 1) * 4 + it * 2) != 0 }
            val (tfc, tlcb) = txtPlc
            starts = if (tlcb >= 8 && tfc + tlcb <= table.size) IntArray(tlcb / 4) { LE.i32(table, tfc + it * 4) } else IntArray(0)
        }

        /** Reads note [i]; returns its mark, empty when the author typed one, and its index in [notes]. */
        fun read(i: Int, back: String): Pair<String, Int> {
            val mark = if (auto[i]) {
                if (endnote) Numbering.format(next++, "lowerRoman") else (next++).toString()
            } else {
                ""
            }
            val index = notes.size
            val from = (base + (starts.getOrNull(i) ?: 0)).coerceIn(base, end)
            val to = (base + (starts.getOrNull(i + 1) ?: 0)).coerceIn(from, end)
            val blocks = Builder(from, to, emptyMap(), mark, back).build()
            notes.add(WordNote(DocxParser.withBookmark(blocks, "_Note$tag$index")))
            return mark to index
        }
    }

    private lateinit var footnotes: Notes
    private lateinit var endnotes: Notes

    /**
     * Reads default header and footer from PlcfHdd (MS-DOC 2.8.23): 6 separator stories followed by
     * 6 stories per section (even/odd header, even/odd footer, first-page header/footer).
     */
    private fun readHeadersAndFooters(base: Int, end: Int): Pair<List<WordBlock>, List<WordBlock>> {
        if (end <= base) return emptyList<WordBlock>() to emptyList()
        val (fc, lcb) = fcLcb(11)
        if (lcb < 8 || fc < 0 || fc + lcb > table.size) return emptyList<WordBlock>() to emptyList()
        val cps = IntArray(lcb / 4) { LE.i32(table, fc + it * 4) }
        val sections = ((cps.size - 7) / 6).coerceAtLeast(0)
        fun hasContent(blocks: List<WordBlock>): Boolean = blocks.any { b ->
            b is WordTable || (b is WordParagraph && b.inlines.any { it !is WordInline.Text || it.text.isNotBlank() })
        }
        fun story(slot: Int): List<WordBlock> {
            val a = cps[slot]
            val b = cps[slot + 1]
            if (a < 0 || b <= a) return emptyList()
            val from = (base + a).coerceAtMost(end)
            var to = (base + b).coerceAtMost(end)
            // Every non-empty PlcfHdd story ends with a guard paragraph mark (\r).
            if (to > from && text[to - 1] == '\r') to--
            if (to <= from) return emptyList()
            val blocks = Builder(from, to, emptyMap(), boxes = headerBoxes).build()
            return if (hasContent(blocks)) blocks else emptyList()
        }
        fun pick(vararg offsets: Int): List<WordBlock> {
            for (off in offsets) {
                for (s in 0 until sections) {
                    val b = story(6 + s * 6 + off)
                    if (b.isNotEmpty()) return b
                }
            }
            return emptyList()
        }
        return pick(1, 4, 0) to pick(3, 5, 2)
    }

    // ---------------------------------------------------------------- text boxes

    /**
     * The texts of text boxes, in the subdocument from [base] to [end]. [textPlc] says where each starts; one may run
     * through a chain of boxes, and [breakPlc] says where in it each box starts.
     */
    private inner class TextBoxes(textPlc: Pair<Int, Int>, breakPlc: Pair<Int, Int>, private val base: Int, private val end: Int) {
        private val starts = positions(textPlc, FTXBXS)
        private val breaks = positions(breakPlc, TBKD)

        /** The text each part of [breaks] is of, but the last, which is of none. */
        private val owners = IntArray((breaks.size - 2).coerceAtLeast(0)) { LE.i16(table, breakPlc.first + breaks.size * 4 + it * TBKD) }
        private val read = HashMap<Int, List<WordBlock>>()

        private fun positions(plc: Pair<Int, Int>, size: Int): IntArray {
            val (fc, lcb) = plc
            if (fc < 0 || lcb < 4 + size || lcb > table.size - fc) return IntArray(0)
            return IntArray((lcb - 4) / (4 + size) + 1) { LE.i32(table, fc + it * 4) }
        }

        /** The text of the box that says it has [id]: a text, from 1, in the high half, and which box of its chain this is in the low one. */
        fun text(id: Int): List<WordBlock> = read.getOrPut(id) {
            val index = (id ushr 16) - 1
            val box = id and 0xFFFF
            if (index !in 0 until starts.size - 1) return@getOrPut emptyList()
            val from = starts[index]
            val to = starts[index + 1]
            val parts = owners.indices.filter { owners[it] == index && breaks[it] in from until to }
            when {
                parts.size < 2 -> if (box == 0) blocks(from, to, true) else emptyList()
                box !in parts.indices -> emptyList()
                else -> blocks(if (box == 0) from else breaks[parts[box]], parts.getOrNull(box + 1)?.let { breaks[it] } ?: to, box == parts.lastIndex)
            }
        }

        private fun blocks(from: Int, to: Int, isLast: Boolean): List<WordBlock> {
            val a = (base.toLong() + from).coerceIn(base.toLong(), end.toLong()).toInt()
            var b = (base.toLong() + to).coerceIn(a.toLong(), end.toLong()).toInt()
            // A paragraph mark follows the text.
            if (isLast && b > a && text[b - 1] == '\r') b--
            return Builder(a, b, emptyMap(), boxes = null).build()
        }
    }

    private lateinit var bodyBoxes: TextBoxes
    private lateinit var headerBoxes: TextBoxes

    /** Parsed comments (annotations) and the main-text ranges or reference CPs they attach to. */
    private class DocComments(
        val list: List<WordComment> = emptyList(),
        val ranges: List<Triple<Int, Int, Int>> = emptyList(),
        val points: Map<Int, List<Int>> = emptyMap(),
    )

    private fun readComments(base: Int, end: Int): DocComments {
        if (end <= base) return DocComments()
        val (refFc, refLcb) = fcLcb(4)
        val (txtFc, txtLcb) = fcLcb(5)
        if (refLcb < 34 || refFc + refLcb > table.size || txtLcb < 8 || txtFc + txtLcb > table.size) return DocComments()
        val n = (refLcb - 4) / 34
        val starts = IntArray(txtLcb / 4) { LE.i32(table, txtFc + it * 4) }

        // Author names (GrpXstAtnOwners): packed Pascal UTF-16 strings.
        val owners = ArrayList<String>()
        val (ownFc, ownLcb) = fcLcb(36)
        if (ownLcb > 0 && ownFc + ownLcb <= table.size) {
            var p = ownFc
            val stop = ownFc + ownLcb
            while (p + 2 <= stop) {
                val cch = LE.u16(table, p)
                p += 2
                if (p + cch * 2 > stop) break
                owners.add(LE.utf16(table, p, cch))
                p += cch * 2
            }
        }

        // Comment text ranges: SttbfAtnBkmk tags map to PlcfAtnBkf/PlcfAtnBkl CP intervals.
        val bkmkRange = HashMap<Int, IntRange>()
        val (stFc, stLcb) = fcLcb(37)
        val (bkfFc, bkfLcb) = fcLcb(42)
        val (bklFc, bklLcb) = fcLcb(43)
        if (stLcb >= 6 && stFc + stLcb <= table.size && bkfLcb >= 12 && bkfFc + bkfLcb <= table.size && bklLcb >= 4 && bklFc + bklLcb <= table.size) {
            val m = (bkfLcb - 4) / 8
            val bklCount = bklLcb / 4
            if (LE.u16(table, stFc) == 0xFFFF) {
                val cData = LE.u16(table, stFc + 2)
                val cbExtra = LE.u16(table, stFc + 4)
                var p = stFc + 6
                val stop = stFc + stLcb
                for (j in 0 until minOf(cData, m)) {
                    if (p + 2 > stop) break
                    val cch = LE.u16(table, p)
                    p += 2 + cch * 2
                    if (p + cbExtra > stop) break
                    if (cbExtra >= 6) {
                        val tag = LE.i32(table, p + 2)
                        val cpStart = LE.i32(table, bkfFc + j * 4)
                        val ibkl = LE.u16(table, bkfFc + (m + 1) * 4 + j * 4)
                        if (ibkl < bklCount) {
                            val cpEnd = LE.i32(table, bklFc + ibkl * 4)
                            if (cpEnd > cpStart) bkmkRange[tag] = cpStart until cpEnd
                        }
                    }
                    p += cbExtra
                }
            }
        }

        val list = ArrayList<WordComment>(n)
        val ranges = ArrayList<Triple<Int, Int, Int>>()
        val points = HashMap<Int, MutableList<Int>>()
        for (i in 0 until n) {
            val cpRef = LE.i32(table, refFc + i * 4)
            val atrd = refFc + (n + 1) * 4 + i * 30
            val initLen = LE.u16(table, atrd).coerceIn(0, 9)
            val initials = LE.utf16(table, atrd + 2, initLen)
            val ibst = LE.i16(table, atrd + 20)
            val tag = LE.i32(table, atrd + 26)
            val author = (owners.getOrNull(ibst)?.takeIf { it.isNotBlank() } ?: initials).trim()
            val from = (base + (starts.getOrNull(i) ?: 0)).coerceIn(base, end)
            val to = (base + (starts.getOrNull(i + 1) ?: 0)).coerceIn(from, end)
            val sb = StringBuilder()
            for (k in from until to) {
                when (val ch = text[k]) {
                    '\r', '\u000B' -> sb.append('\n')
                    '\t' -> sb.append('\t')
                    else -> if (ch.code >= 0x20) sb.append(ch)
                }
            }
            val idx = list.size
            list.add(WordComment(author, null, sb.toString().trim()))
            val span = if (tag != -1) bkmkRange[tag] else null
            if (span != null && !span.isEmpty()) {
                ranges.add(Triple(span.first, span.last + 1, idx))
            } else {
                points.getOrPut(cpRef) { ArrayList() }.add(idx)
            }
        }
        return DocComments(list, ranges, points)
    }

    private fun fcLcb(i: Int): Pair<Int, Int> = LE.i32(wd, 154 + i * 8) to LE.i32(wd, 158 + i * 8)

    // ---------------------------------------------------------------- text and piece table

    private val cp1252: CharArray = run {
        val cs = try {
            Charset.forName("windows-1252")
        } catch (e: Exception) {
            Charsets.ISO_8859_1
        }
        String(ByteArray(256) { it.toByte() }, cs).toCharArray()
    }

    private fun readText(ccp: Int): Pair<CharArray, IntArray> {
        val (fcClx, lcbClx) = fcLcb(33)
        var pos = fcClx
        val end = fcClx + lcbClx
        while (pos < end && LE.u8(table, pos) == 1) pos += 3 + LE.i16(table, pos + 1)
        if (pos >= end || LE.u8(table, pos) != 2) throw OfficeReadException("Missing piece table")
        val lcb = LE.i32(table, pos + 1)
        val plc = pos + 5
        val n = (lcb - 4) / 12
        val chars = CharArray(ccp)
        val fcs = IntArray(ccp)
        for (i in 0 until n) {
            val cpStart = LE.i32(table, plc + i * 4)
            val cpEnd = LE.i32(table, plc + (i + 1) * 4)
            val pcd = plc + (n + 1) * 4 + i * 8
            val fcRaw = LE.i32(table, pcd + 2)
            val compressed = fcRaw and 0x40000000 != 0
            val fc = if (compressed) (fcRaw and 0x3FFFFFFF) / 2 else fcRaw and 0x3FFFFFFF
            for (cp in cpStart until cpEnd) {
                if (cp !in 0 until ccp) continue
                val k = cp - cpStart
                if (compressed) {
                    chars[cp] = cp1252[LE.u8(wd, fc + k)]
                    fcs[cp] = fc + k
                } else {
                    chars[cp] = LE.u16(wd, fc + 2 * k).toChar()
                    fcs[cp] = fc + 2 * k
                }
            }
        }
        return chars to fcs
    }

    /** Reads PlcBteChpx/PlcBtePapx and their FKP pages into runs sorted by file position. */
    private fun readBte(fl: Pair<Int, Int>, paragraph: Boolean): List<Run> {
        val (fc, lcb) = fl
        if (lcb <= 4) return emptyList()
        val n = (lcb - 4) / 8
        val out = ArrayList<Run>()
        for (i in 0 until n) {
            val pn = LE.i32(table, fc + (n + 1) * 4 + i * 4) and 0x3FFFFF
            val page = pn * 512
            if (page + 512 > wd.size) continue
            val crun = LE.u8(wd, page + 511)
            for (r in 0 until crun) {
                val start = LE.i32(wd, page + r * 4)
                val stop = LE.i32(wd, page + (r + 1) * 4)
                if (paragraph) {
                    val bOff = LE.u8(wd, page + (crun + 1) * 4 + r * 13) * 2
                    if (bOff == 0) {
                        out.add(Run(start, stop, ByteArray(0)))
                        continue
                    }
                    var p = page + bOff
                    var cb = LE.u8(wd, p)
                    val size: Int
                    if (cb == 0) {
                        cb = LE.u8(wd, p + 1)
                        p += 2
                        size = 2 * cb
                    } else {
                        p += 1
                        size = 2 * cb - 1
                    }
                    val istd = LE.u16(wd, p)
                    out.add(Run(start, stop, wd.copyOfRange(p + 2, (p + size).coerceIn(p + 2, wd.size)), istd))
                } else {
                    val off = LE.u8(wd, page + (crun + 1) * 4 + r) * 2
                    if (off == 0) {
                        out.add(Run(start, stop, ByteArray(0)))
                        continue
                    }
                    val cb = LE.u8(wd, page + off)
                    out.add(Run(start, stop, wd.copyOfRange(page + off + 1, (page + off + 1 + cb).coerceAtMost(wd.size))))
                }
            }
        }
        out.sortBy { it.fcStart }
        return out
    }

    private fun find(runs: List<Run>, fc: Int): Run? {
        var lo = 0
        var hi = runs.size - 1
        while (lo <= hi) {
            val mid = (lo + hi) ushr 1
            val r = runs[mid]
            when {
                fc < r.fcStart -> hi = mid - 1
                fc >= r.fcEnd -> lo = mid + 1
                else -> return r
            }
        }
        return null
    }

    private fun readFonts(): List<String> {
        val (fc, lcb) = fcLcb(15)
        if (lcb <= 4) return emptyList()
        val count = LE.u16(table, fc)
        var p = fc + 4
        val out = ArrayList<String>()
        repeat(count) {
            val size = LE.u8(table, p) + 1
            out.add(LE.utf16z(table, p + 40, (size - 40) / 2))
            p += size
        }
        return out
    }

    // ---------------------------------------------------------------- sprms

    /** Calls [f] with (sprm, operand offset, operand length) for each sprm in [b]. */
    private inline fun sprms(b: ByteArray, f: (Int, Int, Int) -> Unit) {
        var p = 0
        while (p + 2 <= b.size) {
            val sprm = LE.u16(b, p)
            p += 2
            val len = when (sprm ushr 13) {
                0, 1 -> 1
                2, 4, 5 -> 2
                3 -> 4
                7 -> 3
                else -> when (sprm) {
                    0xD608, 0xD606 -> LE.u16(b, p) + 1
                    else -> LE.u8(b, p) + 1
                }
            }
            if (p + len > b.size) return
            f(sprm, p, len)
            p += len
        }
    }

    private fun toggle(op: Int, styleValue: Boolean): Boolean = when (op) {
        0 -> false
        1 -> true
        0x81 -> !styleValue
        else -> styleValue
    }

    private fun applyChp(base: RunProps, style: RunProps, g: ByteArray): RunProps {
        var r = base
        sprms(g) { sprm, o, _ ->
            val op = LE.u8(g, o)
            r = when (sprm) {
                0x0835 -> r.copy(bold = toggle(op, style.bold))
                0x0836 -> r.copy(italic = toggle(op, style.italic))
                0x0837, 0x2A53 -> r.copy(strike = toggle(op, style.strike))
                0x083B -> r.copy(allCaps = toggle(op, style.allCaps))
                0x083C -> r.copy(hidden = toggle(op, style.hidden))
                0x2A3E -> r.copy(underline = op != 0)
                0x4A43 -> r.copy(sizePt = LE.u16(g, o) / 2f)
                0x2A42 -> r.copy(color = ICO.getOrNull(op))
                0x6870 -> r.copy(
                    color = if (LE.u8(g, o + 3) == 0xFF) null else Colors.rgb(LE.u8(g, o), LE.u8(g, o + 1), LE.u8(g, o + 2)),
                )
                0x2A0C -> r.copy(highlight = if (op == 0) null else ICO.getOrNull(op))
                0x2A48 -> r.copy(
                    vertAlign = when (op) {
                        1 -> VertAlign.SUPERSCRIPT
                        2 -> VertAlign.SUBSCRIPT
                        else -> VertAlign.BASELINE
                    },
                )
                0x4A4F -> fonts.getOrNull(LE.u16(g, o))?.let { r.copy(fontFamily = it) } ?: r
                // A character style, such as the superscript of footnote reference marks.
                0x4A30 -> if (::styles.isInitialized) styles.applyCharStyle(r, LE.u16(g, o)) else r
                else -> r
            }
        }
        return r
    }

    private class PapState(
        val props: ParagraphProps = ParagraphProps(),
        val inTable: Boolean = false,
        val ttp: Boolean = false,
        val depth: Int = 0,
        val ilfo: Int = 0,
        val ilvl: Int = 0,
    )

    private fun applyPap(s: PapState, g: ByteArray): PapState {
        var p = s.props
        var inTable = s.inTable
        var ttp = s.ttp
        var depth = s.depth
        var ilfo = s.ilfo
        var ilvl = s.ilvl
        sprms(g) { sprm, o, _ ->
            when (sprm) {
                0x2403, 0x2461 -> p = p.copy(
                    alignment = when (LE.u8(g, o)) {
                        1 -> HAlign.CENTER
                        2 -> HAlign.RIGHT
                        3, 4 -> HAlign.JUSTIFY
                        else -> HAlign.LEFT
                    },
                )
                0x840F, 0x845E -> p = p.copy(indentLeftPt = LE.i16(g, o) / 20f)
                0x840E, 0x845D -> p = p.copy(indentRightPt = LE.i16(g, o) / 20f)
                0x8411, 0x8460 -> p = p.copy(firstLinePt = LE.i16(g, o) / 20f)
                0xA413 -> p = p.copy(spaceBeforePt = LE.u16(g, o) / 20f)
                0xA414 -> p = p.copy(spaceAfterPt = LE.u16(g, o) / 20f)
                0x6412 -> {
                    val dya = LE.i16(g, o)
                    val mult = LE.i16(g, o + 2) != 0
                    p = when {
                        mult -> p.copy(lineRule = LineRule.AUTO, lineSpacing = dya / 240f)
                        dya < 0 -> p.copy(lineRule = LineRule.EXACT, lineSpacing = -dya / 20f)
                        else -> p.copy(lineRule = LineRule.AT_LEAST, lineSpacing = dya / 20f)
                    }
                }
                0x2407 -> p = p.copy(pageBreakBefore = LE.u8(g, o) != 0)
                0x2416 -> {
                    inTable = LE.u8(g, o) != 0
                    if (inTable && depth == 0) depth = 1
                }
                0x2417 -> ttp = LE.u8(g, o) != 0
                0x6649 -> depth = LE.i32(g, o)
                0x460B -> ilfo = LE.i16(g, o)
                0x260A -> ilvl = LE.u8(g, o).coerceIn(0, 8)
            }
        }
        return PapState(p, inTable, ttp, depth, ilfo, ilvl)
    }

    // ---------------------------------------------------------------- stylesheet

    private inner class StyleSheet(fl: Pair<Int, Int>) {
        private val base = HashMap<Int, Int>()
        private val papGrp = HashMap<Int, ByteArray>()
        private val chpGrp = HashMap<Int, ByteArray>()
        private val chpCache = HashMap<Int, RunProps>()
        private val papCache = HashMap<Int, PapState>()
        val defaultRun: RunProps

        init {
            val (fc, lcb) = fl
            var defFont = "Times New Roman"
            if (lcb > 0) {
                val cbStshi = LE.u16(table, fc)
                val stshi = fc + 2
                val cstd = LE.u16(table, stshi)
                val cbBase = LE.u16(table, stshi + 2).takeIf { it > 0 } ?: 10
                fonts.getOrNull(LE.u16(table, stshi + 12))?.let { defFont = it }
                var p = stshi + cbStshi
                for (istd in 0 until cstd) {
                    if (p + 2 > table.size) break
                    val cbStd = LE.u16(table, p)
                    val std = p + 2
                    if (cbStd > 0) parseStd(istd, std, cbStd, cbBase)
                    p = std + cbStd
                }
            }
            defaultRun = RunProps(fontFamily = defFont, sizePt = 10f)
        }

        private fun parseStd(istd: Int, std: Int, cb: Int, cbBase: Int) {
            val stk = LE.u16(table, std + 2) and 0xF
            val istdBase = LE.u16(table, std + 2) ushr 4
            val cupx = LE.u16(table, std + 4) and 0xF
            base[istd] = istdBase
            val nameLen = LE.u16(table, std + cbBase)
            var p = std + cbBase + 2 + nameLen * 2 + 2
            val end = std + cb
            if ((p - std) % 2 != 0) p++
            for (u in 0 until cupx) {
                if (p + 2 > end) break
                val cbUpx = LE.u16(table, p)
                val start = p + 2
                val stop = (start + cbUpx).coerceAtMost(end)
                when {
                    stk == 1 && u == 0 -> if (cbUpx >= 2) papGrp[istd] = table.copyOfRange(start + 2, stop)
                    (stk == 1 && u == 1) || (stk == 2 && u == 0) -> chpGrp[istd] = table.copyOfRange(start, stop)
                }
                p = start + cbUpx
                if ((p - std) % 2 != 0) p++
            }
        }

        fun chp(istd: Int, depth: Int = 0): RunProps = chpCache[istd] ?: run {
            val parent = base[istd]?.takeIf { it != 0xFFF && it != istd && depth < 20 }
            val b = if (parent != null) chp(parent, depth + 1) else defaultRun
            val r = chpGrp[istd]?.let { applyChp(b, b, it) } ?: b
            chpCache[istd] = r
            r
        }

        /** [r] with the formatting of character style [istd] over that of the styles it is based on. */
        fun applyCharStyle(r: RunProps, istd: Int, depth: Int = 0): RunProps {
            if (depth > 20) return r
            val parent = base[istd]?.takeIf { it != 0xFFF && it != istd }
            val b = if (parent != null) applyCharStyle(r, parent, depth + 1) else r
            return chpGrp[istd]?.let { applyChp(b, b, it) } ?: b
        }

        fun pap(istd: Int, depth: Int = 0): PapState = papCache[istd] ?: run {
            val parent = base[istd]?.takeIf { it != 0xFFF && it != istd && depth < 20 }
            val b = if (parent != null) pap(parent, depth + 1) else PapState()
            val r = papGrp[istd]?.let { applyPap(b, it) } ?: b
            papCache[istd] = r
            r
        }
    }

    // ---------------------------------------------------------------- lists

    private inner class ListTables {
        inner class Lvl(val start: Int, val nfc: Int, val text: String, val follow: Int, val papx: ByteArray)

        private val byLsid = HashMap<Int, List<Lvl>>()
        private val lfoLsid = ArrayList<Int>()
        private val counters = HashMap<Int, IntArray>()

        init {
            try {
                readLst()
                readLfo()
            } catch (_: Exception) {
                // Damaged list tables: paragraphs are shown without labels.
            }
        }

        private fun readLst() {
            val (fc, lcb) = fcLcb(73)
            if (lcb <= 0) return
            val count = LE.u16(table, fc)
            var p = fc + 2
            val ids = ArrayList<Pair<Int, Int>>()
            repeat(count) {
                val lsid = LE.i32(table, p)
                val simple = LE.u8(table, p + 26) and 1 != 0
                ids.add(lsid to if (simple) 1 else 9)
                p += 28
            }
            for ((lsid, nLevels) in ids) {
                val levels = ArrayList<Lvl>()
                repeat(nLevels) {
                    val start = LE.i32(table, p)
                    val nfc = LE.u8(table, p + 4)
                    val follow = LE.u8(table, p + 15)
                    val cbChpx = LE.u8(table, p + 24)
                    val cbPapx = LE.u8(table, p + 25)
                    p += 28
                    val pap = table.copyOfRange(p.coerceAtMost(table.size), (p + cbPapx).coerceAtMost(table.size))
                    p += cbPapx + cbChpx
                    val cch = LE.u16(table, p)
                    val text = LE.utf16(table, p + 2, cch)
                    p += 2 + cch * 2
                    levels.add(Lvl(start, nfc, text, follow, pap))
                }
                byLsid[lsid] = levels
            }
        }

        private fun readLfo() {
            val (fc, lcb) = fcLcb(74)
            if (lcb <= 0) return
            val n = LE.i32(table, fc)
            for (i in 0 until n.coerceAtMost(10000)) lfoLsid.add(LE.i32(table, fc + 4 + i * 16))
        }

        fun level(ilfo: Int, ilvl: Int): Lvl? {
            val lsid = lfoLsid.getOrNull(ilfo - 1) ?: return null
            return byLsid[lsid]?.getOrNull(ilvl)
        }

        fun ref(ilfo: Int, ilvl: Int): WordListRef? = lfoLsid.getOrNull(ilfo - 1)?.let { WordListRef(it, ilfo, ilvl) }

        /** Every list, for writing the document in another format. */
        fun all(): Map<Int, List<WordListLevel>> = byLsid.mapValues { (_, levels) ->
            levels.map { l ->
                val bullet = l.nfc == 23
                val pap = applyPap(PapState(), l.papx).props
                WordListLevel(
                    start = l.start,
                    format = if (bullet) "bullet" else if (l.nfc == 255) "none" else NFC[l.nfc] ?: "decimal",
                    text = buildString {
                        for (ch in l.text) when {
                            bullet -> append(if (ch.code in 0xF000..0xF0FF) DocxParser.symbolChar(ch.code) else ch)
                            ch.code < 9 -> append('%').append(ch.code + 1)
                            else -> append(ch)
                        }
                    },
                    suffix = when (l.follow) {
                        1 -> "space"
                        2 -> "nothing"
                        else -> "tab"
                    },
                    indentLeftPt = pap.indentLeftPt,
                    firstLinePt = pap.firstLinePt,
                )
            }
        }

        fun label(ilfo: Int, ilvl: Int): String? {
            val lsid = lfoLsid.getOrNull(ilfo - 1) ?: return null
            val levels = byLsid[lsid] ?: return null
            val lvl = levels.getOrNull(ilvl) ?: return null
            val c = counters.getOrPut(lsid) { IntArray(9) { Int.MIN_VALUE } }
            c[ilvl] = if (c[ilvl] == Int.MIN_VALUE) lvl.start else c[ilvl] + 1
            for (k in ilvl + 1 until 9) c[k] = Int.MIN_VALUE
            val follow = when (lvl.follow) {
                1 -> " "
                2 -> ""
                else -> "\t"
            }
            if (lvl.nfc == 23) {
                return lvl.text.map { if (it.code in 0xF000..0xF0FF) DocxParser.symbolChar(it.code) else it }
                    .joinToString("") + follow
            }
            if (lvl.nfc == 255) return follow
            val sb = StringBuilder()
            for (ch in lvl.text) {
                if (ch.code < 9) {
                    val k = ch.code
                    val l = levels.getOrNull(k)
                    val v = if (c[k] == Int.MIN_VALUE) l?.start ?: 1 else c[k]
                    sb.append(Numbering.format(v, NFC[l?.nfc ?: 0] ?: "decimal"))
                } else {
                    sb.append(ch)
                }
            }
            return sb.toString() + follow
        }
    }

    // ---------------------------------------------------------------- section / page

    private fun readPage(): PageSetup {
        val (fc, lcb) = fcLcb(6)
        var page = PageSetup(612f, 792f, 72f, 72f, 90f, 90f)
        if (lcb < 16) return page
        val n = (lcb - 4) / 16
        val sed = fc + (n + 1) * 4 + (n - 1) * 12
        val fcSepx = LE.i32(table, sed + 2)
        if (fcSepx <= 0 || fcSepx + 2 > wd.size) return page
        val cb = LE.u16(wd, fcSepx)
        val g = wd.copyOfRange(fcSepx + 2, (fcSepx + 2 + cb).coerceAtMost(wd.size))
        sprms(g) { sprm, o, _ ->
            val v = LE.u16(g, o) / 20f
            page = when (sprm) {
                0xB017 -> page.copy(headerDistancePt = v)
                0xB018 -> page.copy(footerDistancePt = v)
                0xB01F -> page.copy(widthPt = v)
                0xB020 -> page.copy(heightPt = v)
                0xB021 -> page.copy(marginLeftPt = v)
                0xB022 -> page.copy(marginRightPt = v)
                0x9023 -> page.copy(marginTopPt = kotlin.math.abs(LE.i16(g, o)) / 20f)
                0x9024 -> page.copy(marginBottomPt = kotlin.math.abs(LE.i16(g, o)) / 20f)
                else -> page
            }
        }
        return page
    }

    // ---------------------------------------------------------------- pictures

    /** A picture in the text; [image] is null when only its size can be read. */
    private class Picture(val image: ImageData?, val widthPt: Float, val heightPt: Float, val shape: OfficeArt.Shape?) {
        /** How it is shown. */
        val look = shape?.let { OfficeArt.look(it, widthPt, heightPt) } ?: PictureLook.PLAIN

        fun inline() = image?.let { WordInline.Image(it, widthPt, heightPt, look) }
    }

    /** The theme Word 2007 and later keep in the file for themselves. */
    private val theme: Theme by lazy {
        val (fc, lcb) = if (LE.u16(wd, 152) > THEME) fcLcb(THEME) else 0 to 0
        val saved = if (fc >= 0 && lcb > 0 && lcb <= table.size - fc) SavedDiagram.theme(table.copyOfRange(fc, fc + lcb)) else null
        saved ?: Theme.DEFAULT
    }

    /** The SmartArt [picture] stands for; null for any other picture. */
    private fun diagram(picture: Picture): WordInline? {
        val shape = picture.shape?.takeIf { SavedDiagram.isDiagram(it) } ?: return null
        val diagram = SavedDiagram.read(shape, picture.widthPt * EMU_PER_PT, picture.heightPt * EMU_PER_PT, theme, copying = copying) ?: return null
        return WordInline.DiagramObject(diagram, picture.widthPt, picture.heightPt).also { it.preview = picture.inline() }
    }

    /** The object in storage [id] of the object pool, called [name] by its field, when it is a chart shown as itself. */
    private fun embeddedChart(id: Int, name: String): EmbeddedChart? {
        val storage = cf.root?.storage("ObjectPool")?.storage("_$id")
        // An object shown as an icon has only the icon to show.
        val shownAsIcon = storage?.stream("\u0003ObjInfo")?.let { LE.u16(it, 0) and 0x40 != 0 } == true
        return if (shownAsIcon) null else EmbeddedChart.of(storage, name)
    }

    private fun chart(source: EmbeddedChart, picture: Picture?): WordInline {
        val (w, h) = picture?.let { it.widthPt to it.heightPt }?.takeIf { it.first >= 1f && it.second >= 1f } ?: source.size ?: (CHART_WIDTH to CHART_HEIGHT)
        val preview = picture?.inline()
        val chart = source.chart(w, h) ?: if (preview != null) return preview else ChartParts.unsupported()
        return WordInline.ChartObject(chart, w, h).also {
            it.preview = preview
            if (copying) it.copy = { source.copy(w, h) }
        }
    }

    private fun picture(fc: Int): Picture? {
        val d = dataStream ?: return null
        if (fc < 0 || fc + 0x44 > d.size) return null
        val lcb = LE.i32(d, fc)
        val cbHeader = LE.u16(d, fc + 4)
        val mm = LE.i16(d, fc + 6)
        val dxaGoal = LE.i16(d, fc + 28)
        val dyaGoal = LE.i16(d, fc + 30)
        val mx = LE.u16(d, fc + 32).takeIf { it > 0 } ?: 1000
        val my = LE.u16(d, fc + 34).takeIf { it > 0 } ?: 1000
        val w = dxaGoal * mx / 1000f / 20f
        val h = dyaGoal * my / 1000f / 20f
        var p = fc + cbHeader
        val end = (fc + lcb).coerceAtMost(d.size)
        // Legacy Word PICF with MM_ISOTROPIC (7) or MM_ANISOTROPIC (8) stores a raw WMF directly.
        if ((mm == 7 || mm == 8) && p < end) {
            return Picture(ImageData(d.copyOfRange(p, end), "wmf"), w, h, null)
        }
        if (mm == 0x66) p += 1 + LE.u8(d, p)
        var guard = 0
        var shape: OfficeArt.Shape? = null
        while (p + 8 <= end && guard++ < 64) {
            val type = LE.u16(d, p + 2)
            val len = LE.i32(d, p + 4)
            if (type == 0xF004 && len in 0..end - p - 8) shape = OfficeArt.Shape(d, p + 8, p + 8 + len)
            if (type == 0xF007) {
                val cbName = LE.u8(d, p + 8 + 33)
                return Picture(Blip.decode(d, p + 8 + 36 + cbName), w, h, shape)
            }
            if (type in 0xF018..0xF117) {
                return Picture(Blip.decode(d, p), w, h, shape)
            }
            p += 8 + len.coerceAtLeast(0)
        }
        return Picture(null, w, h, shape)
    }

    /** What to show for shape [p], which is the picture of [source] when that is given. */
    private fun floating(p: DocDrawings.Placed, source: EmbeddedChart?, boxes: TextBoxes): WordInline? {
        if (p.drawn != null && source == null) {
            val layers = DocxShapes.layers(p.drawn).ifEmpty { return null }
            val drawing = DocxShapes.drawing(layers) { i, _ -> boxes.text(p.texts[i]) }
            val place = p.placement
            return WordInline.Floating(
                null, p.widthPt, p.heightPt, place.xPt, place.yPt, place.hRelative, place.vRelative, place.hAlign, place.vAlign, place.behindText,
                wrap = place.textWrap(), drawing = drawing, order = place.order.toLong(), inCell = place.inCell,
            ).also { f -> f.content = WordInline.DrawingObject(drawing, p.widthPt, p.heightPt).also { it.placement = place } }
        }
        val picture = Picture(p.image, p.widthPt, p.heightPt, p.shape)
        val content = source?.let { chart(it, picture) } ?: diagram(picture) ?: picture.inline() ?: return null
        val place = p.placement
        when (content) {
            is WordInline.Image -> content.placement = place
            is WordInline.ChartObject -> content.placement = place
            is WordInline.DiagramObject -> content.placement = place
            else -> Unit
        }
        return WordInline.Floating(
            (content as? WordInline.Image)?.image, p.widthPt, p.heightPt,
            place.xPt, place.yPt, place.hRelative, place.vRelative, place.hAlign, place.vAlign, place.behindText,
            (content as? WordInline.ChartObject)?.chart, (content as? WordInline.DiagramObject)?.diagram,
            (content as? WordInline.Image)?.look?.turn(place.textWrap(), p.widthPt, p.heightPt) ?: place.textWrap(), order = place.order.toLong(),
            look = (content as? WordInline.Image)?.look ?: PictureLook.PLAIN, inCell = place.inCell,
        ).also { it.content = content }
    }

    // ---------------------------------------------------------------- blocks

    /**
     * Reads the text from CP [from] to [to]. [noteRefs] maps the CPs of note references to their notes; inside a
     * note, [noteMark] is its mark (for the 0x02 character) and [noteBack] the bookmark of the text referring to it.
     */
    private inner class Builder(
        private val from: Int,
        private val to: Int,
        private val noteRefs: Map<Int, Pair<Notes, Int>>,
        private val noteMark: String? = null,
        private val noteBack: String? = null,
        private val comments: DocComments = DocComments(),
        /** The texts of shapes anchored in the text; null where there are no shapes, in text boxes themselves. */
        private val boxes: TextBoxes? = bodyBoxes,
    ) {
        private val out = ArrayList<WordBlock>()
        private val fieldStack = ArrayList<Field>()

        /** A field being read: its code, then (once [inResult]) the text it shows. */
        private inner class Field {
            val instr = StringBuilder()
            var inResult = false
            var link: LinkTarget? = null
            var pageField: FieldType? = null
            var emitted = false

            /** The chart embedded with the field, until it is shown. */
            var chart: EmbeddedChart? = null
        }
        private val rows = ArrayList<PendingRow>()
        private var cellBlocks = ArrayList<WordBlock>()
        private val rowCells = ArrayList<List<WordBlock>>()

        private inner class PendingRow(val cells: List<List<WordBlock>>, val ttp: ByteArray)

        fun build(): List<WordBlock> {
            var start = from
            for (i in from until to) {
                val c = text[i]
                if (c == '\r' || c == '\u0007') {
                    paragraph(start, i)
                    start = i + 1
                }
            }
            if (start < to) paragraph(start, to)
            flushTable()
            return out
        }

        private fun paragraph(start: Int, end: Int) {
            val markFc = if (end < fcs.size) fcs[end] else fcs.lastOrNull() ?: 0
            val run = find(papx, markFc)
            val grpprl = run?.grpprl ?: ByteArray(0)
            val state = applyPap(styles.pap(run?.istd ?: 0), grpprl)
            val inTable = state.inTable
            val outer = state.depth <= 1
            val isCellEnd = end < to && text[end] == '\u0007' && outer

            if (inTable && outer && state.ttp) {
                rows.add(PendingRow(ArrayList(rowCells), grpprl))
                rowCells.clear()
                cellBlocks = ArrayList()
                return
            }
            if (!inTable && rows.isNotEmpty()) flushTable()

            var props = state.props
            var label: String? = null
            if (state.ilfo > 0) {
                lists.level(state.ilfo, state.ilvl)?.let { lvl ->
                    // List indents sit between the style and direct formatting.
                    props = applyPap(PapState(styles.pap(run?.istd ?: 0).props), lvl.papx).props
                    props = applyPap(PapState(props), grpprl).props
                }
                label = lists.label(state.ilfo, state.ilvl)
            }
            val paras = inlines(start, end, styles.chp(run?.istd ?: 0), props, label)
            // Styles 1 to 9 are always the headings.
            run?.istd?.takeIf { it in 1..9 }?.let { level -> paras.forEach { it.heading = level } }
            if (label != null) paras.first().list = lists.ref(state.ilfo, state.ilvl)
            if (inTable) cellBlocks.addAll(paras) else out.addAll(paras)
            if (inTable && isCellEnd) {
                rowCells.add(cellBlocks)
                cellBlocks = ArrayList()
            }
        }

        /** The number of the embedded object the field separator at [i] stands for. */
        private fun objectAt(i: Int): Int? {
            val g = find(chpx, fcs[i])?.grpprl ?: return null
            var isObject = false
            var id: Int? = null
            sprms(g) { s, o, _ ->
                if (s == 0x080A) isObject = LE.u8(g, o) != 0
                if (s == 0x6A03) id = LE.i32(g, o)
            }
            return id.takeIf { isObject }
        }

        private fun runProps(i: Int, styleRun: RunProps): RunProps {
            val r = find(chpx, fcs[i]) ?: return styleRun
            return applyChp(styleRun, styleRun, r.grpprl)
        }

        private fun inlines(start: Int, end: Int, styleRun: RunProps, props0: ParagraphProps, label: String?): List<WordParagraph> {
            val parts = ArrayList<MutableList<WordInline>>()
            parts.add(ArrayList())
            val sb = StringBuilder()
            var cur: RunProps? = null
            val marks = ArrayList<String>()
            fun flush() {
                val c = cur
                if (sb.isNotEmpty() && c != null) parts.last().add(WordInline.Text(sb.toString(), c))
                sb.setLength(0)
            }
            for (i in start until end) {
                val c = text[i]
                val ref = noteRefs[i]
                if (ref != null && fieldStack.none { !it.inResult }) {
                    flush()
                    val (kind, n) = ref
                    val back = "_NoteRef${kind.tag}${kind.notes.size}"
                    marks.add(back)
                    val (mark, index) = kind.read(n, back)
                    val rp = runProps(i, styleRun).copy(link = LinkTarget.Bookmark("_Note${kind.tag}$index"))
                    parts.last().add(WordInline.NoteRef(mark, rp, if (kind.endnote) null else index))
                    // A mark the author typed is the text itself: it follows as ordinary text.
                    if (c == '\u0002') continue
                }
                when (c) {
                    '\u0013' -> { flush(); fieldStack.add(Field()); continue }
                    '\u0014' -> {
                        flush()
                        fieldStack.lastOrNull()?.let { f ->
                            f.inResult = true
                            val instr = f.instr.toString()
                            f.link = Hyperlinks.fieldLink(instr)
                            f.pageField = when (instr.trim().substringBefore(' ').uppercase()) {
                                "PAGE" -> FieldType.PAGE
                                "NUMPAGES", "SECTIONPAGES" -> FieldType.NUM_PAGES
                                else -> null
                            }
                            if (instr.trim().startsWith("EMBED", ignoreCase = true)) f.chart = objectAt(i)?.let { embeddedChart(it, instr) }
                        }
                        continue
                    }
                    '\u0015' -> {
                        flush()
                        fieldStack.removeLastOrNull()?.let { f ->
                            val pf = f.pageField
                            if (pf != null && !f.emitted) parts.last().add(WordInline.Field(pf, runProps(i, styleRun)))
                            // A chart whose picture is not found is shown in its line.
                            f.chart?.let { if (!runProps(i, styleRun).hidden) parts.last().add(chart(it, null)) }
                        }
                        continue
                    }
                }
                if (fieldStack.any { !it.inResult }) {
                    fieldStack.last().instr.append(c)
                    continue
                }
                val pageField = fieldStack.lastOrNull { it.pageField != null }
                if (pageField != null) {
                    if (!pageField.emitted) {
                        flush()
                        parts.last().add(WordInline.Field(pageField.pageField!!, runProps(i, styleRun)))
                        pageField.emitted = true
                    }
                    continue
                }
                val link = fieldStack.lastOrNull { it.link != null }?.link
                val activeComments = if (comments.ranges.isEmpty()) emptyList() else {
                    comments.ranges.mapNotNull { (s, e, idx) -> if (i in s until e) idx else null }
                }
                val rp = runProps(i, styleRun).let {
                    var r = if (link != null) it.copy(link = link) else it
                    if (activeComments.isNotEmpty()) r = r.copy(comments = activeComments)
                    r
                }
                if (rp.hidden) continue
                when (c) {
                    '\u000C' -> { flush(); parts.add(ArrayList()) }
                    '\u0001' -> {
                        flush()
                        val r = find(chpx, fcs[i])
                        var picFc = -1
                        if (r != null) sprms(r.grpprl) { s, o, _ -> if (s == 0x6A03) picFc = LE.i32(r.grpprl, o) }
                        val picture = if (picFc >= 0) picture(picFc) else null
                        val field = fieldStack.lastOrNull { it.chart != null }
                        val source = field?.chart
                        if (source != null) {
                            parts.last().add(chart(source, picture))
                            field.chart = null
                        } else {
                            picture?.let { diagram(it) ?: it.inline() }?.let { parts.last().add(it) }
                        }
                    }
                    '\u0002' -> if (!noteMark.isNullOrEmpty()) {
                        flush()
                        parts.last().add(WordInline.Text(noteMark, noteBack?.let { rp.copy(link = LinkTarget.Bookmark(it)) } ?: rp))
                    }
                    '\u0005' -> comments.points[i]?.let { ids ->
                        flush()
                        parts.last().add(WordInline.Text("\u00A0", rp.copy(comments = ids)))
                    }
                    '\u0008' -> if (boxes != null) for (p in drawings.at(i)) {
                        val field = fieldStack.lastOrNull { it.chart != null }
                        val shown = floating(p, field?.chart, boxes) ?: continue
                        field?.chart = null
                        flush()
                        parts.last().add(shown)
                    }
                    '\u0003', '\u0004' -> {}
                    else -> {
                        if (rp != cur) { flush(); cur = rp }
                        sb.append(
                            when (c) {
                                '\u000B' -> '\n'
                                '\u001E' -> '‑'
                                '\u001F' -> '­'
                                else -> if (c.code in 0xF000..0xF0FF) DocxParser.symbolChar(c.code) else c
                            },
                        )
                    }
                }
            }
            flush()
            comments.points[end]?.let { ids ->
                parts.last().add(WordInline.Text("\u00A0", styleRun.copy(comments = ids)))
            }
            val markRun = if (end < fcs.size) runProps(end, styleRun) else styleRun
            return parts.mapIndexed { k, inl ->
                var p = props0.copy(markRun = markRun)
                if (k > 0) p = p.copy(pageBreakBefore = true, spaceBeforePt = 0f)
                if (k < parts.size - 1) p = p.copy(spaceAfterPt = 0f)
                val lbl = if (k == 0) label else null
                WordParagraph(inl, p, lbl, if (lbl != null) markRun.copy(underline = false) else null, if (k == 0) marks else emptyList())
            }
        }

        private fun flushTable() {
            if (rows.isEmpty()) return
            // Grid: union of all cell boundaries.
            val rowDefs = rows.map { tableDef(it.ttp) }
            val positions = rowDefs.flatMap { it.centers }.sorted()
            val grid = ArrayList<Int>()
            for (p in positions) if (grid.isEmpty() || p - grid.last() > 3) grid.add(p)
            if (grid.size < 2) {
                grid.clear(); grid.add(0); grid.add(9000)
            }
            val gridWidths = (0 until grid.size - 1).map { (grid[it + 1] - grid[it]) / 20f }

            val wordRows = rows.mapIndexed { ri, row ->
                val def = rowDefs[ri]
                val cells = ArrayList<WordTableCell>()
                row.cells.forEachIndexed { ci, blocks ->
                    val left = def.centers.getOrNull(ci) ?: grid.first()
                    val right = def.centers.getOrNull(ci + 1) ?: grid.last()
                    val span = grid.count { it > left + 3 && it <= right + 3 }.coerceAtLeast(1)
                    val tc = def.cells.getOrNull(ci)
                    if (tc?.merged == true && cells.isNotEmpty()) {
                        val last = cells.removeAt(cells.size - 1)
                        cells.add(WordTableCell(last.blocks + blocks, last.gridSpan + span, last.vMerge, last.shading, last.borders, last.vAlign))
                        return@forEachIndexed
                    }
                    cells.add(
                        WordTableCell(
                            blocks = blocks,
                            gridSpan = span,
                            vMerge = when {
                                tc?.vRestart == true -> VMerge.RESTART
                                tc?.vMerge == true -> VMerge.CONTINUE
                                else -> VMerge.NONE
                            },
                            shading = def.shading.getOrNull(ci),
                            borders = tc?.borders ?: def.tableBorders,
                            vAlign = tc?.vAlign ?: VAlign.TOP,
                        ),
                    )
                }
                WordTableRow(cells, def.height?.let { kotlin.math.abs(it) }, def.height?.let { it < 0 } ?: false)
            }
            out.add(WordTable(wordRows, gridWidths, HAlign.LEFT, grid.first() / 20f))
            rows.clear()
        }
    }

    private class CellDef(val merged: Boolean, val vMerge: Boolean, val vRestart: Boolean, val vAlign: VAlign, val borders: Borders)

    private class TableDef(
        val centers: List<Int>,
        val cells: List<CellDef>,
        val shading: List<Int?>,
        val tableBorders: Borders,
        val height: Float?,
    )

    private fun brc80(g: ByteArray, o: Int): BorderLine? {
        val w = LE.u8(g, o)
        val type = LE.u8(g, o + 1)
        if (type == 0 || type == 0xFF) return null
        return BorderLine((w / 8f).coerceAtLeast(0.5f), ICO.getOrNull(LE.u8(g, o + 2)) ?: Colors.BLACK)
    }

    private fun tableDef(g: ByteArray): TableDef {
        var centers = emptyList<Int>()
        var cells = emptyList<CellDef>()
        val shading = ArrayList<Int?>()
        var tb = Borders()
        var insideH: BorderLine? = null
        var insideV: BorderLine? = null
        var height: Float? = null
        sprms(g) { sprm, o, len ->
            when (sprm) {
                0xD608 -> {
                    val itc = LE.u8(g, o + 2)
                    centers = (0..itc).map { LE.i16(g, o + 3 + it * 2) }
                    val tcStart = o + 3 + (itc + 1) * 2
                    cells = (0 until itc).map { k ->
                        val t = tcStart + k * 20
                        if (t + 20 > o + len) return@map CellDef(false, false, false, VAlign.TOP, Borders())
                        val grf = LE.u16(g, t)
                        CellDef(
                            merged = grf and 0x0002 != 0,
                            vMerge = grf and 0x0020 != 0,
                            vRestart = grf and 0x0040 != 0,
                            vAlign = when ((grf ushr 7) and 3) {
                                1 -> VAlign.CENTER
                                2 -> VAlign.BOTTOM
                                else -> VAlign.TOP
                            },
                            borders = Borders(brc80(g, t + 4), brc80(g, t + 8), brc80(g, t + 12), brc80(g, t + 16)),
                        )
                    }
                }
                0xD605 -> {
                    tb = Borders(brc80(g, o + 1), brc80(g, o + 5), brc80(g, o + 9), brc80(g, o + 13))
                    insideH = brc80(g, o + 17)
                    insideV = brc80(g, o + 21)
                }
                0xD612 -> {
                    shading.clear()
                    for (k in 0 until (len - 1) / 10) {
                        val s = o + 1 + k * 10
                        val auto = LE.u8(g, s + 7) == 0xFF
                        shading.add(if (auto) null else Colors.rgb(LE.u8(g, s + 4), LE.u8(g, s + 5), LE.u8(g, s + 6)))
                    }
                }
                0xD609 -> if (shading.isEmpty()) {
                    for (k in 0 until (len - 1) / 2) {
                        val back = (LE.u16(g, o + 1 + k * 2) ushr 5) and 0x1F
                        shading.add(if (back == 0) null else ICO.getOrNull(back))
                    }
                }
                0x9407 -> height = LE.i16(g, o) / 20f
            }
        }
        // Table borders fill in where a cell has none.
        val resolved = cells.mapIndexed { i, c ->
            CellDef(
                c.merged, c.vMerge, c.vRestart, c.vAlign,
                Borders(
                    c.borders.top ?: tb.top ?: insideH,
                    c.borders.left ?: if (i == 0) tb.left else insideV,
                    c.borders.bottom ?: tb.bottom ?: insideH,
                    c.borders.right ?: if (i == cells.size - 1) tb.right else insideV,
                ),
            )
        }
        return TableDef(centers, resolved, shading, tb, height)
    }

    companion object {
        /** Size of an embedded chart that has none, in points. */
        private const val CHART_WIDTH = 432f
        private const val CHART_HEIGHT = 252f
        private const val EMU_PER_PT = 12700f

        /** The place of the theme among those the header tells of. */
        private const val THEME = 181

        /** The sizes of what goes with each text of a text box, and with each part of one. */
        private const val FTXBXS = 22
        private const val TBKD = 6

        val ICO: List<Int?> = listOf(
            null, 0x000000, 0x0000FF, 0x00FFFF, 0x00FF00, 0xFF00FF, 0xFF0000, 0xFFFF00, 0xFFFFFF,
            0x000080, 0x008080, 0x008000, 0x800080, 0x800000, 0x808000, 0x808080, 0xC0C0C0,
        ).map { it?.let { c -> c or 0xFF000000.toInt() } }

        val NFC = mapOf(
            0 to "decimal", 1 to "upperRoman", 2 to "lowerRoman", 3 to "upperLetter", 4 to "lowerLetter",
            5 to "ordinal", 22 to "decimalZero",
        )
    }
}

/** Decodes OfficeArt BLIP records (PNG, JPEG, DIB, EMF, WMF). */
internal object Blip {
    fun decode(d: ByteArray, p: Int): ImageData? {
        if (p + 8 > d.size) return null
        val inst = LE.u16(d, p) ushr 4
        val type = LE.u16(d, p + 2)
        val len = LE.i32(d, p + 4)
        val end = (p + 8 + len).coerceAtMost(d.size)
        fun slice(skip: Int) = if (p + 8 + skip < end) d.copyOfRange(p + 8 + skip, end) else null
        return when (type) {
            0xF01A -> metafile(d, p + 8, end, extraUid = inst == 0x3D5)?.let { ImageData(it, "emf") }
            0xF01B -> metafile(d, p + 8, end, extraUid = inst == 0x217)?.let { ImageData(it, "wmf") }
            0xF01D, 0xF02A -> slice(if (inst == 0x46B || inst == 0x6E3) 33 else 17)?.let { ImageData(it, "jpeg") }
            0xF01E -> slice(if (inst == 0x6E1) 33 else 17)?.let { ImageData(it, "png") }
            0xF01F -> slice(if (inst == 0x7A9) 33 else 17)?.let { MetafileUtil.dibToBmp(it)?.let { bmp -> ImageData(bmp, "bmp") } }
            else -> null
        }
    }

    /** Extracts (and inflates when compressed) an OfficeArtBlipEMF / OfficeArtBlipWMF payload. */
    private fun metafile(d: ByteArray, body: Int, end: Int, extraUid: Boolean): ByteArray? {
        val hdr = body + if (extraUid) 32 else 16
        if (hdr + 34 > end) return null
        val uncompressedSize = LE.i32(d, hdr)
        val cbSave = LE.i32(d, hdr + 28)
        val compression = LE.u8(d, hdr + 32)
        val dataStart = hdr + 34
        val dataLen = minOf(cbSave.coerceAtLeast(0), end - dataStart)
        if (dataLen <= 0) return null
        if (compression == 0xFE) return d.copyOfRange(dataStart, dataStart + dataLen)
        if (compression != 0x00) return null
        val maxOut = uncompressedSize.coerceIn(1, 32 shl 20)
        val inf = Inflater()
        return try {
            inf.setInput(d, dataStart, dataLen)
            val out = ByteArrayOutputStream(minOf(maxOut, 65536))
            val buf = ByteArray(8192)
            while (!inf.finished() && out.size() < maxOut) {
                val n = inf.inflate(buf)
                if (n <= 0) break
                out.write(buf, 0, n)
            }
            out.toByteArray().takeIf { it.isNotEmpty() }
        } catch (_: Exception) {
            null
        } finally {
            inf.end()
        }
    }
}
