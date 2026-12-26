package com.officeviewer.internal.docx

import com.officeviewer.internal.xml.XElement

internal class StyleDef(val id: String, val type: String, val basedOn: String?, val el: XElement)

/** styles.xml: document defaults and the style inheritance chains. */
internal class Styles(root: XElement?) {
    private val byId = HashMap<String, StyleDef>()
    val docRPr: XElement? = root?.path("docDefaults", "rPrDefault", "rPr")
    val docPPr: XElement? = root?.path("docDefaults", "pPrDefault", "pPr")
    var defaultPara: String? = null
        private set
    var defaultTable: String? = null
        private set

    init {
        root?.children("style")?.forEach { s ->
            val id = s.attr("styleId") ?: return@forEach
            val type = s.attr("type") ?: "paragraph"
            byId[id] = StyleDef(id, type, s.child("basedOn")?.attr("val"), s)
            if (s.attr("default") == "1" || s.attr("default") == "true") {
                when (type) {
                    "paragraph" -> defaultPara = id
                    "table" -> defaultTable = id
                }
            }
        }
    }

    /** Name of a style in lower case. */
    fun name(id: String?): String? = title(id)?.lowercase()

    /** The name of style [id] as the file writes it. */
    fun title(id: String?): String? = byId[id]?.el?.child("name")?.attr("val")

    fun named(name: String): String? = byId.values.firstOrNull { it.type == "paragraph" && name(it.id) == name }?.id

    /** The style a paragraph after one with style [id] takes. */
    fun next(id: String?): String? = byId[id]?.el?.child("next")?.attr("val")?.takeIf { it in byId }

    /** The style and its ancestors, root first. */
    fun chain(id: String?): List<StyleDef> {
        val out = ArrayList<StyleDef>()
        var cur = id?.let { byId[it] }
        while (cur != null && out.size < 32 && out.none { it.id == cur!!.id }) {
            out.add(cur)
            cur = cur.basedOn?.let { byId[it] }
        }
        out.reverse()
        return out
    }
}

/** numbering.xml: list levels and the running counters used to build list labels. */
internal class Numbering(root: XElement?) {
    class Level(
        val numFmt: String,
        val lvlText: String,
        val start: Int,
        val pPr: XElement?,
        val rPr: XElement?,
        val suff: String,
    )

    private class Num(val abstractId: Int, val levelOverrides: Map<Int, Level>, val startOverrides: Map<Int, Int>)

    private val abstracts = HashMap<Int, Map<Int, Level>>()
    private val nums = HashMap<Int, Num>()
    private val counters = HashMap<String, IntArray>()

    init {
        root?.children("abstractNum")?.forEach { a ->
            val id = a.intAttr("abstractNumId") ?: return@forEach
            abstracts[id] = levels(a)
        }
        root?.children("num")?.forEach { n ->
            val id = n.intAttr("numId") ?: return@forEach
            val abs = n.child("abstractNumId")?.intAttr("val") ?: return@forEach
            val lvl = HashMap<Int, Level>()
            val starts = HashMap<Int, Int>()
            n.children("lvlOverride").forEach { o ->
                val il = o.intAttr("ilvl") ?: return@forEach
                o.child("startOverride")?.intAttr("val")?.let { starts[il] = it }
                o.child("lvl")?.let { l -> lvl[il] = parseLevel(l) }
            }
            nums[id] = Num(abs, lvl, starts)
        }
    }

    private fun levels(a: XElement): Map<Int, Level> {
        val out = HashMap<Int, Level>()
        a.children("lvl").forEach { l ->
            val il = l.intAttr("ilvl") ?: return@forEach
            out[il] = parseLevel(l)
        }
        return out
    }

    private fun parseLevel(l: XElement) = Level(
        numFmt = l.child("numFmt")?.attr("val") ?: "decimal",
        lvlText = l.child("lvlText")?.attr("val") ?: "",
        start = l.child("start")?.intAttr("val") ?: 1,
        pPr = l.child("pPr"),
        rPr = l.child("rPr"),
        suff = l.child("suff")?.attr("val") ?: "tab",
    )

    fun level(numId: Int, ilvl: Int): Level? {
        val n = nums[numId] ?: return null
        return n.levelOverrides[ilvl] ?: abstracts[n.abstractId]?.get(ilvl)
    }

    /** Advances the counter for this list level and returns its label. */
    fun nextLabel(numId: Int, ilvl: Int): String? {
        val n = nums[numId] ?: return null
        val lvl = level(numId, ilvl) ?: return null
        // Lists that restart numbering keep their own counters; others share the abstract list's.
        val key = if (n.startOverrides.isNotEmpty()) "n$numId" else "a${n.abstractId}"
        val c = counters.getOrPut(key) { IntArray(9) { UNSET } }
        val il = ilvl.coerceIn(0, 8)
        c[il] = if (c[il] == UNSET) startOf(numId, n, il) else c[il] + 1
        for (i in il + 1 until 9) c[i] = UNSET
        if (lvl.numFmt == "none") return ""
        if (lvl.numFmt == "bullet") return bullet(lvl.lvlText)

        val sb = StringBuilder()
        var i = 0
        val t = lvl.lvlText
        while (i < t.length) {
            val ch = t[i]
            if (ch == '%' && i + 1 < t.length && t[i + 1].isDigit()) {
                val ref = t[i + 1] - '1'
                if (ref in 0..8) {
                    val v = if (c[ref] == UNSET) startOf(numId, n, ref) else c[ref]
                    val fmt = if (ref == il) lvl.numFmt else level(numId, ref)?.numFmt ?: "decimal"
                    sb.append(format(v, fmt))
                }
                i += 2
            } else {
                sb.append(ch)
                i++
            }
        }
        return sb.toString()
    }

    private fun startOf(numId: Int, n: Num, il: Int): Int = n.startOverrides[il] ?: level(numId, il)?.start ?: 1

    private fun bullet(text: String): String =
        text.map { ch -> if (ch.code in 0xF000..0xF0FF) DocxParser.symbolChar(ch.code) else ch }.joinToString("")

    companion object {
        private const val UNSET = Int.MIN_VALUE

        fun format(v: Int, fmt: String): String = when (fmt) {
            "decimalZero" -> if (v < 10) "0$v" else v.toString()
            "upperRoman" -> roman(v)
            "lowerRoman" -> roman(v).lowercase()
            "upperLetter" -> letter(v)
            "lowerLetter" -> letter(v).lowercase()
            "ordinal" -> "$v" + when {
                v % 100 in 11..13 -> "th"
                v % 10 == 1 -> "st"
                v % 10 == 2 -> "nd"
                v % 10 == 3 -> "rd"
                else -> "th"
            }
            else -> v.toString()
        }

        fun roman(n0: Int): String {
            if (n0 <= 0 || n0 >= 4000) return n0.toString()
            var n = n0
            val vals = intArrayOf(1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1)
            val syms = arrayOf("M", "CM", "D", "CD", "C", "XC", "L", "XL", "X", "IX", "V", "IV", "I")
            val sb = StringBuilder()
            for (i in vals.indices) while (n >= vals[i]) {
                sb.append(syms[i])
                n -= vals[i]
            }
            return sb.toString()
        }

        /** Word letters: A..Z, then AA..ZZ, AAA... */
        fun letter(n: Int): String {
            if (n <= 0) return n.toString()
            val ch = 'A' + (n - 1) % 26
            return ch.toString().repeat((n - 1) / 26 + 1)
        }
    }
}
