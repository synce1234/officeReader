package com.officeviewer.internal.docx

import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.docx.DocxTextPatcher.W_NS
import com.officeviewer.internal.edit.WordList
import com.officeviewer.internal.edit.XmlDom
import org.w3c.dom.Element

/** One change to `styles.xml` or `numbering.xml`: finds the styles and lists paragraphs need, and adds those missing. */
internal class DocxStructure(pkg: OpcPackage, main: String) : DocxParts(pkg, main) {

    // ------------------------------------------------------------------ styles

    /** Id of the style "heading [level]"; the file's own when it has one, else one like Word's is added. */
    fun heading(level: Int): String {
        val part = pkg.relByType(main, "/styles")
            ?: create("styles", STYLES_REL, STYLES_TYPE, """<w:styles xmlns:w="$W_NS">$NORMAL</w:styles>""")
        val root = doc(part)!!.documentElement
        val styles = XmlDom.childElements(root, "style")
        styles.firstOrNull { attr(it, "type") != "character" && nameOf(it).equals("heading $level", ignoreCase = true) }
            ?.let { return attr(it, "styleId") }
        val used = styles.mapTo(HashSet()) { attr(it, "styleId") }
        val id = generateSequence(0) { it + 1 }.map { "Heading$level" + if (it == 0) "" else "_$it" }.first { it !in used }
        val normal = styles.firstOrNull { attr(it, "type").let { t -> t == "paragraph" || t.isEmpty() } && attr(it, "default").let { d -> d == "1" || d == "true" } }
            ?.let { attr(it, "styleId") }
        val based = normal?.let { """<w:basedOn w:val="${xml(it)}"/><w:next w:val="${xml(it)}"/>""" }.orEmpty()
        val font = if (pkg.relByType(main, "/theme") == null) "" else
            """<w:rFonts w:asciiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia" w:hAnsiTheme="majorHAnsi" w:cstheme="majorBidi"/>"""
        val size = HEADING_SIZES[level - 1]
        val made = elements(
            root,
            """<w:style w:type="paragraph" w:styleId="$id"><w:name w:val="heading $level"/>$based<w:uiPriority w:val="9"/><w:qFormat/>""" +
                """<w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="${if (level == 1) 240 else 40}" w:after="0"/>""" +
                """<w:outlineLvl w:val="${level - 1}"/></w:pPr>""" +
                """<w:rPr>$font<w:b/><w:bCs/><w:color w:val="${if (level == 3) "1F3763" else "2F5496"}"/><w:sz w:val="$size"/><w:szCs w:val="$size"/></w:rPr></w:style>""",
        )
        made.forEach { root.appendChild(it) }
        changed(part)
        return id
    }

    private fun nameOf(style: Element) = XmlDom.firstChild(style, "name")?.let { attr(it, "val") }.orEmpty()

    // ------------------------------------------------------------------ lists

    private val numberingPart: String by lazy {
        pkg.relByType(main, "/numbering") ?: create("numbering", NUMBERING_REL, NUMBERING_TYPE, """<w:numbering xmlns:w="$W_NS"/>""")
    }

    private val numbering: Element by lazy { doc(numberingPart)!!.documentElement }

    /** A list of [kind] for a paragraph that is in none: any bulleted list will do, but numbers start anew. */
    fun newList(kind: WordList): Int {
        val nums = XmlDom.childElements(numbering, "num")
        val abstract = XmlDom.childElements(numbering, "abstractNum").firstOrNull { isPlain(it, kind) }?.let { attr(it, "abstractNumId") }
            ?: addAbstract(kind)
        if (kind == WordList.BULLET) {
            nums.firstOrNull { abstractOf(it) == abstract && XmlDom.firstChild(it, "lvlOverride") == null }
                ?.let { n -> attr(n, "numId").toIntOrNull()?.takeIf { it > 0 }?.let { return it } }
        }
        val id = (nums.mapNotNull { attr(it, "numId").toIntOrNull() }.maxOrNull() ?: 0).coerceAtLeast(0) + 1
        val restart = if (kind == WordList.BULLET) "" else
            (0..8).joinToString("") { """<w:lvlOverride w:ilvl="$it"><w:startOverride w:val="1"/></w:lvlOverride>""" }
        insert("""<w:num w:numId="$id"><w:abstractNumId w:val="$abstract"/>$restart</w:num>""", before = setOf("numIdMacAtCleanup"))
        return id
    }

    private fun abstractOf(num: Element) = XmlDom.firstChild(num, "abstractNumId")?.let { attr(it, "val") }

    /** Whether [abstract] is a list as the toolbar makes one: all levels, "1." or a bullet first, and tied to no style. */
    private fun isPlain(abstract: Element, kind: WordList): Boolean {
        if (XmlDom.firstChild(abstract, "numStyleLink") != null || XmlDom.firstChild(abstract, "styleLink") != null) return false
        val levels = XmlDom.childElements(abstract, "lvl")
        if (levels.size < 9 || levels.any { XmlDom.firstChild(it, "pStyle") != null }) return false
        val first = levels.firstOrNull { attr(it, "ilvl") == "0" } ?: return false
        fun value(name: String) = XmlDom.firstChild(first, name)?.let { attr(it, "val") }
        return when (kind) {
            WordList.BULLET -> value("numFmt") == "bullet" && XmlDom.firstChild(first, "lvlPicBulletId") == null
            WordList.NUMBER -> value("numFmt") == "decimal" && value("lvlText") == "%1."
        }
    }

    private fun addAbstract(kind: WordList): String {
        val id = (XmlDom.childElements(numbering, "abstractNum").mapNotNull { attr(it, "abstractNumId").toIntOrNull() }.maxOrNull() ?: -1) + 1
        val levels = (0..8).joinToString("") { i ->
            val (format, text, font) = when (kind) {
                WordList.BULLET -> BULLETS[i % 3]
                WordList.NUMBER -> Triple(NUMBERS[i % 3], "%${i + 1}.", null)
            }
            """<w:lvl w:ilvl="$i"><w:start w:val="1"/><w:numFmt w:val="$format"/><w:lvlText w:val="$text"/>""" +
                """<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr>""" +
                (font?.let { """<w:rPr><w:rFonts w:ascii="$it" w:hAnsi="$it" w:hint="default"/></w:rPr>""" }.orEmpty()) + "</w:lvl>"
        }
        insert(
            """<w:abstractNum w:abstractNumId="$id"><w:multiLevelType w:val="hybridMultilevel"/>$levels</w:abstractNum>""",
            before = setOf("num", "numIdMacAtCleanup"),
        )
        return id.toString()
    }

    /** Adds [xml] to numbering.xml, ahead of the first element named in [before], as the schema's order asks. */
    private fun insert(xml: String, before: Set<String>) {
        val next = XmlDom.childElements(numbering).firstOrNull { XmlDom.localNameOf(it) in before }
        for (e in elements(numbering, xml)) numbering.insertBefore(e, next)
        changed(numberingPart)
    }

    private fun attr(e: Element, name: String): String = e.getAttributeNS(W_NS, name)

    private fun xml(s: String) = s.replace("&", "&amp;").replace("<", "&lt;").replace("\"", "&quot;")

    private companion object {
        const val STYLES_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"
        const val STYLES_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"
        const val NUMBERING_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering"
        const val NUMBERING_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"
        const val NORMAL = """<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>"""

        /** In half-points: 16, 13 and 12 points. */
        val HEADING_SIZES = intArrayOf(32, 26, 24)
        val NUMBERS = arrayOf("decimal", "lowerLetter", "lowerRoman")
        val BULLETS = arrayOf(
            Triple("bullet", "\uF0B7", "Symbol"),
            Triple("bullet", "o", "Courier New"),
            Triple("bullet", "\uF0A7", "Wingdings"),
        )
    }
}
