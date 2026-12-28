package com.officeviewer.internal.xml

import org.xmlpull.v1.XmlPullParser
import org.xmlpull.v1.XmlPullParserFactory
import java.io.InputStream

/** A small, namespace-aware DOM. Element and attribute lookups use local names. */
class XElement(val ns: String, val name: String) {
    private var attrNs: Array<String> = EMPTY
    private var attrNames: Array<String> = EMPTY
    private var attrValues: Array<String> = EMPTY
    val children: MutableList<XElement> = ArrayList(0)
    var text: String = ""
        internal set

    /** While editing: identifies the paragraph this element was read from; -1 for none. */
    internal var editId: Int = -1

    internal fun setAttributes(ns: Array<String>, names: Array<String>, values: Array<String>) {
        attrNs = ns; attrNames = names; attrValues = values
    }

    /** Attribute by local name; prefers one without a namespace, then any but the relationships one. */
    fun attr(local: String): String? {
        var fallback: String? = null
        for (i in attrNames.indices) {
            if (attrNames[i] != local) continue
            val n = attrNs[i]
            if (n.isEmpty()) return attrValues[i]
            if (!n.endsWith("/relationships") && fallback == null) fallback = attrValues[i]
        }
        if (fallback != null) return fallback
        for (i in attrNames.indices) if (attrNames[i] == local) return attrValues[i]
        return null
    }

    /** Attribute in the officeDocument relationships namespace, such as r:id or r:embed. */
    fun relAttr(local: String): String? {
        for (i in attrNames.indices) {
            if (attrNames[i] == local && attrNs[i].endsWith("/relationships")) return attrValues[i]
        }
        return null
    }

    fun child(local: String): XElement? {
        for (c in children) if (c.name == local) return c
        return null
    }

    fun children(local: String): List<XElement> = children.filter { it.name == local }

    /** Follows a path of local names, e.g. path("spPr", "xfrm", "off"). */
    fun path(vararg names: String): XElement? {
        var e: XElement? = this
        for (n in names) e = e?.child(n) ?: return null
        return e
    }

    /** All descendants with the given local name, depth first. */
    fun descendants(local: String): List<XElement> {
        val out = ArrayList<XElement>()
        fun walk(e: XElement) {
            for (c in e.children) {
                if (c.name == local) out.add(c)
                walk(c)
            }
        }
        walk(this)
        return out
    }

    fun intAttr(local: String): Int? = attr(local)?.trim()?.let { it.toIntOrNull() ?: it.toDoubleOrNull()?.toInt() }
    fun floatAttr(local: String): Float? = attr(local)?.trim()?.toFloatOrNull()

    /** OOXML boolean: absent attribute on a present element means true. */
    fun boolVal(local: String = "val"): Boolean {
        val v = attr(local) ?: return true
        return v == "1" || v.equals("true", true) || v.equals("on", true)
    }

    /** Writes all there is in the element to [out], but nothing of the descendants named [without], so that equal ones can be told. */
    internal fun describe(out: StringBuilder, without: String) {
        out.append('<').append(name)
        for (i in attrNames.indices) out.append(' ').append(attrNames[i]).append('=').append(attrValues[i]).append('"')
        out.append('>').append(text)
        for (c in children) if (c.name == without) out.append(c.name) else c.describe(out, without)
        out.append("</>")
    }

    override fun toString(): String = "<$name>"

    companion object {
        private val EMPTY = emptyArray<String>()
    }
}

object Xml {
    private val factory: XmlPullParserFactory by lazy {
        XmlPullParserFactory.newInstance().apply { isNamespaceAware = true }
    }

    fun newParser(input: InputStream): XmlPullParser {
        val p = factory.newPullParser()
        p.setInput(input, null)
        return p
    }

    /** Prefixes Office gives the namespaces of its newer charts. */
    private val CHART_EX = setOf("cx") + (1..8).map { "cx$it" }

    /** Markup-compatibility namespaces whose Choice branches we can read. */
    internal val understood = setOf("wps", "wpg", "wpc", "wp14", "w14", "w15", "a14", "p14", "p15", "v", "o") + CHART_EX

    fun parse(input: InputStream): XElement {
        val p = newParser(input)
        val stack = ArrayList<XElement>()
        val texts = ArrayList<StringBuilder?>()
        var root: XElement? = null
        var event = p.eventType
        while (event != XmlPullParser.END_DOCUMENT) {
            when (event) {
                XmlPullParser.START_TAG -> {
                    val e = XElement(p.namespace ?: "", p.name)
                    val n = p.attributeCount
                    if (n > 0) {
                        e.setAttributes(
                            Array(n) { p.getAttributeNamespace(it) ?: "" },
                            Array(n) { p.getAttributeName(it) },
                            Array(n) { p.getAttributeValue(it) },
                        )
                    }
                    if (stack.isEmpty()) root = e else stack.last().children.add(e)
                    stack.add(e)
                    texts.add(null)
                }
                XmlPullParser.TEXT -> {
                    if (stack.isNotEmpty()) {
                        val i = texts.size - 1
                        val sb = texts[i] ?: StringBuilder().also { texts[i] = it }
                        sb.append(p.text)
                    }
                }
                XmlPullParser.END_TAG -> {
                    val e = stack.removeAt(stack.size - 1)
                    val sb = texts.removeAt(texts.size - 1)
                    if (e.children.isEmpty() && sb != null) e.text = sb.toString()
                    if (e.name == "AlternateContent" && stack.isNotEmpty()) {
                        val parent = stack.last()
                        parent.children.removeAt(parent.children.size - 1)
                        parent.children.addAll(resolveAlternate(e))
                    }
                }
            }
            event = p.next()
        }
        return root ?: XElement("", "empty")
    }

    /** The element whose start tag [p] is on, read whole; [p] is left on its end tag. */
    fun element(p: XmlPullParser): XElement {
        val e = XElement(p.namespace ?: "", p.name)
        val n = p.attributeCount
        if (n > 0) {
            e.setAttributes(
                Array(n) { p.getAttributeNamespace(it) ?: "" },
                Array(n) { p.getAttributeName(it) },
                Array(n) { p.getAttributeValue(it) },
            )
        }
        var text: StringBuilder? = null
        while (true) {
            when (p.next()) {
                XmlPullParser.START_TAG -> e.children.add(element(p))
                XmlPullParser.TEXT -> (text ?: StringBuilder().also { text = it }).append(p.text)
                XmlPullParser.END_TAG, XmlPullParser.END_DOCUMENT -> {
                    if (e.children.isEmpty() && text != null) e.text = text.toString()
                    return e
                }
            }
        }
    }

    /** The children of the branch of an `mc:AlternateContent` that is read. */
    internal fun resolveAlternate(e: XElement): List<XElement> {
        for (c in e.children) {
            if (c.name == "Choice") {
                val req = c.attr("Requires")?.split(' ')?.filter { it.isNotBlank() } ?: emptyList()
                if (req.all { it in understood }) {
                    // Office saves a picture of a new kind of chart next to it, for when it cannot be drawn.
                    if (req.any { it in CHART_EX }) keepFallback(e, c)
                    return c.children
                }
            }
        }
        return e.child("Fallback")?.children ?: emptyList()
    }

    private fun keepFallback(alternate: XElement, choice: XElement) {
        val fallback = alternate.child("Fallback")?.children?.takeIf { it.isNotEmpty() } ?: return
        val chart = choice.children.singleOrNull() ?: return
        if (chart.child(CHART_FALLBACK) == null) chart.children.add(XElement("", CHART_FALLBACK).also { it.children.addAll(fallback) })
    }

    /** Child given to what holds a chart of Office 2016 and later: what the file has for older versions to show. */
    const val CHART_FALLBACK = "chartFallback"
}
