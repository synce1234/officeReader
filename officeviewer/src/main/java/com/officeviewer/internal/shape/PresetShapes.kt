package com.officeviewer.internal.shape

import com.officeviewer.model.GeomPath
import com.officeviewer.model.PathCommand

/** The shapes DrawingML has names for, as the standard defines them. */
internal object PresetShapes {
    private class Definition(val adjust: List<Pair<String, String>>, val guides: List<Pair<String, String>>, val paths: List<String>)

    /** The definitions as they are in the file, by name; each is taken apart when first used. */
    private val lines: Map<String, String> by lazy {
        val stream = PresetShapes::class.java.getResourceAsStream("/com/officeviewer/preset_shapes.txt") ?: return@lazy emptyMap()
        stream.bufferedReader(Charsets.US_ASCII).useLines { all ->
            all.filter { it.isNotEmpty() && it[0] != '#' }.associateBy { it.substringBefore('\t') }
        }
    }
    private val definitions = HashMap<String, Definition>()

    val names: Set<String> get() = lines.keys

    private fun definition(name: String): Definition? = synchronized(definitions) {
        definitions[name] ?: lines[name]?.let { line ->
            val (_, adjust, guides, paths) = line.split('\t')
            fun pairs(s: String) = if (s.isEmpty()) emptyList() else s.split(';').map { it.substringBefore('=') to it.substringAfter('=') }
            Definition(pairs(adjust), pairs(guides), paths.split('|')).also { definitions[name] = it }
        }
    }

    /** The paths of the shape [name] of [w] by [h] with the values [adjust] in place of the usual ones; null for a name that is not known. */
    fun paths(name: String, adjust: Map<String, Float>, w: Float, h: Float): List<GeomPath>? {
        val d = definition(name) ?: return null
        val guides = ShapeGuides(w.toDouble(), h.toDouble())
        for ((key, usual) in d.adjust) guides.add(key, adjust[key]?.toString() ?: usual)
        for ((key, formula) in d.guides) guides.add(key, formula)
        return d.paths.map { path(it, guides, w, h) }
    }

    private fun path(text: String, guides: ShapeGuides, w: Float, h: Float): GeomPath {
        val parts = text.split(',')
        val (width, height, fill, stroke) = parts[0].split(' ')
        val commands = parts.drop(1).map { part ->
            val words = part.split(' ')
            fun v(i: Int) = guides[words[i]].toFloat()
            when (words[0]) {
                "M" -> PathCommand.MoveTo(v(1), v(2))
                "L" -> PathCommand.LineTo(v(1), v(2))
                "C" -> PathCommand.CubicTo(v(1), v(2), v(3), v(4), v(5), v(6))
                "Q" -> PathCommand.QuadTo(v(1), v(2), v(3), v(4))
                "A" -> PathCommand.ArcTo(v(1), v(2), v(3) / 60000f, v(4) / 60000f)
                else -> PathCommand.Close
            }
        }
        return GeomPath(width.toFloatOrNull() ?: w, height.toFloatOrNull() ?: h, commands, fill != "none", stroke != "false" && stroke != "0", shade(fill))
    }

    /** How much lighter (above 0) or darker a path with the fill [mode] is than the shape. */
    fun shade(mode: String?): Float = when (mode) {
        "lighten" -> 0.4f
        "lightenLess" -> 0.2f
        "darkenLess" -> -0.2f
        "darken" -> -0.4f
        else -> 0f
    }

    fun mode(shade: Float): String? = listOf("lighten", "lightenLess", "darkenLess", "darken").firstOrNull { shade(it) == shade }
}
