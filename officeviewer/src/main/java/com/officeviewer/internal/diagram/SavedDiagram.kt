package com.officeviewer.internal.diagram

import com.officeviewer.internal.ColorResolver
import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.Theme
import com.officeviewer.internal.pptx.PptxParser
import com.officeviewer.internal.xml.XElement
import com.officeviewer.model.Diagram
import java.io.File
import kotlin.math.abs

/** Space around the frame of a SmartArt, in EMU, that its picture also shows: what sticks out of it, such as shadows. */
internal class DiagramMargins(val left: Float, val top: Float, val right: Float, val bottom: Float) {
    companion object {
        val NONE = DiagramMargins(0f, 0f, 0f, 0f)
    }
}

/**
 * SmartArt in a DOC, XLS or PPT file. Their formats have none: Office leaves a picture of it, and with the picture's
 * shape an Office package to make it SmartArt again (MS-OI29500 3.1.4, "DrawingML Persistence Part").
 */
internal object SavedDiagram {
    private const val EMU_PER_TWIP = 635f

    /** By how much the picture and the SmartArt may differ in size: when it is more, the picture was changed later. */
    private const val TOLERANCE = 0.03f

    /**
     * The SmartArt kept with [shape], whose picture measures [width] by [height] EMU with its corner at ([x], [y]),
     * drawn over the whole of the picture; null when there is none or only the picture can show it. [stretches] is for
     * pictures that change their size with the cells under them, and what they show with it. With [copying] it can be
     * written into another document.
     */
    fun read(
        shape: OfficeArt.Shape,
        width: Float,
        height: Float,
        theme: Theme,
        clrMap: Map<String, String> = ColorResolver.DEFAULT_MAP,
        x: Float = 0f,
        y: Float = 0f,
        stretches: Boolean = false,
        copying: Boolean = false,
    ): Diagram? {
        val bytes = shape.savedPackage?.takeIf { holdsDiagram(it) } ?: return null
        return inPackage(bytes) { pkg ->
            val part = pkg.relByType("", "/graphicFrameDoc") ?: pkg.relByType("", "/shapeXml") ?: return@inPackage null
            val root = pkg.xml(part) ?: return@inPackage null
            val relIds = root.descendants("relIds").firstOrNull() ?: return@inPackage null
            val notes = pkg.xml(pkg.relByType("", "/downRev"))
            var margins = margins(root, notes)
            val size = size(root, notes)
            if (size != null && !stretches) {
                fun same(a: Float, b: Float) = abs(a - b) <= b * TOLERANCE
                if (!same(width, size.first + margins.left + margins.right) || !same(height, size.second + margins.top + margins.bottom)) {
                    if (!same(width, size.first) || !same(height, size.second)) return@inPackage null
                    margins = DiagramMargins.NONE
                }
            }
            val w = size?.first ?: (width - margins.left - margins.right)
            val h = size?.second ?: (height - margins.top - margins.bottom)
            if (w <= 0f || h <= 0f) return@inPackage null
            val left = x + margins.left
            val top = y + margins.top
            val shapes = PptxParser.parseDiagram(pkg, part, relIds, theme, w, h, clrMap, left, top)?.elements ?: return@inPackage null
            // Laid out for another size.
            if (!stretches && shapes.any { it.xf.x + it.xf.w > left + w * 1.5f || it.xf.y + it.xf.h > top + h * 1.5f }) return@inPackage null
            Diagram(w + margins.left + margins.right, h + margins.top + margins.bottom, shapes).also {
                if (copying) it.copy = DiagramCopy.of(pkg, part, relIds, theme, clrMap, margins)
            }
        }
    }

    /** Whether [shape] is the picture of a SmartArt. */
    fun isDiagram(shape: OfficeArt.Shape): Boolean = shape.savedPackage?.let { holdsDiagram(it) } == true

    /** The theme in [bytes], a package of its own as DOC, XLS and PPT files keep it. */
    fun theme(bytes: ByteArray): Theme? = inPackage(bytes) { pkg ->
        pkg.mainPart()?.let { pkg.xml(pkg.relByType(it, "/theme")) }?.let { Theme.parse(it) }
    }

    /** The size of the frame. */
    private fun size(root: XElement, notes: XElement?): Pair<Float, Float>? {
        val size = if (root.name == "e2oholder") {
            notes?.child("bounds")?.let { b ->
                fun side(name: String) = b.floatAttr(name) ?: 0f
                (side("r") - side("l")) * EMU_PER_TWIP to (side("b") - side("t")) * EMU_PER_TWIP
            }
        } else {
            root.child("xfrm")?.child("ext")?.let { (it.floatAttr("cx") ?: 0f) to (it.floatAttr("cy") ?: 0f) }
        }
        return size?.takeIf { it.first > 0f && it.second > 0f }
    }

    /** Word writes them with the frame, PowerPoint as edges measured from those of the frame, right and down. */
    private fun margins(root: XElement, notes: XElement?): DiagramMargins {
        root.child("effectOffset")?.let { e ->
            fun side(name: String) = e.floatAttr(name) ?: 0f
            return DiagramMargins(side("l"), side("t"), side("r"), side("b"))
        }
        val edges = notes?.child("preciseEffectOffsets") ?: return DiagramMargins.NONE
        fun side(name: String) = edges.child(name)?.floatAttr("n") ?: 0f
        return DiagramMargins(-side("l"), -side("t"), side("r"), side("b"))
    }

    /** The names of parts stand in a ZIP as they are. Most shapes have a package, few a SmartArt in it. */
    private fun holdsDiagram(zip: ByteArray): Boolean {
        val name = "diagrams/".toByteArray()
        return (0..zip.size - name.size).any { i -> name.indices.all { zip[i + it] == name[it] } }
    }

    /** What is damaged or of a version not known must not keep the document from being shown. */
    private fun <T> inPackage(bytes: ByteArray, read: (OpcPackage) -> T?): T? {
        // A ZIP is read from a file.
        val tmp = File.createTempFile("office", ".tmp")
        return try {
            tmp.writeBytes(bytes)
            OpcPackage(tmp).use(read)
        } catch (_: Exception) {
            null
        } finally {
            tmp.delete()
        }
    }
}
