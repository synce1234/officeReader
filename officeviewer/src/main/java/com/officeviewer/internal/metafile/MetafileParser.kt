package com.officeviewer.internal.metafile

import com.officeviewer.internal.ole.LE
import java.nio.charset.Charset
import kotlin.math.abs
import kotlin.math.atan2
import kotlin.math.max
import kotlin.math.min

/** Logical bounding box of a metafile. */
internal data class MetaBounds(val left: Float, val top: Float, val right: Float, val bottom: Float) {
    val width: Float get() = abs(right - left)
    val height: Float get() = abs(bottom - top)
    val isValid: Boolean get() = width > 0f && height > 0f
}

/** Stroke style from a GDI pen. */
internal data class MetaPen(
    val color: Int = 0xFF000000.toInt(),
    val width: Float = 1f,
    val style: Int = 0, // 0=SOLID, 1=DASH, 2=DOT, 3=DASHDOT, 4=DASHDOTDOT, 5=NULL
) {
    val isVisible: Boolean get() = style != 5
}

/** Fill style from a GDI brush. */
internal data class MetaBrush(
    val color: Int = 0xFFFFFFFF.toInt(),
    val nullBrush: Boolean = false,
)

/** Font style from a GDI LOGFONT. */
internal data class MetaFont(
    val family: String? = null,
    val height: Float = 12f,
    val bold: Boolean = false,
    val italic: Boolean = false,
    val underline: Boolean = false,
    val strike: Boolean = false,
    val escapementDeg: Float = 0f,
    val charset: Int = 0,
)

/** Segment of a vector path built by GDI BeginPath..EndPath or polygons/beziers. */
internal sealed interface PathCmd {
    class MoveTo(val x: Float, val y: Float) : PathCmd
    class LineTo(val x: Float, val y: Float) : PathCmd
    class CubicTo(val x1: Float, val y1: Float, val x2: Float, val y2: Float, val x3: Float, val y3: Float) : PathCmd
    object Close : PathCmd
}

/**
 * Platform-independent drawing sink for [EmfParser] and [WmfParser]. Coordinates are in the
 * metafile's logical space (after window/viewport mapping and world transforms).
 */
internal interface MetafileSink {
    fun setWorldMatrix(m11: Float, m12: Float, m21: Float, m22: Float, dx: Float, dy: Float)
    fun clipRect(left: Float, top: Float, right: Float, bottom: Float)
    fun resetClip()
    fun drawLine(x1: Float, y1: Float, x2: Float, y2: Float, pen: MetaPen)
    fun drawPolyline(points: FloatArray, pen: MetaPen)
    fun drawPath(cmds: List<PathCmd>, pen: MetaPen?, brush: MetaBrush?, evenOdd: Boolean)
    fun drawRect(left: Float, top: Float, right: Float, bottom: Float, rx: Float, ry: Float, pen: MetaPen?, brush: MetaBrush?)
    fun drawOval(left: Float, top: Float, right: Float, bottom: Float, pen: MetaPen?, brush: MetaBrush?)
    fun drawArc(
        left: Float, top: Float, right: Float, bottom: Float,
        startAngleDeg: Float, sweepAngleDeg: Float, mode: Int, // 0=arc, 1=pie, 2=chord
        pen: MetaPen?, brush: MetaBrush?,
    )
    fun drawText(x: Float, y: Float, text: String, font: MetaFont, color: Int, align: Int, bgColor: Int?)
    fun drawBitmap(bmpBytes: ByteArray, dstLeft: Float, dstTop: Float, dstRight: Float, dstBottom: Float)
}

/** Shared GDI graphics state used by both EMF and WMF playback. */
internal class GdiState {
    var pen: MetaPen = MetaPen()
    var brush: MetaBrush = MetaBrush()
    var font: MetaFont = MetaFont()
    var textColor: Int = 0xFF000000.toInt()
    var bgColor: Int = 0xFFFFFFFF.toInt()
    var bgOpaque: Boolean = false
    var textAlign: Int = 0
    var evenOdd: Boolean = true
    var curX: Float = 0f
    var curY: Float = 0f
    var winOrgX: Float = 0f
    var winOrgY: Float = 0f
    var winExtX: Float = 1f
    var winExtY: Float = 1f
    var vpOrgX: Float = 0f
    var vpOrgY: Float = 0f
    var vpExtX: Float = 1f
    var vpExtY: Float = 1f
    var hasWindowExt: Boolean = false
    var hasViewportExt: Boolean = false
    // World transform (EMF): 2x3 affine matrix.
    var m11 = 1f; var m12 = 0f; var m21 = 0f; var m22 = 1f; var mdx = 0f; var mdy = 0f

    fun copy(): GdiState = GdiState().also { s ->
        s.pen = pen; s.brush = brush; s.font = font
        s.textColor = textColor; s.bgColor = bgColor; s.bgOpaque = bgOpaque
        s.textAlign = textAlign; s.evenOdd = evenOdd
        s.curX = curX; s.curY = curY
        s.winOrgX = winOrgX; s.winOrgY = winOrgY; s.winExtX = winExtX; s.winExtY = winExtY
        s.vpOrgX = vpOrgX; s.vpOrgY = vpOrgY; s.vpExtX = vpExtX; s.vpExtY = vpExtY
        s.hasWindowExt = hasWindowExt; s.hasViewportExt = hasViewportExt
        s.m11 = m11; s.m12 = m12; s.m21 = m21; s.m22 = m22; s.mdx = mdx; s.mdy = mdy
    }

    /** Maps logical coordinate (x, y) through window/viewport origin and scaling (GDI MM_TEXT/ANISOTROPIC). */
    fun mapX(x: Float): Float {
        val sx = if (hasWindowExt && hasViewportExt && winExtX != 0f) vpExtX / winExtX else 1f
        return (x - winOrgX) * sx + vpOrgX
    }

    fun mapY(y: Float): Float {
        val sy = if (hasWindowExt && hasViewportExt && winExtY != 0f) vpExtY / winExtY else 1f
        return (y - winOrgY) * sy + vpOrgY
    }

    fun scaleX(dx: Float): Float = if (hasWindowExt && hasViewportExt && winExtX != 0f) dx * (vpExtX / winExtX) else dx
    fun scaleY(dy: Float): Float = if (hasWindowExt && hasViewportExt && winExtY != 0f) dy * (vpExtY / winExtY) else dy
    fun mappedPen(): MetaPen = if (pen.width <= 0f) pen else pen.copy(width = abs(scaleX(pen.width)).coerceAtLeast(0.5f))
    fun mappedFont(): MetaFont = font.copy(height = abs(scaleY(font.height)).coerceAtLeast(1f))
}

internal object MetafileUtil {
    val CP1252: Charset = runCatching { Charset.forName("windows-1252") }.getOrDefault(Charsets.ISO_8859_1)

    /** Maps GDI LOGFONT lfCharSet to a JVM Charset for ANSI text records (ExtTextOutA, WMF TextOut). */
    fun charset(lfCharSet: Int): Charset {
        val name = when (lfCharSet) {
            128 -> "Shift_JIS"
            129 -> "EUC-KR"
            134 -> "GBK"
            136 -> "Big5"
            161 -> "windows-1253"
            162 -> "windows-1254"
            163 -> "windows-1258"
            177 -> "windows-1255"
            178 -> "windows-1256"
            186 -> "windows-1257"
            204 -> "windows-1251"
            222 -> "windows-874"
            238 -> "windows-1250"
            else -> return CP1252
        }
        return runCatching { Charset.forName(name) }.getOrDefault(CP1252)
    }

    /** GDI COLORREF (0x00BBGGRR) to ARGB int. */
    fun colorRef(v: Int): Int {
        val r = v and 0xFF
        val g = (v ushr 8) and 0xFF
        val b = (v ushr 16) and 0xFF
        return (0xFF shl 24) or (r shl 16) or (g shl 8) or b
    }

    fun stockObject(idx: Int): Any? = when (idx) {
        0 -> MetaBrush(0xFFFFFFFF.toInt())
        1 -> MetaBrush(0xFFC0C0C0.toInt())
        2 -> MetaBrush(0xFF808080.toInt())
        3 -> MetaBrush(0xFF404040.toInt())
        4 -> MetaBrush(0xFF000000.toInt())
        5 -> MetaBrush(0x00000000, nullBrush = true)
        6 -> MetaPen(0xFFFFFFFF.toInt(), 1f, 0)
        7 -> MetaPen(0xFF000000.toInt(), 1f, 0)
        8 -> MetaPen(0x00000000, 0f, 5)
        10, 11, 12, 13, 14, 16, 17 -> MetaFont(height = 12f)
        else -> null
    }

    /** Wraps a DIB (BITMAPINFOHEADER + palette + pixels) with a 14-byte BITMAPFILEHEADER so Android can decode it. */
    fun dibToBmp(bmi: ByteArray, bmiOff: Int, bmiLen: Int, bits: ByteArray, bitsOff: Int, bitsLen: Int): ByteArray? {
        if (bmiLen < 12 || bmiOff < 0 || bmiOff + bmiLen > bmi.size) return null
        if (bitsLen < 0 || bitsOff < 0 || bitsOff + bitsLen > bits.size) return null
        val headerSize = LE.i32(bmi, bmiOff)
        if (headerSize < 12 || headerSize > bmiLen) return null
        val bitCount = if (headerSize == 12) LE.u16(bmi, bmiOff + 10) else LE.u16(bmi, bmiOff + 14)
        val compression = if (headerSize >= 40) LE.i32(bmi, bmiOff + 16) else 0
        var colors = if (headerSize >= 40) LE.i32(bmi, bmiOff + 32) else 0
        if (colors == 0 && bitCount in 1..8) colors = 1 shl bitCount
        val entrySize = if (headerSize == 12) 3 else 4
        val maskBytes = if (headerSize == 40 && compression == 3) 12 else 0
        val pixelOffset = 14 + min(bmiLen, headerSize + maskBytes + colors * entrySize)
        val total = 14 + bmiLen + bitsLen
        val out = ByteArray(total)
        out[0] = 'B'.code.toByte()
        out[1] = 'M'.code.toByte()
        for (i in 0 until 4) {
            out[2 + i] = (total ushr (8 * i)).toByte()
            out[10 + i] = (pixelOffset ushr (8 * i)).toByte()
        }
        System.arraycopy(bmi, bmiOff, out, 14, bmiLen)
        if (bitsLen > 0) System.arraycopy(bits, bitsOff, out, 14 + bmiLen, bitsLen)
        return out
    }

    /** Single-buffer DIB (header + palette + bits contiguous), e.g. from WMF or Escher BLIP. */
    fun dibToBmp(d: ByteArray, offset: Int = 0, length: Int = d.size - offset): ByteArray? {
        if (length < 12 || offset < 0 || offset + length > d.size) return null
        val headerSize = LE.i32(d, offset)
        if (headerSize < 12 || headerSize > length) return null
        val bitCount = if (headerSize == 12) LE.u16(d, offset + 10) else LE.u16(d, offset + 14)
        val compression = if (headerSize >= 40) LE.i32(d, offset + 16) else 0
        var colors = if (headerSize >= 40) LE.i32(d, offset + 32) else 0
        if (colors == 0 && bitCount in 1..8) colors = 1 shl bitCount
        val entrySize = if (headerSize == 12) 3 else 4
        val maskBytes = if (headerSize == 40 && compression == 3) 12 else 0
        val bmiLen = (headerSize + maskBytes + colors * entrySize).coerceAtMost(length)
        return dibToBmp(d, offset, bmiLen, d, offset + bmiLen, length - bmiLen)
    }

    /** Computes Android-style (startAngle, sweepAngle) in degrees (clockwise from +X) from GDI arc endpoints. */
    fun arcAngles(l: Float, t: Float, r: Float, b: Float, x1: Float, y1: Float, x2: Float, y2: Float): Pair<Float, Float> {
        val cx = (l + r) / 2f
        val cy = (t + b) / 2f
        val a1 = Math.toDegrees(atan2((y1 - cy).toDouble(), (x1 - cx).toDouble())).toFloat()
        val a2 = Math.toDegrees(atan2((y2 - cy).toDouble(), (x2 - cx).toDouble())).toFloat()
        // GDI arcs default to counter-clockwise (decreasing angle in screen Y-down coordinates).
        var sweep = a2 - a1
        if (sweep >= 0f) sweep -= 360f
        if (abs(sweep) < 0.01f) sweep = -360f
        return a1 to sweep
    }
}

/** Parses Enhanced Metafile (EMF) records and replays drawing operations into a [MetafileSink]. */
internal object EmfParser {
    private const val SIGNATURE = 0x464D4520 // " EMF"

    fun bounds(d: ByteArray): MetaBounds? {
        if (d.size < 88 || LE.i32(d, 0) != 1 || LE.i32(d, 40) != SIGNATURE) return null
        val bl = LE.i32(d, 8).toFloat()
        val bt = LE.i32(d, 12).toFloat()
        val br = LE.i32(d, 16).toFloat()
        val bb = LE.i32(d, 20).toFloat()
        if (br > bl && bb > bt) return MetaBounds(bl, bt, br, bb)
        val fl = LE.i32(d, 24).toFloat()
        val ft = LE.i32(d, 28).toFloat()
        val fr = LE.i32(d, 32).toFloat()
        val fb = LE.i32(d, 36).toFloat()
        return if (fr > fl && fb > ft) MetaBounds(fl, ft, fr, fb) else null
    }

    fun play(d: ByteArray, sink: MetafileSink): Boolean {
        if (bounds(d) == null) return false
        var state = GdiState()
        val stack = ArrayList<GdiState>()
        val objects = HashMap<Int, Any>()
        var inPath = false
        val path = ArrayList<PathCmd>()

        fun emitTransform() = sink.setWorldMatrix(state.m11, state.m12, state.m21, state.m22, state.mdx, state.mdy)
        fun activePen() = state.mappedPen().takeIf { it.isVisible }
        fun activeBrush() = state.brush.takeIf { !it.nullBrush }

        fun readPoints32(off: Int, count: Int): FloatArray {
            val n = count.coerceIn(0, (d.size - off) / 8)
            val pts = FloatArray(n * 2)
            for (i in 0 until n) {
                pts[i * 2] = state.mapX(LE.i32(d, off + i * 8).toFloat())
                pts[i * 2 + 1] = state.mapY(LE.i32(d, off + i * 8 + 4).toFloat())
            }
            return pts
        }

        fun readPoints16(off: Int, count: Int): FloatArray {
            val n = count.coerceIn(0, (d.size - off) / 4)
            val pts = FloatArray(n * 2)
            for (i in 0 until n) {
                pts[i * 2] = state.mapX(LE.i16(d, off + i * 4).toFloat())
                pts[i * 2 + 1] = state.mapY(LE.i16(d, off + i * 4 + 2).toFloat())
            }
            return pts
        }

        fun addPolyToPath(pts: FloatArray, close: Boolean, moveToFirst: Boolean) {
            if (pts.size < 2) return
            if (moveToFirst) path.add(PathCmd.MoveTo(pts[0], pts[1]))
            val start = if (moveToFirst) 1 else 0
            for (i in start until pts.size / 2) path.add(PathCmd.LineTo(pts[i * 2], pts[i * 2 + 1]))
            if (close) path.add(PathCmd.Close)
        }

        fun drawPoly(pts: FloatArray, fill: Boolean, to: Boolean) {
            if (pts.size < 2) return
            if (inPath) {
                addPolyToPath(pts, close = fill, moveToFirst = !to)
                state.curX = pts[pts.size - 2]; state.curY = pts[pts.size - 1]
                return
            }
            if (fill) {
                val cmds = ArrayList<PathCmd>(pts.size / 2 + 1)
                cmds.add(PathCmd.MoveTo(pts[0], pts[1]))
                for (i in 1 until pts.size / 2) cmds.add(PathCmd.LineTo(pts[i * 2], pts[i * 2 + 1]))
                cmds.add(PathCmd.Close)
                sink.drawPath(cmds, activePen(), activeBrush(), state.evenOdd)
            } else {
                val pen = activePen() ?: return
                val linePts = if (to) {
                    FloatArray(pts.size + 2).also { a ->
                        a[0] = state.curX; a[1] = state.curY
                        System.arraycopy(pts, 0, a, 2, pts.size)
                    }
                } else pts
                sink.drawPolyline(linePts, pen)
            }
            if (to) {
                state.curX = pts[pts.size - 2]; state.curY = pts[pts.size - 1]
            }
        }

        fun drawBezier(pts: FloatArray, to: Boolean) {
            val cmds = if (inPath) path else ArrayList()
            var i = 0
            if (!to) {
                if (pts.size < 8) return
                cmds.add(PathCmd.MoveTo(pts[0], pts[1]))
                i = 2
            } else {
                if (!inPath) cmds.add(PathCmd.MoveTo(state.curX, state.curY))
            }
            while (i + 5 < pts.size) {
                cmds.add(PathCmd.CubicTo(pts[i], pts[i + 1], pts[i + 2], pts[i + 3], pts[i + 4], pts[i + 5]))
                state.curX = pts[i + 4]; state.curY = pts[i + 5]
                i += 6
            }
            if (!inPath) activePen()?.let { sink.drawPath(cmds, it, null, state.evenOdd) }
        }

        fun drawPolyPoly(pos: Int, size: Int, fill: Boolean, is16: Boolean) {
            if (size < 32) return
            val nPolys = LE.i32(d, pos + 24).coerceIn(0, 10_000)
            val countsOff = pos + 32
            val ptsOff = countsOff + nPolys * 4
            if (ptsOff > pos + size) return
            val cmds = if (inPath) path else ArrayList()
            var pOff = ptsOff
            val ptBytes = if (is16) 4 else 8
            for (k in 0 until nPolys) {
                val cnt = LE.i32(d, countsOff + k * 4).coerceAtLeast(0)
                if (pOff + cnt * ptBytes > pos + size) break
                val pts = if (is16) readPoints16(pOff, cnt) else readPoints32(pOff, cnt)
                if (pts.size >= 2) {
                    cmds.add(PathCmd.MoveTo(pts[0], pts[1]))
                    for (i in 1 until pts.size / 2) cmds.add(PathCmd.LineTo(pts[i * 2], pts[i * 2 + 1]))
                    if (fill) cmds.add(PathCmd.Close)
                }
                pOff += cnt * ptBytes
            }
            if (!inPath) sink.drawPath(cmds, activePen(), if (fill) activeBrush() else null, state.evenOdd)
        }

        var pos = 0
        var guard = 0
        while (pos + 8 <= d.size && guard++ < 500_000) {
            val type = LE.i32(d, pos)
            val size = LE.i32(d, pos + 4)
            if (size < 8 || pos + size > d.size) break
            when (type) {
                14 -> break // EMR_EOF
                9 -> if (size >= 16) {
                    state.winExtX = LE.i32(d, pos + 8).toFloat()
                    state.winExtY = LE.i32(d, pos + 12).toFloat()
                    state.hasWindowExt = true
                }
                10 -> if (size >= 16) {
                    state.winOrgX = LE.i32(d, pos + 8).toFloat()
                    state.winOrgY = LE.i32(d, pos + 12).toFloat()
                }
                11 -> if (size >= 16) {
                    state.vpExtX = LE.i32(d, pos + 8).toFloat()
                    state.vpExtY = LE.i32(d, pos + 12).toFloat()
                    state.hasViewportExt = true
                }
                12 -> if (size >= 16) {
                    state.vpOrgX = LE.i32(d, pos + 8).toFloat()
                    state.vpOrgY = LE.i32(d, pos + 12).toFloat()
                }
                18 -> if (size >= 12) state.bgOpaque = LE.i32(d, pos + 8) == 2
                19 -> if (size >= 12) state.evenOdd = LE.i32(d, pos + 8) != 2
                22 -> if (size >= 12) state.textAlign = LE.i32(d, pos + 8)
                24 -> if (size >= 12) state.textColor = MetafileUtil.colorRef(LE.i32(d, pos + 8))
                25 -> if (size >= 12) state.bgColor = MetafileUtil.colorRef(LE.i32(d, pos + 8))
                27 -> if (size >= 16) {
                    state.curX = state.mapX(LE.i32(d, pos + 8).toFloat())
                    state.curY = state.mapY(LE.i32(d, pos + 12).toFloat())
                    if (inPath) path.add(PathCmd.MoveTo(state.curX, state.curY))
                }
                30 -> if (size >= 24) {
                    sink.clipRect(
                        state.mapX(LE.i32(d, pos + 8).toFloat()),
                        state.mapY(LE.i32(d, pos + 12).toFloat()),
                        state.mapX(LE.i32(d, pos + 16).toFloat()),
                        state.mapY(LE.i32(d, pos + 20).toFloat()),
                    )
                }
                33 -> stack.add(state.copy()) // EMR_SAVEDC
                34 -> if (size >= 12 && stack.isNotEmpty()) {
                    val saved = LE.i32(d, pos + 8)
                    val target = if (saved < 0) (stack.size + saved).coerceAtLeast(0) else (saved - 1).coerceIn(0, stack.size - 1)
                    state = stack[target]
                    while (stack.size > target) stack.removeAt(stack.size - 1)
                    sink.resetClip()
                    emitTransform()
                }
                35 -> if (size >= 32) { // EMR_SETWORLDTRANSFORM
                    state.m11 = Float.fromBits(LE.i32(d, pos + 8))
                    state.m12 = Float.fromBits(LE.i32(d, pos + 12))
                    state.m21 = Float.fromBits(LE.i32(d, pos + 16))
                    state.m22 = Float.fromBits(LE.i32(d, pos + 20))
                    state.mdx = Float.fromBits(LE.i32(d, pos + 24))
                    state.mdy = Float.fromBits(LE.i32(d, pos + 28))
                    emitTransform()
                }
                36 -> if (size >= 36) { // EMR_MODIFYWORLDTRANSFORM
                    val a11 = Float.fromBits(LE.i32(d, pos + 8))
                    val a12 = Float.fromBits(LE.i32(d, pos + 12))
                    val a21 = Float.fromBits(LE.i32(d, pos + 16))
                    val a22 = Float.fromBits(LE.i32(d, pos + 20))
                    val adx = Float.fromBits(LE.i32(d, pos + 24))
                    val ady = Float.fromBits(LE.i32(d, pos + 28))
                    when (LE.i32(d, pos + 32)) {
                        1 -> { state.m11 = 1f; state.m12 = 0f; state.m21 = 0f; state.m22 = 1f; state.mdx = 0f; state.mdy = 0f }
                        2 -> { // M = A * M
                            val b11 = state.m11; val b12 = state.m12; val b21 = state.m21; val b22 = state.m22; val bdx = state.mdx; val bdy = state.mdy
                            state.m11 = a11 * b11 + a12 * b21
                            state.m12 = a11 * b12 + a12 * b22
                            state.m21 = a21 * b11 + a22 * b21
                            state.m22 = a21 * b12 + a22 * b22
                            state.mdx = adx * b11 + ady * b21 + bdx
                            state.mdy = adx * b12 + ady * b22 + bdy
                        }
                        3 -> { // M = M * A
                            val b11 = state.m11; val b12 = state.m12; val b21 = state.m21; val b22 = state.m22; val bdx = state.mdx; val bdy = state.mdy
                            state.m11 = b11 * a11 + b12 * a21
                            state.m12 = b11 * a12 + b12 * a22
                            state.m21 = b21 * a11 + b22 * a21
                            state.m22 = b21 * a12 + b22 * a22
                            state.mdx = bdx * a11 + bdy * a21 + adx
                            state.mdy = bdx * a12 + bdy * a22 + ady
                        }
                    }
                    emitTransform()
                }
                37 -> if (size >= 12) { // EMR_SELECTOBJECT
                    val ih = LE.i32(d, pos + 8)
                    val obj = if (ih and 0x80000000.toInt() != 0) MetafileUtil.stockObject(ih and 0x7FFFFFFF) else objects[ih]
                    when (obj) {
                        is MetaPen -> state.pen = obj
                        is MetaBrush -> state.brush = obj
                        is MetaFont -> state.font = obj
                    }
                }
                38 -> if (size >= 28) { // EMR_CREATEPEN
                    val ih = LE.i32(d, pos + 8)
                    val style = LE.i32(d, pos + 12) and 0xFF
                    val width = LE.i32(d, pos + 16).toFloat()
                    val color = MetafileUtil.colorRef(LE.i32(d, pos + 24))
                    objects[ih] = MetaPen(color, width, style)
                }
                95 -> if (size >= 48) { // EMR_EXTCREATEPEN
                    val ih = LE.i32(d, pos + 8)
                    val style = LE.i32(d, pos + 28) and 0xFF
                    val width = LE.i32(d, pos + 32).toFloat()
                    val color = MetafileUtil.colorRef(LE.i32(d, pos + 40))
                    objects[ih] = MetaPen(color, width, style)
                }
                39 -> if (size >= 24) { // EMR_CREATEBRUSHINDIRECT
                    val ih = LE.i32(d, pos + 8)
                    val style = LE.i32(d, pos + 12)
                    val color = MetafileUtil.colorRef(LE.i32(d, pos + 16))
                    objects[ih] = MetaBrush(color, nullBrush = style == 1)
                }
                82 -> if (size >= 104) { // EMR_EXTCREATEFONTINDIRECTW
                    val ih = LE.i32(d, pos + 8)
                    val h = abs(LE.i32(d, pos + 12)).toFloat().takeIf { it > 0f } ?: 12f
                    val esc = LE.i32(d, pos + 20) / 10f
                    val weight = LE.i32(d, pos + 28)
                    val italic = LE.u8(d, pos + 32) != 0
                    val underline = LE.u8(d, pos + 33) != 0
                    val strike = LE.u8(d, pos + 34) != 0
                    val cs = LE.u8(d, pos + 35)
                    val family = LE.utf16z(d, pos + 40, 32).takeIf { it.isNotBlank() }
                    objects[ih] = MetaFont(family, h, weight >= 600, italic, underline, strike, esc, cs)
                }
                40 -> if (size >= 12) objects.remove(LE.i32(d, pos + 8))
                54 -> if (size >= 16) { // EMR_LINETO
                    val x = state.mapX(LE.i32(d, pos + 8).toFloat())
                    val y = state.mapY(LE.i32(d, pos + 12).toFloat())
                    if (inPath) {
                        path.add(PathCmd.LineTo(x, y))
                    } else {
                        activePen()?.let { sink.drawLine(state.curX, state.curY, x, y, it) }
                    }
                    state.curX = x; state.curY = y
                }
                2 -> if (size >= 28) drawBezier(readPoints32(pos + 28, LE.i32(d, pos + 24)), to = false)
                85 -> if (size >= 28) drawBezier(readPoints16(pos + 28, LE.i32(d, pos + 24)), to = false)
                5 -> if (size >= 28) drawBezier(readPoints32(pos + 28, LE.i32(d, pos + 24)), to = true)
                88 -> if (size >= 28) drawBezier(readPoints16(pos + 28, LE.i32(d, pos + 24)), to = true)
                3 -> if (size >= 28) drawPoly(readPoints32(pos + 28, LE.i32(d, pos + 24)), fill = true, to = false)
                86 -> if (size >= 28) drawPoly(readPoints16(pos + 28, LE.i32(d, pos + 24)), fill = true, to = false)
                4 -> if (size >= 28) drawPoly(readPoints32(pos + 28, LE.i32(d, pos + 24)), fill = false, to = false)
                87 -> if (size >= 28) drawPoly(readPoints16(pos + 28, LE.i32(d, pos + 24)), fill = false, to = false)
                6 -> if (size >= 28) drawPoly(readPoints32(pos + 28, LE.i32(d, pos + 24)), fill = false, to = true)
                89 -> if (size >= 28) drawPoly(readPoints16(pos + 28, LE.i32(d, pos + 24)), fill = false, to = true)
                7 -> drawPolyPoly(pos, size, fill = false, is16 = false)
                90 -> drawPolyPoly(pos, size, fill = false, is16 = true)
                8 -> drawPolyPoly(pos, size, fill = true, is16 = false)
                91 -> drawPolyPoly(pos, size, fill = true, is16 = true)
                42 -> if (size >= 24) { // EMR_ELLIPSE
                    sink.drawOval(
                        state.mapX(LE.i32(d, pos + 8).toFloat()),
                        state.mapY(LE.i32(d, pos + 12).toFloat()),
                        state.mapX(LE.i32(d, pos + 16).toFloat()),
                        state.mapY(LE.i32(d, pos + 20).toFloat()),
                        activePen(), activeBrush(),
                    )
                }
                43 -> if (size >= 24) { // EMR_RECTANGLE
                    val l = state.mapX(LE.i32(d, pos + 8).toFloat())
                    val t = state.mapY(LE.i32(d, pos + 12).toFloat())
                    val r = state.mapX(LE.i32(d, pos + 16).toFloat())
                    val b = state.mapY(LE.i32(d, pos + 20).toFloat())
                    if (inPath) {
                        path.add(PathCmd.MoveTo(l, t)); path.add(PathCmd.LineTo(r, t))
                        path.add(PathCmd.LineTo(r, b)); path.add(PathCmd.LineTo(l, b)); path.add(PathCmd.Close)
                    } else {
                        sink.drawRect(l, t, r, b, 0f, 0f, activePen(), activeBrush())
                    }
                }
                44 -> if (size >= 32) { // EMR_ROUNDRECT
                    sink.drawRect(
                        state.mapX(LE.i32(d, pos + 8).toFloat()),
                        state.mapY(LE.i32(d, pos + 12).toFloat()),
                        state.mapX(LE.i32(d, pos + 16).toFloat()),
                        state.mapY(LE.i32(d, pos + 20).toFloat()),
                        abs(state.scaleX(LE.i32(d, pos + 24) / 2f)),
                        abs(state.scaleY(LE.i32(d, pos + 28) / 2f)),
                        activePen(), activeBrush(),
                    )
                }
                45, 46, 47, 55 -> if (size >= 40) { // ARC, CHORD, PIE, ARCTO
                    val l = state.mapX(LE.i32(d, pos + 8).toFloat())
                    val t = state.mapY(LE.i32(d, pos + 12).toFloat())
                    val r = state.mapX(LE.i32(d, pos + 16).toFloat())
                    val b = state.mapY(LE.i32(d, pos + 20).toFloat())
                    val x1 = state.mapX(LE.i32(d, pos + 24).toFloat())
                    val y1 = state.mapY(LE.i32(d, pos + 28).toFloat())
                    val x2 = state.mapX(LE.i32(d, pos + 32).toFloat())
                    val y2 = state.mapY(LE.i32(d, pos + 36).toFloat())
                    val (start, sweep) = MetafileUtil.arcAngles(l, t, r, b, x1, y1, x2, y2)
                    val mode = when (type) { 47 -> 1; 46 -> 2; else -> 0 }
                    sink.drawArc(l, t, r, b, start, sweep, mode, activePen(), if (mode > 0) activeBrush() else null)
                }
                59 -> { inPath = true; path.clear() } // EMR_BEGINPATH
                60 -> inPath = false // EMR_ENDPATH
                61 -> if (inPath) path.add(PathCmd.Close) // EMR_CLOSEFIGURE
                62 -> { sink.drawPath(path.toList(), null, activeBrush(), state.evenOdd); path.clear() }
                63 -> { sink.drawPath(path.toList(), activePen(), activeBrush(), state.evenOdd); path.clear() }
                64 -> { sink.drawPath(path.toList(), activePen(), null, state.evenOdd); path.clear() }
                83, 84 -> if (size >= 76) { // EMR_EXTTEXTOUTA / EMR_EXTTEXTOUTW
                    val x = state.mapX(LE.i32(d, pos + 36).toFloat())
                    val y = state.mapY(LE.i32(d, pos + 40).toFloat())
                    val nChars = LE.i32(d, pos + 44).coerceAtLeast(0)
                    val offStr = LE.i32(d, pos + 48)
                    if (nChars > 0 && offStr >= 72 && pos + offStr < pos + size) {
                        val str = if (type == 84) {
                            val maxC = (pos + size - (pos + offStr)) / 2
                            LE.utf16(d, pos + offStr, min(nChars, maxC))
                        } else {
                            val maxC = pos + size - (pos + offStr)
                            String(d, pos + offStr, min(nChars, maxC), MetafileUtil.charset(state.font.charset))
                        }
                        if (str.isNotEmpty()) {
                            sink.drawText(x, y, str, state.mappedFont(), state.textColor, state.textAlign, if (state.bgOpaque) state.bgColor else null)
                        }
                    }
                }
                81 -> if (size >= 80) { // EMR_STRETCHDIBITS
                    val x = state.mapX(LE.i32(d, pos + 24).toFloat())
                    val y = state.mapY(LE.i32(d, pos + 28).toFloat())
                    val offBmi = LE.i32(d, pos + 48); val cbBmi = LE.i32(d, pos + 52)
                    val offBits = LE.i32(d, pos + 56); val cbBits = LE.i32(d, pos + 60)
                    val w = state.scaleX(LE.i32(d, pos + 72).toFloat())
                    val h = state.scaleY(LE.i32(d, pos + 76).toFloat())
                    MetafileUtil.dibToBmp(d, pos + offBmi, cbBmi, d, pos + offBits, cbBits)
                        ?.let { sink.drawBitmap(it, x, y, x + w, y + h) }
                }
                80 -> if (size >= 76) { // EMR_SETDIBITSTODEVICE
                    val x = state.mapX(LE.i32(d, pos + 24).toFloat())
                    val y = state.mapY(LE.i32(d, pos + 28).toFloat())
                    val w = state.scaleX(LE.i32(d, pos + 40).toFloat())
                    val h = state.scaleY(LE.i32(d, pos + 44).toFloat())
                    val offBmi = LE.i32(d, pos + 48); val cbBmi = LE.i32(d, pos + 52)
                    val offBits = LE.i32(d, pos + 56); val cbBits = LE.i32(d, pos + 60)
                    MetafileUtil.dibToBmp(d, pos + offBmi, cbBmi, d, pos + offBits, cbBits)
                        ?.let { sink.drawBitmap(it, x, y, x + w, y + h) }
                }
                76, 77 -> if (size >= 100) { // EMR_BITBLT / EMR_STRETCHBLT
                    val x = state.mapX(LE.i32(d, pos + 24).toFloat())
                    val y = state.mapY(LE.i32(d, pos + 28).toFloat())
                    val w = state.scaleX(LE.i32(d, pos + 32).toFloat())
                    val h = state.scaleY(LE.i32(d, pos + 36).toFloat())
                    val rop = LE.i32(d, pos + 40)
                    val offBmi = LE.i32(d, pos + 84); val cbBmi = LE.i32(d, pos + 88)
                    val offBits = LE.i32(d, pos + 92); val cbBits = LE.i32(d, pos + 96)
                    if (cbBmi > 0 && cbBits > 0) {
                        MetafileUtil.dibToBmp(d, pos + offBmi, cbBmi, d, pos + offBits, cbBits)
                            ?.let { sink.drawBitmap(it, x, y, x + w, y + h) }
                    } else if (rop == 0x00F00021) { // PATCOPY
                        activeBrush()?.let { sink.drawRect(x, y, x + w, y + h, 0f, 0f, null, it) }
                    } else if (rop == 0x00FF0062) { // WHITENESS
                        sink.drawRect(x, y, x + w, y + h, 0f, 0f, null, MetaBrush(0xFFFFFFFF.toInt()))
                    } else if (rop == 0x00000042) { // BLACKNESS
                        sink.drawRect(x, y, x + w, y + h, 0f, 0f, null, MetaBrush(0xFF000000.toInt()))
                    }
                }
            }
            pos += size
        }
        return true
    }
}

/** Parses Windows Metafile (WMF, with or without Aldus placeable header) into a [MetafileSink]. */
internal object WmfParser {
    private const val PLACEABLE_KEY = 0x9AC6CDD7.toInt()

    private fun headerOffset(d: ByteArray): Int? {
        if (d.size < 18) return null
        val start = if (d.size >= 40 && LE.i32(d, 0) == PLACEABLE_KEY) 22 else 0
        if (start + 18 > d.size) return null
        val type = LE.u16(d, start)
        val hdrWords = LE.u16(d, start + 2)
        if (type !in 1..2 || hdrWords < 9) return null
        val recStart = start + hdrWords * 2
        return if (recStart <= d.size) recStart else null
    }

    fun bounds(d: ByteArray): MetaBounds? {
        val recStart = headerOffset(d) ?: return null
        if (d.size >= 22 && LE.i32(d, 0) == PLACEABLE_KEY) {
            val l = LE.i16(d, 6).toFloat()
            val t = LE.i16(d, 8).toFloat()
            val r = LE.i16(d, 10).toFloat()
            val b = LE.i16(d, 12).toFloat()
            if (abs(r - l) > 0f && abs(b - t) > 0f) return MetaBounds(min(l, r), min(t, b), max(l, r), max(t, b))
        }
        // Without a placeable header, scan the first SetWindowOrg/SetWindowExt pair.
        var ox = 0f; var oy = 0f; var ex = 0f; var ey = 0f
        var pos = recStart
        var guard = 0
        while (pos + 6 <= d.size && guard++ < 2000) {
            val words = LE.i32(d, pos)
            val func = LE.u16(d, pos + 4)
            if (words < 3 || pos + words * 2 > d.size || func == 0) break
            if (func == 0x020B && words >= 5) { oy = LE.i16(d, pos + 6).toFloat(); ox = LE.i16(d, pos + 8).toFloat() }
            if (func == 0x020C && words >= 5) {
                ey = LE.i16(d, pos + 6).toFloat(); ex = LE.i16(d, pos + 8).toFloat()
                if (ex != 0f && ey != 0f) return MetaBounds(min(ox, ox + ex), min(oy, oy + ey), max(ox, ox + ex), max(oy, oy + ey))
            }
            pos += words * 2
        }
        return null
    }

    fun play(d: ByteArray, sink: MetafileSink): Boolean {
        val recStart = headerOffset(d) ?: return false
        val b = bounds(d) ?: return false
        var state = GdiState().apply {
            // WMF usually sets only WindowOrg/WindowExt; the picture bounds act as the viewport.
            vpOrgX = b.left
            vpOrgY = b.top
            vpExtX = b.width
            vpExtY = b.height
            hasViewportExt = true
        }
        val stack = ArrayList<GdiState>()
        val objects = ArrayList<Any?>()

        /** WMF allocates each created GDI object into the lowest free slot. */
        fun addObject(obj: Any) {
            val idx = objects.indexOfFirst { it == null }
            if (idx >= 0) objects[idx] = obj else objects.add(obj)
        }

        fun activePen() = state.mappedPen().takeIf { it.isVisible }
        fun activeBrush() = state.brush.takeIf { !it.nullBrush }

        var pos = recStart
        var guard = 0
        while (pos + 6 <= d.size && guard++ < 500_000) {
            val words = LE.i32(d, pos)
            val func = LE.u16(d, pos + 4)
            val bytes = words * 2
            if (words < 3 || pos + bytes > d.size || func == 0) break
            val p = pos + 6
            when (func) {
                0x020B -> if (bytes >= 10) { state.winOrgY = LE.i16(d, p).toFloat(); state.winOrgX = LE.i16(d, p + 2).toFloat() }
                0x020C -> if (bytes >= 10) {
                    state.winExtY = LE.i16(d, p).toFloat(); state.winExtX = LE.i16(d, p + 2).toFloat()
                    state.hasWindowExt = true
                }
                0x020D -> if (bytes >= 10) { state.vpOrgY = LE.i16(d, p).toFloat(); state.vpOrgX = LE.i16(d, p + 2).toFloat() }
                0x020E -> if (bytes >= 10) {
                    state.vpExtY = LE.i16(d, p).toFloat(); state.vpExtX = LE.i16(d, p + 2).toFloat()
                    state.hasViewportExt = true
                }
                0x0102 -> if (bytes >= 8) state.bgOpaque = LE.u16(d, p) == 2
                0x0106 -> if (bytes >= 8) state.evenOdd = LE.u16(d, p) != 2
                0x012E -> if (bytes >= 8) state.textAlign = LE.u16(d, p)
                0x0201 -> if (bytes >= 10) state.bgColor = MetafileUtil.colorRef(LE.i32(d, p))
                0x0209 -> if (bytes >= 10) state.textColor = MetafileUtil.colorRef(LE.i32(d, p))
                0x001E -> stack.add(state.copy())
                0x0127 -> if (bytes >= 8 && stack.isNotEmpty()) {
                    val saved = LE.i16(d, p)
                    val target = if (saved < 0) (stack.size + saved).coerceAtLeast(0) else (saved - 1).coerceIn(0, stack.size - 1)
                    state = stack[target]
                    while (stack.size > target) stack.removeAt(stack.size - 1)
                    sink.resetClip()
                }
                0x0416 -> if (bytes >= 14) {
                    val b = state.mapY(LE.i16(d, p).toFloat()); val r = state.mapX(LE.i16(d, p + 2).toFloat())
                    val t = state.mapY(LE.i16(d, p + 4).toFloat()); val l = state.mapX(LE.i16(d, p + 6).toFloat())
                    sink.clipRect(l, t, r, b)
                }
                0x02FA -> if (bytes >= 16) { // CREATEPENINDIRECT
                    val style = LE.u16(d, p) and 0xFF
                    val w = LE.i16(d, p + 2).toFloat()
                    val color = MetafileUtil.colorRef(LE.i32(d, p + 6))
                    addObject(MetaPen(color, w, style))
                }
                0x02FC -> if (bytes >= 14) { // CREATEBRUSHINDIRECT
                    val style = LE.u16(d, p)
                    val color = MetafileUtil.colorRef(LE.i32(d, p + 2))
                    addObject(MetaBrush(color, nullBrush = style == 1))
                }
                0x02FB -> if (bytes >= 24) { // CREATEFONTINDIRECT
                    val h = abs(LE.i16(d, p)).toFloat().takeIf { it > 0f } ?: 12f
                    val esc = LE.i16(d, p + 4) / 10f
                    val weight = LE.i16(d, p + 8)
                    val italic = LE.u8(d, p + 10) != 0
                    val underline = LE.u8(d, p + 11) != 0
                    val strike = LE.u8(d, p + 12) != 0
                    val cs = LE.u8(d, p + 13)
                    val nameStart = p + 18
                    var nameEnd = nameStart
                    while (nameEnd < pos + bytes && d[nameEnd] != 0.toByte()) nameEnd++
                    val family = String(d, nameStart, nameEnd - nameStart, MetafileUtil.charset(cs)).takeIf { it.isNotBlank() }
                    addObject(MetaFont(family, h, weight >= 600, italic, underline, strike, esc, cs))
                }
                // Reserve object-table slots for unhandled CREATE* records so handle indices stay aligned.
                0x00F7, 0x06FF, 0x0142, 0x01F9, 0x06FE -> addObject(Unit)
                0x012D -> if (bytes >= 8) { // SELECTOBJECT
                    when (val obj = objects.getOrNull(LE.u16(d, p))) {
                        is MetaPen -> state.pen = obj
                        is MetaBrush -> state.brush = obj
                        is MetaFont -> state.font = obj
                    }
                }
                0x01F0 -> if (bytes >= 8) {
                    val idx = LE.u16(d, p)
                    if (idx in objects.indices) objects[idx] = null
                }
                0x0214 -> if (bytes >= 10) { // MOVETO
                    state.curY = state.mapY(LE.i16(d, p).toFloat())
                    state.curX = state.mapX(LE.i16(d, p + 2).toFloat())
                }
                0x0213 -> if (bytes >= 10) { // LINETO
                    val y = state.mapY(LE.i16(d, p).toFloat())
                    val x = state.mapX(LE.i16(d, p + 2).toFloat())
                    activePen()?.let { sink.drawLine(state.curX, state.curY, x, y, it) }
                    state.curX = x; state.curY = y
                }
                0x0325, 0x0324 -> if (bytes >= 8) { // POLYLINE / POLYGON
                    val cnt = LE.u16(d, p).coerceAtMost((bytes - 8) / 4)
                    val pts = FloatArray(cnt * 2)
                    for (i in 0 until cnt) {
                        pts[i * 2] = state.mapX(LE.i16(d, p + 2 + i * 4).toFloat())
                        pts[i * 2 + 1] = state.mapY(LE.i16(d, p + 4 + i * 4).toFloat())
                    }
                    if (func == 0x0325) {
                        activePen()?.let { sink.drawPolyline(pts, it) }
                    } else if (cnt >= 2) {
                        val cmds = ArrayList<PathCmd>(cnt + 1)
                        cmds.add(PathCmd.MoveTo(pts[0], pts[1]))
                        for (i in 1 until cnt) cmds.add(PathCmd.LineTo(pts[i * 2], pts[i * 2 + 1]))
                        cmds.add(PathCmd.Close)
                        sink.drawPath(cmds, activePen(), activeBrush(), state.evenOdd)
                    }
                }
                0x0538 -> if (bytes >= 8) { // POLYPOLYGON
                    val nPolys = LE.u16(d, p)
                    var q = p + 2 + nPolys * 2
                    if (q <= pos + bytes) {
                        val cmds = ArrayList<PathCmd>()
                        for (k in 0 until nPolys) {
                            val cnt = LE.u16(d, p + 2 + k * 2)
                            if (q + cnt * 4 > pos + bytes) break
                            if (cnt >= 2) {
                                cmds.add(PathCmd.MoveTo(state.mapX(LE.i16(d, q).toFloat()), state.mapY(LE.i16(d, q + 2).toFloat())))
                                for (i in 1 until cnt) {
                                    cmds.add(PathCmd.LineTo(state.mapX(LE.i16(d, q + i * 4).toFloat()), state.mapY(LE.i16(d, q + i * 4 + 2).toFloat())))
                                }
                                cmds.add(PathCmd.Close)
                            }
                            q += cnt * 4
                        }
                        if (cmds.isNotEmpty()) sink.drawPath(cmds, activePen(), activeBrush(), state.evenOdd)
                    }
                }
                0x041B -> if (bytes >= 14) { // RECTANGLE
                    val b = state.mapY(LE.i16(d, p).toFloat()); val r = state.mapX(LE.i16(d, p + 2).toFloat())
                    val t = state.mapY(LE.i16(d, p + 4).toFloat()); val l = state.mapX(LE.i16(d, p + 6).toFloat())
                    sink.drawRect(l, t, r, b, 0f, 0f, activePen(), activeBrush())
                }
                0x061C -> if (bytes >= 18) { // ROUNDRECT
                    val eh = abs(state.scaleY(LE.i16(d, p) / 2f)); val ew = abs(state.scaleX(LE.i16(d, p + 2) / 2f))
                    val b = state.mapY(LE.i16(d, p + 4).toFloat()); val r = state.mapX(LE.i16(d, p + 6).toFloat())
                    val t = state.mapY(LE.i16(d, p + 8).toFloat()); val l = state.mapX(LE.i16(d, p + 10).toFloat())
                    sink.drawRect(l, t, r, b, ew, eh, activePen(), activeBrush())
                }
                0x0418 -> if (bytes >= 14) { // ELLIPSE
                    val b = state.mapY(LE.i16(d, p).toFloat()); val r = state.mapX(LE.i16(d, p + 2).toFloat())
                    val t = state.mapY(LE.i16(d, p + 4).toFloat()); val l = state.mapX(LE.i16(d, p + 6).toFloat())
                    sink.drawOval(l, t, r, b, activePen(), activeBrush())
                }
                0x0817, 0x081A, 0x0830 -> if (bytes >= 22) { // ARC, PIE, CHORD
                    val y2 = state.mapY(LE.i16(d, p).toFloat()); val x2 = state.mapX(LE.i16(d, p + 2).toFloat())
                    val y1 = state.mapY(LE.i16(d, p + 4).toFloat()); val x1 = state.mapX(LE.i16(d, p + 6).toFloat())
                    val b = state.mapY(LE.i16(d, p + 8).toFloat()); val r = state.mapX(LE.i16(d, p + 10).toFloat())
                    val t = state.mapY(LE.i16(d, p + 12).toFloat()); val l = state.mapX(LE.i16(d, p + 14).toFloat())
                    val (start, sweep) = MetafileUtil.arcAngles(l, t, r, b, x1, y1, x2, y2)
                    val mode = when (func) { 0x081A -> 1; 0x0830 -> 2; else -> 0 }
                    sink.drawArc(l, t, r, b, start, sweep, mode, activePen(), if (mode > 0) activeBrush() else null)
                }
                0x0521 -> if (bytes >= 12) { // TEXTOUT
                    val len = LE.u16(d, p)
                    val padded = (len + 1) and 1.inv()
                    if (p + 2 + padded + 4 <= pos + bytes) {
                        val s = String(d, p + 2, len, MetafileUtil.charset(state.font.charset))
                        val y = state.mapY(LE.i16(d, p + 2 + padded).toFloat())
                        val x = state.mapX(LE.i16(d, p + 4 + padded).toFloat())
                        if (s.isNotEmpty()) sink.drawText(x, y, s, state.mappedFont(), state.textColor, state.textAlign, if (state.bgOpaque) state.bgColor else null)
                    }
                }
                0x0A32 -> if (bytes >= 14) { // EXTTEXTOUT
                    val y = state.mapY(LE.i16(d, p).toFloat())
                    val x = state.mapX(LE.i16(d, p + 2).toFloat())
                    val len = LE.i16(d, p + 4).coerceAtLeast(0)
                    val opts = LE.u16(d, p + 6)
                    val strOff = p + 8 + if (opts and 0x0006 != 0) 8 else 0
                    if (len > 0 && strOff + len <= pos + bytes) {
                        val s = String(d, strOff, len, MetafileUtil.charset(state.font.charset))
                        if (s.isNotEmpty()) sink.drawText(x, y, s, state.mappedFont(), state.textColor, state.textAlign, if (state.bgOpaque) state.bgColor else null)
                    }
                }
                0x0F43 -> if (bytes >= 28) { // STRETCHDIB
                    val dh = state.scaleY(LE.i16(d, p + 14).toFloat())
                    val dw = state.scaleX(LE.i16(d, p + 16).toFloat())
                    val dy = state.mapY(LE.i16(d, p + 18).toFloat())
                    val dx = state.mapX(LE.i16(d, p + 20).toFloat())
                    val dibOff = p + 22
                    MetafileUtil.dibToBmp(d, dibOff, pos + bytes - dibOff)
                        ?.let { sink.drawBitmap(it, dx, dy, dx + dw, dy + dh) }
                }
                0x0B41 -> if (bytes >= 26) { // DIBSTRETCHBLT
                    val dh = state.scaleY(LE.i16(d, p + 12).toFloat())
                    val dw = state.scaleX(LE.i16(d, p + 14).toFloat())
                    val dy = state.mapY(LE.i16(d, p + 16).toFloat())
                    val dx = state.mapX(LE.i16(d, p + 18).toFloat())
                    val dibOff = p + 20
                    MetafileUtil.dibToBmp(d, dibOff, pos + bytes - dibOff)
                        ?.let { sink.drawBitmap(it, dx, dy, dx + dw, dy + dh) }
                }
                0x0940 -> if (bytes >= 22) { // DIBBITBLT
                    val dh = state.scaleY(LE.i16(d, p + 8).toFloat())
                    val dw = state.scaleX(LE.i16(d, p + 10).toFloat())
                    val dy = state.mapY(LE.i16(d, p + 12).toFloat())
                    val dx = state.mapX(LE.i16(d, p + 14).toFloat())
                    val dibOff = p + 16
                    MetafileUtil.dibToBmp(d, dibOff, pos + bytes - dibOff)
                        ?.let { sink.drawBitmap(it, dx, dy, dx + dw, dy + dh) }
                }
                0x061D -> if (bytes >= 18) { // PATBLT
                    val rop = LE.i32(d, p)
                    val h = state.scaleY(LE.i16(d, p + 4).toFloat())
                    val w = state.scaleX(LE.i16(d, p + 6).toFloat())
                    val y = state.mapY(LE.i16(d, p + 8).toFloat())
                    val x = state.mapX(LE.i16(d, p + 10).toFloat())
                    val brush = when (rop) {
                        0x00F00021 -> activeBrush()
                        0x00FF0062 -> MetaBrush(0xFFFFFFFF.toInt())
                        0x00000042 -> MetaBrush(0xFF000000.toInt())
                        else -> null
                    }
                    brush?.let { sink.drawRect(x, y, x + w, y + h, 0f, 0f, null, it) }
                }
            }
            pos += bytes
        }
        return true
    }
}
