package com.officeviewer.ui

import android.graphics.Bitmap
import android.graphics.BitmapFactory
import android.graphics.Canvas
import android.graphics.DashPathEffect
import android.graphics.Matrix
import android.graphics.Paint
import android.graphics.Path
import android.graphics.RectF
import android.graphics.Typeface
import com.officeviewer.internal.metafile.EmfParser
import com.officeviewer.internal.metafile.MetaBrush
import com.officeviewer.internal.metafile.MetaFont
import com.officeviewer.internal.metafile.MetaPen
import com.officeviewer.internal.metafile.MetafileSink
import com.officeviewer.internal.metafile.PathCmd
import com.officeviewer.internal.metafile.WmfParser
import kotlin.math.max
import kotlin.math.min
import kotlin.math.roundToInt

/** Renders EMF and WMF metafiles to an Android [Bitmap] via [EmfParser] and [WmfParser]. */
internal object MetafileRenderer {
    fun render(bytes: ByteArray, format: String, maxDim: Int = 2048): Bitmap? {
        val emf = format == "emf"
        val bounds = (if (emf) EmfParser.bounds(bytes) else WmfParser.bounds(bytes))?.takeIf { it.isValid } ?: return null
        val targetMax = min(maxDim, max(768, max(bounds.width, bounds.height).roundToInt())).coerceAtLeast(1)
        val scale = targetMax / max(bounds.width, bounds.height)
        val w = (bounds.width * scale).roundToInt().coerceIn(1, maxDim)
        val h = (bounds.height * scale).roundToInt().coerceIn(1, maxDim)
        val bmp = try {
            Bitmap.createBitmap(w, h, Bitmap.Config.ARGB_8888)
        } catch (_: OutOfMemoryError) {
            return null
        }
        val canvas = Canvas(bmp)
        val base = Matrix().apply {
            postTranslate(-bounds.left, -bounds.top)
            postScale(w / bounds.width, h / bounds.height)
        }
        val sink = AndroidMetafileSink(canvas, base, minStroke = 1f / scale)
        val ok = runCatching {
            if (emf) EmfParser.play(bytes, sink) else WmfParser.play(bytes, sink)
        }.getOrDefault(false)
        if (!ok) {
            bmp.recycle()
            return null
        }
        return bmp
    }
}

private class AndroidMetafileSink(
    private val canvas: Canvas,
    private val baseMatrix: Matrix,
    private val minStroke: Float,
) : MetafileSink {
    private val world = Matrix()
    private val combined = Matrix()
    private val strokePaint = Paint(Paint.ANTI_ALIAS_FLAG).apply {
        style = Paint.Style.STROKE
        strokeCap = Paint.Cap.ROUND
        strokeJoin = Paint.Join.MITER
    }
    private val fillPaint = Paint(Paint.ANTI_ALIAS_FLAG).apply { style = Paint.Style.FILL }
    private val textPaint = Paint(Paint.ANTI_ALIAS_FLAG)
    private val bmpPaint = Paint(Paint.ANTI_ALIAS_FLAG or Paint.FILTER_BITMAP_FLAG)
    private var clipSave: Int = canvas.save()

    init {
        applyMatrix()
    }

    private fun applyMatrix() {
        combined.set(world)
        combined.postConcat(baseMatrix)
        canvas.setMatrix(combined)
    }

    private fun setupPen(pen: MetaPen): Paint {
        strokePaint.color = pen.color
        val w = if (pen.width <= 0f) minStroke else max(pen.width, minStroke)
        strokePaint.strokeWidth = w
        strokePaint.pathEffect = when (pen.style) {
            1 -> DashPathEffect(floatArrayOf(w * 4f, w * 2f), 0f)
            2 -> DashPathEffect(floatArrayOf(w, w * 2f), 0f)
            3 -> DashPathEffect(floatArrayOf(w * 4f, w * 2f, w, w * 2f), 0f)
            4 -> DashPathEffect(floatArrayOf(w * 4f, w * 2f, w, w * 2f, w, w * 2f), 0f)
            else -> null
        }
        return strokePaint
    }

    private fun setupBrush(brush: MetaBrush): Paint {
        fillPaint.color = brush.color
        return fillPaint
    }

    private fun rect(l: Float, t: Float, r: Float, b: Float) = RectF(min(l, r), min(t, b), max(l, r), max(t, b))

    override fun setWorldMatrix(m11: Float, m12: Float, m21: Float, m22: Float, dx: Float, dy: Float) {
        world.setValues(floatArrayOf(m11, m21, dx, m12, m22, dy, 0f, 0f, 1f))
        applyMatrix()
    }

    override fun clipRect(left: Float, top: Float, right: Float, bottom: Float) {
        canvas.clipRect(rect(left, top, right, bottom))
    }

    override fun resetClip() {
        canvas.restoreToCount(clipSave)
        clipSave = canvas.save()
        applyMatrix()
    }

    override fun drawLine(x1: Float, y1: Float, x2: Float, y2: Float, pen: MetaPen) {
        canvas.drawLine(x1, y1, x2, y2, setupPen(pen))
    }

    override fun drawPolyline(points: FloatArray, pen: MetaPen) {
        if (points.size < 4) return
        val p = Path()
        p.moveTo(points[0], points[1])
        for (i in 1 until points.size / 2) p.lineTo(points[i * 2], points[i * 2 + 1])
        canvas.drawPath(p, setupPen(pen))
    }

    override fun drawPath(cmds: List<PathCmd>, pen: MetaPen?, brush: MetaBrush?, evenOdd: Boolean) {
        if (cmds.isEmpty()) return
        val p = Path()
        p.fillType = if (evenOdd) Path.FillType.EVEN_ODD else Path.FillType.WINDING
        for (c in cmds) {
            when (c) {
                is PathCmd.MoveTo -> p.moveTo(c.x, c.y)
                is PathCmd.LineTo -> p.lineTo(c.x, c.y)
                is PathCmd.CubicTo -> p.cubicTo(c.x1, c.y1, c.x2, c.y2, c.x3, c.y3)
                PathCmd.Close -> p.close()
            }
        }
        brush?.let { canvas.drawPath(p, setupBrush(it)) }
        pen?.let { canvas.drawPath(p, setupPen(it)) }
    }

    override fun drawRect(left: Float, top: Float, right: Float, bottom: Float, rx: Float, ry: Float, pen: MetaPen?, brush: MetaBrush?) {
        val r = rect(left, top, right, bottom)
        if (rx > 0f || ry > 0f) {
            brush?.let { canvas.drawRoundRect(r, rx, ry, setupBrush(it)) }
            pen?.let { canvas.drawRoundRect(r, rx, ry, setupPen(it)) }
        } else {
            brush?.let { canvas.drawRect(r, setupBrush(it)) }
            pen?.let { canvas.drawRect(r, setupPen(it)) }
        }
    }

    override fun drawOval(left: Float, top: Float, right: Float, bottom: Float, pen: MetaPen?, brush: MetaBrush?) {
        val r = rect(left, top, right, bottom)
        brush?.let { canvas.drawOval(r, setupBrush(it)) }
        pen?.let { canvas.drawOval(r, setupPen(it)) }
    }

    override fun drawArc(
        left: Float, top: Float, right: Float, bottom: Float,
        startAngleDeg: Float, sweepAngleDeg: Float, mode: Int, pen: MetaPen?, brush: MetaBrush?,
    ) {
        val r = rect(left, top, right, bottom)
        when (mode) {
            0 -> pen?.let { canvas.drawArc(r, startAngleDeg, sweepAngleDeg, false, setupPen(it)) }
            1 -> {
                brush?.let { canvas.drawArc(r, startAngleDeg, sweepAngleDeg, true, setupBrush(it)) }
                pen?.let { canvas.drawArc(r, startAngleDeg, sweepAngleDeg, true, setupPen(it)) }
            }
            else -> {
                val p = Path()
                p.addArc(r, startAngleDeg, sweepAngleDeg)
                p.close()
                brush?.let { canvas.drawPath(p, setupBrush(it)) }
                pen?.let { canvas.drawPath(p, setupPen(it)) }
            }
        }
    }

    override fun drawText(x: Float, y: Float, text: String, font: MetaFont, color: Int, align: Int, bgColor: Int?) {
        val style = (if (font.bold) Typeface.BOLD else 0) or (if (font.italic) Typeface.ITALIC else 0)
        val baseFamily = when {
            font.family == null -> Typeface.SANS_SERIF
            font.family.contains("Times", true) || font.family.contains("Serif", true) || font.family.contains("Cambria", true) -> Typeface.SERIF
            font.family.contains("Courier", true) || font.family.contains("Consolas", true) || font.family.contains("Mono", true) -> Typeface.MONOSPACE
            else -> Typeface.SANS_SERIF
        }
        textPaint.typeface = Typeface.create(baseFamily, style)
        textPaint.textSize = font.height
        textPaint.color = color
        textPaint.isUnderlineText = font.underline
        textPaint.isStrikeThruText = font.strike
        textPaint.textAlign = when (align and 0x06) {
            0x06 -> Paint.Align.CENTER
            0x02 -> Paint.Align.RIGHT
            else -> Paint.Align.LEFT
        }
        val fm = textPaint.fontMetrics
        val baseline = when (align and 0x18) {
            0x18 -> y
            0x08 -> y - fm.descent
            else -> y - fm.ascent
        }
        canvas.save()
        if (font.escapementDeg != 0f) canvas.rotate(-font.escapementDeg, x, y)
        if (bgColor != null) {
            val w = textPaint.measureText(text)
            val left = when (textPaint.textAlign) {
                Paint.Align.CENTER -> x - w / 2f
                Paint.Align.RIGHT -> x - w
                else -> x
            }
            fillPaint.color = bgColor
            canvas.drawRect(left, baseline + fm.ascent, left + w, baseline + fm.descent, fillPaint)
        }
        canvas.drawText(text, x, baseline, textPaint)
        canvas.restore()
    }

    override fun drawBitmap(bmpBytes: ByteArray, dstLeft: Float, dstTop: Float, dstRight: Float, dstBottom: Float) {
        val bmp = BitmapFactory.decodeByteArray(bmpBytes, 0, bmpBytes.size) ?: return
        try {
            canvas.drawBitmap(bmp, null, rect(dstLeft, dstTop, dstRight, dstBottom), bmpPaint)
        } finally {
            bmp.recycle()
        }
    }
}
