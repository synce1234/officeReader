package com.officeviewer.ui.chart

import android.graphics.Bitmap
import android.graphics.Canvas
import android.graphics.Paint
import android.graphics.Path
import android.graphics.RectF
import android.util.LruCache
import com.officeviewer.internal.chart.SurfaceBands
import com.officeviewer.internal.chart.SurfaceGeometry
import com.officeviewer.internal.chart.SurfaceGrid
import com.officeviewer.internal.chart.SurfaceProjection
import com.officeviewer.model.ChartPlot
import kotlin.math.ceil
import kotlin.math.log2
import kotlin.math.max
import kotlin.math.min
import kotlin.math.pow
import kotlin.math.sqrt

/**
 * Draws the colored sheet of surface charts. A sheet can be thousands of small shapes, too many
 * to draw again for every frame while scrolling, so each one is kept as a picture and only
 * redrawn when it gets a new size or is zoomed in noticeably.
 */
internal class SurfaceRenderer {

    /** How the sheet is placed: projected points times ([scaleX], [scaleY]) plus ([dx], [dy]) are points of the picture. */
    class Placement(
        val projection: SurfaceProjection,
        val scaleX: Double,
        val scaleY: Double,
        val dx: Double,
        val dy: Double,
        val width: Float,
        val height: Float,
        val flat: Boolean,
        val reverseX: Boolean,
        val reverseZ: Boolean,
        /** Where a value lies along the height of the box. */
        val level: (Double) -> Double,
    )

    private data class Key(val plot: ChartPlot, val width: Float, val height: Float, val density: Float)

    private val pictures = object : LruCache<Key, Bitmap>(MAX_BYTES) {
        override fun sizeOf(key: Key, value: Bitmap) = value.byteCount
    }
    private val filter = Paint(Paint.FILTER_BITMAP_FLAG)

    /** Draws at ([x], [y]) in points, [px] being the size of a pixel. */
    fun draw(canvas: Canvas, plot: ChartPlot, bands: SurfaceBands, place: Placement, x: Float, y: Float, px: Float) {
        // Densities in steps, so that zooming does not redraw for every frame.
        val wanted = 2.0.pow(ceil(log2(1.0 / px) * 2 - 0.01) / 2)
        val density = min(wanted, sqrt(MAX_PIXELS / (place.width * place.height).toDouble())).toFloat()
        val key = Key(plot, place.width, place.height, density)
        val picture = pictures.get(key) ?: render(plot, bands, place, density).also { pictures.put(key, it) }
        canvas.drawBitmap(picture, null, RectF(x, y, x + picture.width / density, y + picture.height / density), filter)
    }

    private fun render(plot: ChartPlot, bands: SurfaceBands, place: Placement, density: Float): Bitmap {
        val w = ceil(place.width * density).toInt().coerceAtLeast(1)
        val h = ceil(place.height * density).toInt().coerceAtLeast(1)
        val bitmap = Bitmap.createBitmap(w, h, Bitmap.Config.ARGB_8888)
        val canvas = Canvas(bitmap)
        canvas.scale(density, density)
        val categories = max(plot.categories.size, plot.series.maxOf { it.values.size })
        val grid = SurfaceGrid(plot.series.map { it.values }, categories, MAX_SIDE)
        Sheet(canvas, plot, bands, place, grid, density).draw()
        return bitmap
    }

    private class Sheet(
        val canvas: Canvas,
        val plot: ChartPlot,
        val bands: SurfaceBands,
        val place: Placement,
        val grid: SurfaceGrid,
        val density: Float,
    ) {
        val columns = grid.columns
        val rows = grid.rows
        val lowest = bands.limits.first()
        val highest = bands.limits.last()

        /** Projected grid points: x, y and value. */
        val points = DoubleArray(columns * rows * 3)
        val paint = Paint(Paint.ANTI_ALIAS_FLAG).apply {
            strokeJoin = Paint.Join.ROUND
            strokeCap = Paint.Cap.ROUND
        }
        val path = Path()
        val out = DoubleArray(2)
        val tmp = DoubleArray(24)
        val cut = DoubleArray(24)

        fun color(band: Int): Int? = plot.bandColors.let { if (it.isEmpty()) null else it[band % it.size] }

        fun put(x: Double, z: Double, v: Double, to: DoubleArray, at: Int) {
            place.projection.project(if (place.reverseX) 1 - x else x, place.level(v), if (place.reverseZ) 1 - z else z, out)
            to[at] = out[0] * place.scaleX + place.dx
            to[at + 1] = out[1] * place.scaleY + place.dy
            to[at + 2] = v
        }

        fun value(r: Int, c: Int) = grid.value(r, c).coerceIn(lowest, highest)
        fun at(r: Int, c: Int) = (r * columns + c) * 3

        fun draw() {
            for (r in 0 until rows) for (c in 0 until columns) put(grid.columnPart(c), grid.rowPart(r), value(r, c), points, at(r, c))
            when {
                plot.wireframe && place.flat -> contourLines()
                plot.wireframe -> mesh()
                else -> facets()
            }
        }

        /** The four triangles around the middle of a cell, as x, y, value triples. */
        inline fun triangles(r: Int, c: Int, order: IntArray?, t: DoubleArray, use: () -> Unit) {
            val corners = intArrayOf(at(r, c), at(r, c + 1), at(r + 1, c + 1), at(r + 1, c))
            val mean = corners.sumOf { points[it + 2] } / 4
            put((grid.columnPart(c) + grid.columnPart(c + 1)) / 2, (grid.rowPart(r) + grid.rowPart(r + 1)) / 2, mean, t, 6)
            for (k in 0 until 4) {
                val i = order?.get(k) ?: k
                System.arraycopy(points, corners[i], t, 0, 3)
                System.arraycopy(points, corners[(i + 1) % 4], t, 3, 3)
                use()
            }
        }

        fun facets() {
            val eyeX = if (place.reverseX) 1 - place.projection.eyeX else place.projection.eyeX
            val eyeZ = if (place.reverseZ) 1 - place.projection.eyeZ else place.projection.eyeZ
            val t = DoubleArray(9)
            val quad = DoubleArray(12)
            // Shapes that touch would show the background between them, so each is made a hair larger.
            paint.style = Paint.Style.FILL_AND_STROKE
            paint.strokeWidth = 0.7f / density
            // Seen from above nothing is covered, and a band can be one shape.
            val flat = if (place.flat) Array(bands.count) { Path() } else null
            val many = columns > MANY || rows > MANY
            for (r in SurfaceGeometry.backToFront(rows - 1, place.projection.eyeZ, place.reverseZ)) {
                for (c in SurfaceGeometry.backToFront(columns - 1, place.projection.eyeX, place.reverseX)) {
                    val shade = if (flat == null) shade(r, c) else 1.0
                    val v = doubleArrayOf(value(r, c), value(r, c + 1), value(r + 1, c + 1), value(r + 1, c))
                    val cell = bands.between(v.min(), v.max())
                    if (many && cell.first == cell.last) {
                        val corners = intArrayOf(at(r, c), at(r, c + 1), at(r + 1, c + 1), at(r + 1, c))
                        for (i in 0 until 4) System.arraycopy(points, corners[i], quad, i * 3, 3)
                        shape(quad, 4, cell.first, shade, flat)
                    } else {
                        val x = grid.columnPart(c) - eyeX
                        val z = grid.rowPart(r) - eyeZ
                        val order = if (flat != null) null else farthestFirst(x, z, 1.0 / (columns - 1), 1.0 / (rows - 1))
                        triangles(r, c, order, t) {
                            val lo = min(t[2], min(t[5], t[8]))
                            val hi = max(t[2], max(t[5], t[8]))
                            for (b in bands.between(lo, hi)) {
                                val n = SurfaceGeometry.clip(t, 3, bands.limits[b], bands.limits[b + 1], tmp, cut)
                                if (n >= 3) shape(cut, n, b, shade, flat)
                            }
                        }
                    }
                    if (flat == null) edges(r, c)
                }
            }
            if (flat != null) {
                for (b in flat.indices) {
                    paint.color = color(b) ?: continue
                    canvas.drawPath(flat[b], paint)
                }
                for (r in 0 until rows - 1) for (c in 0 until columns - 1) edges(r, c)
            }
        }

        /** The triangles of a cell whose first corner is ([x], [z]) away from the eye: front, right, back, left. */
        fun farthestFirst(x: Double, z: Double, w: Double, d: Double): IntArray {
            fun far(px: Double, pz: Double) = (x + w * px) * (x + w * px) + (z + d * pz) * (z + d * pz)
            val far = doubleArrayOf(far(0.5, 0.17), far(0.83, 0.5), far(0.5, 0.83), far(0.17, 0.5))
            return intArrayOf(0, 1, 2, 3).sortedByDescending { far[it] }.toIntArray()
        }

        fun shade(r: Int, c: Int): Double {
            fun level(r: Int, c: Int) = place.level(value(r, c)) * place.projection.height
            val a = level(r, c)
            val b = level(r, c + 1)
            val e = level(r + 1, c)
            val f = level(r + 1, c + 1)
            val dx = (b - a + f - e) / 2 * (columns - 1) * if (place.reverseX) -1 else 1
            val dz = (e - a + f - b) / 2 * (rows - 1) / place.projection.depth * if (place.reverseZ) -1 else 1
            return SurfaceGeometry.light(dx, dz)
        }

        fun shape(p: DoubleArray, n: Int, band: Int, shade: Double, flat: Array<Path>?) {
            val to = flat?.get(band) ?: path.apply { rewind() }
            to.moveTo(p[0].toFloat(), p[1].toFloat())
            for (i in 1 until n) to.lineTo(p[i * 3].toFloat(), p[i * 3 + 1].toFloat())
            to.close()
            if (flat != null) return
            paint.color = lit(color(band) ?: return, shade)
            canvas.drawPath(path, paint)
        }

        fun lit(color: Int, shade: Double): Int {
            fun part(shift: Int) = ((color ushr shift and 0xFF) * shade).toInt().coerceIn(0, 255) shl shift
            return (color and 0xFF000000.toInt()) or part(16) or part(8) or part(0)
        }

        /** Lines around a cell, for bands the file gives a line. */
        fun edges(r: Int, c: Int) {
            if (plot.bandLines.isEmpty()) return
            val corners = intArrayOf(at(r, c), at(r, c + 1), at(r + 1, c + 1), at(r + 1, c))
            for (i in 0 until 4) line(corners[i], corners[(i + 1) % 4]) { b, x0, y0, x1, y1 ->
                plot.bandLines[b]?.let {
                    val width = paint.strokeWidth
                    paint.color = it
                    paint.strokeWidth = 0.5f
                    canvas.drawLine(x0, y0, x1, y1, paint)
                    paint.strokeWidth = width
                }
            }
        }

        /** Cuts the line between two grid points where it goes from one band into another. */
        fun line(a: Int, b: Int, use: (band: Int, Float, Float, Float, Float) -> Unit) {
            val va = points[a + 2]
            val vb = points[b + 2]
            for (band in bands.between(min(va, vb), max(va, vb))) {
                val lo = bands.limits[band]
                val hi = bands.limits[band + 1]
                fun part(v: Double) = if (va == vb) 0.0 else ((v.coerceIn(lo, hi) - va) / (vb - va)).coerceIn(0.0, 1.0)
                val from = part(va)
                val to = if (va == vb) 1.0 else part(vb)
                fun x(t: Double) = (points[a] + (points[b] - points[a]) * t).toFloat()
                fun y(t: Double) = (points[a + 1] + (points[b + 1] - points[a + 1]) * t).toFloat()
                use(band, x(from), y(from), x(to), y(to))
            }
        }

        /** The grid itself, each piece in the color of its band; one can see through it. */
        fun mesh() {
            val paths = Array(bands.count) { Path() }
            fun add(a: Int, b: Int) = line(a, b) { band, x0, y0, x1, y1 ->
                paths[band].moveTo(x0, y0)
                paths[band].lineTo(x1, y1)
            }
            for (r in 0 until rows) for (c in 0 until columns) {
                if (c + 1 < columns) add(at(r, c), at(r, c + 1))
                if (r + 1 < rows) add(at(r, c), at(r + 1, c))
            }
            stroke(paths, 1f)
        }

        /** Lines of equal value, where one band meets the next. */
        fun contourLines() {
            val paths = Array(bands.count) { Path() }
            val t = DoubleArray(9)
            for (r in 0 until rows - 1) for (c in 0 until columns - 1) triangles(r, c, null, t) {
                for (b in 1 until bands.count) {
                    val v = bands.limits[b]
                    var n = 0
                    for (i in 0 until 3) {
                        val p = i * 3
                        val q = (i + 1) % 3 * 3
                        if ((t[p + 2] < v) == (t[q + 2] < v)) continue
                        val k = (v - t[p + 2]) / (t[q + 2] - t[p + 2])
                        val x = (t[p] + (t[q] - t[p]) * k).toFloat()
                        val y = (t[p + 1] + (t[q + 1] - t[p + 1]) * k).toFloat()
                        if (n++ == 0) paths[b].moveTo(x, y) else paths[b].lineTo(x, y)
                    }
                }
            }
            stroke(paths, 1.25f)
        }

        fun stroke(paths: Array<Path>, width: Float) {
            paint.style = Paint.Style.STROKE
            paint.strokeWidth = width
            for (b in paths.indices) {
                paint.color = color(b) ?: continue
                canvas.drawPath(paths[b], paint)
            }
        }
    }

    private companion object {
        const val MAX_BYTES = 32 * 1024 * 1024
        const val MAX_PIXELS = 4_000_000.0

        /** Most rows or columns drawn; more would be finer than the screen shows. */
        const val MAX_SIDE = 100

        /** From this many on, cells of one color are drawn whole. */
        const val MANY = 32
    }
}
