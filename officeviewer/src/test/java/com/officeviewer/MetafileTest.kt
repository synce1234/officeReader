package com.officeviewer

import com.officeviewer.internal.doc.Blip
import com.officeviewer.internal.metafile.EmfParser
import com.officeviewer.internal.metafile.MetaBrush
import com.officeviewer.internal.metafile.MetaFont
import com.officeviewer.internal.metafile.MetaPen
import com.officeviewer.internal.metafile.MetafileSink
import com.officeviewer.internal.metafile.PathCmd
import com.officeviewer.internal.metafile.WmfParser
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertNotNull
import org.junit.Assert.assertNull
import org.junit.Assert.assertTrue
import org.junit.Test
import java.io.ByteArrayOutputStream
import java.io.File
import java.nio.ByteBuffer
import java.nio.ByteOrder
import java.util.zip.Deflater

class MetafileTest {
    private fun resource(name: String): File = File(javaClass.classLoader!!.getResource(name)!!.toURI())

    private class RecordingSink : MetafileSink {
        val ops = ArrayList<String>()
        val texts = ArrayList<String>()
        val bitmaps = ArrayList<ByteArray>()

        override fun setWorldMatrix(m11: Float, m12: Float, m21: Float, m22: Float, dx: Float, dy: Float) { ops.add("matrix") }
        override fun clipRect(left: Float, top: Float, right: Float, bottom: Float) { ops.add("clip") }
        override fun resetClip() { ops.add("resetClip") }
        override fun drawLine(x1: Float, y1: Float, x2: Float, y2: Float, pen: MetaPen) { ops.add("line:${pen.style}") }
        override fun drawPolyline(points: FloatArray, pen: MetaPen) { ops.add("polyline:${points.size / 2}") }
        override fun drawPath(cmds: List<PathCmd>, pen: MetaPen?, brush: MetaBrush?, evenOdd: Boolean) { ops.add("path:${cmds.size}") }
        override fun drawRect(left: Float, top: Float, right: Float, bottom: Float, rx: Float, ry: Float, pen: MetaPen?, brush: MetaBrush?) {
            ops.add(if (rx > 0f || ry > 0f) "roundRect" else "rect")
        }
        override fun drawOval(left: Float, top: Float, right: Float, bottom: Float, pen: MetaPen?, brush: MetaBrush?) { ops.add("oval") }
        override fun drawArc(left: Float, top: Float, right: Float, bottom: Float, startAngleDeg: Float, sweepAngleDeg: Float, mode: Int, pen: MetaPen?, brush: MetaBrush?) {
            ops.add("arc:$mode")
        }
        override fun drawText(x: Float, y: Float, text: String, font: MetaFont, color: Int, align: Int, bgColor: Int?) {
            ops.add("text")
            texts.add(text)
        }
        override fun drawBitmap(bmpBytes: ByteArray, dstLeft: Float, dstTop: Float, dstRight: Float, dstBottom: Float) {
            ops.add("bitmap")
            bitmaps.add(bmpBytes)
        }
    }

    @Test
    fun docxEmfAndWmfImages() {
        val doc = OfficeReader.read(resource("metafiles.docx")) as WordDocument
        val images = doc.blocks.filterIsInstance<WordParagraph>()
            .flatMap { it.inlines.filterIsInstance<WordInline.Image>() }
            .map { it.image }
        assertEquals(listOf("emf", "wmf"), images.map { it.format })
        assertTrue(images.all { it.isRenderable })

        // EMF playback
        val emf = images[0].bytes
        val eb = EmfParser.bounds(emf)!!
        assertEquals(400f, eb.width, 0.1f)
        assertEquals(240f, eb.height, 0.1f)
        val eSink = RecordingSink()
        assertTrue(EmfParser.play(emf, eSink))
        assertTrue(eSink.ops.contains("roundRect"))
        assertTrue(eSink.ops.contains("oval"))
        assertTrue(eSink.ops.contains("line:1")) // dashed pen
        assertTrue(eSink.ops.any { it.startsWith("path:") })
        assertEquals(listOf("Biểu đồ EMF"), eSink.texts)
        assertEquals(1, eSink.bitmaps.size)
        assertEquals('B'.code.toByte(), eSink.bitmaps[0][0])
        assertEquals('M'.code.toByte(), eSink.bitmaps[0][1])

        // WMF playback
        val wmf = images[1].bytes
        val wb = WmfParser.bounds(wmf)!!
        assertEquals(400f, wb.width, 0.1f)
        assertEquals(200f, wb.height, 0.1f)
        val wSink = RecordingSink()
        assertTrue(WmfParser.play(wmf, wSink))
        assertTrue(wSink.ops.contains("rect"))
        assertTrue(wSink.ops.contains("polyline:4"))
        assertTrue(wSink.ops.any { it.startsWith("path:") }) // triangle polygon
        assertEquals(listOf("WMF Vector"), wSink.texts)
        assertEquals(1, wSink.bitmaps.size)
        assertEquals('B'.code.toByte(), wSink.bitmaps[0][0])
        assertEquals('M'.code.toByte(), wSink.bitmaps[0][1])
    }

    @Test
    fun blipDecodesCompressedEmfAndRawWmf() {
        val doc = OfficeReader.read(resource("metafiles.docx")) as WordDocument
        val images = doc.blocks.filterIsInstance<WordParagraph>()
            .flatMap { it.inlines.filterIsInstance<WordInline.Image>() }
            .map { it.image }
        val emfRaw = images[0].bytes
        val wmfRaw = images[1].bytes

        // Compressed OfficeArtBlipEMF (0xF01A, inst 0x3D4)
        val def = Deflater()
        def.setInput(emfRaw)
        def.finish()
        val comp = ByteArrayOutputStream()
        val tmp = ByteArray(1024)
        while (!def.finished()) comp.write(tmp, 0, def.deflate(tmp))
        def.end()
        val emfComp = comp.toByteArray()
        val emfBlip = buildMetafileBlip(0x3D4, 0xF01A, emfRaw.size, emfComp, compressed = true)
        val decodedEmf = Blip.decode(emfBlip, 0)
        assertNotNull(decodedEmf)
        assertEquals("emf", decodedEmf!!.format)
        assertTrue(emfRaw.contentEquals(decodedEmf.bytes))

        // Uncompressed OfficeArtBlipWMF (0xF01B, inst 0x216)
        val wmfBlip = buildMetafileBlip(0x216, 0xF01B, wmfRaw.size, wmfRaw, compressed = false)
        val decodedWmf = Blip.decode(wmfBlip, 0)
        assertNotNull(decodedWmf)
        assertEquals("wmf", decodedWmf!!.format)
        assertTrue(wmfRaw.contentEquals(decodedWmf.bytes))
    }

    @Test
    fun malformedMetafilesFailCleanly() {
        val junk = ByteArray(64) { it.toByte() }
        assertNull(EmfParser.bounds(junk))
        assertNull(WmfParser.bounds(junk))
        assertFalse(EmfParser.play(junk, RecordingSink()))
        assertFalse(WmfParser.play(junk, RecordingSink()))
    }

    @Test
    fun gdiOriginAppliesWithoutViewportExt() {
        val state = com.officeviewer.internal.metafile.GdiState()
        state.winOrgX = 112f
        state.winOrgY = 64f
        state.hasWindowExt = true
        state.winExtX = 706f
        state.winExtY = 578f
        // Without SetViewportExtEx (MM_TEXT), origin still translates logical coordinates.
        assertEquals(0f, state.mapX(112f), 0.01f)
        assertEquals(704f, state.mapX(816f), 0.01f)
        assertEquals(0f, state.mapY(64f), 0.01f)
        assertEquals(576f, state.mapY(640f), 0.01f)
        assertEquals("Shift_JIS", com.officeviewer.internal.metafile.MetafileUtil.charset(128).name())
        assertEquals("windows-1258", com.officeviewer.internal.metafile.MetafileUtil.charset(163).name())
    }

    private fun buildMetafileBlip(inst: Int, type: Int, rawSize: Int, payload: ByteArray, compressed: Boolean): ByteArray {
        val bodySize = 16 + 34 + payload.size
        val buf = ByteBuffer.allocate(8 + bodySize).order(ByteOrder.LITTLE_ENDIAN)
        buf.putShort((inst shl 4).toShort())
        buf.putShort(type.toShort())
        buf.putInt(bodySize)
        buf.put(ByteArray(16)) // rgbUid1
        buf.putInt(rawSize)    // cb
        buf.put(ByteArray(24)) // rcBounds + ptSize
        buf.putInt(payload.size) // cbSave
        buf.put((if (compressed) 0x00 else 0xFE).toByte())
        buf.put(0xFE.toByte())
        buf.put(payload)
        return buf.array()
    }
}
