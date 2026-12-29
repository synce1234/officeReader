package com.officeviewer

import com.officeviewer.internal.docx.DocxEditSession
import com.officeviewer.model.PictureLook
import com.officeviewer.model.TextWrap
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.WrapPoint
import com.officeviewer.ui.OfficeEditState
import com.officeviewer.ui.SaveResult
import kotlinx.coroutines.runBlocking
import org.junit.Assert.assertEquals
import org.junit.Assert.assertNotNull
import org.junit.Assert.assertTrue
import org.junit.Rule
import org.junit.Test
import org.junit.rules.TemporaryFolder
import java.io.File
import java.util.Base64
import java.util.zip.ZipEntry
import java.util.zip.ZipFile
import java.util.zip.ZipOutputStream

/** Turned, mirrored and cut pictures of Word files. The files are made here, not by Word. */
class DocxPictureTest {
    @get:Rule
    val tmp = TemporaryFolder()

    private val png = Base64.getDecoder().decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==")

    /** A file with [body] after "Chữ" in a paragraph and the picture as rId7, for Word of [mode]. */
    private fun docx(body: String, mode: Int = 15): File {
        val out = File.createTempFile("made_", ".docx", tmp.root)
        val rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        ZipOutputStream(out.outputStream()).use { z ->
            fun put(name: String, bytes: ByteArray) {
                z.putNextEntry(ZipEntry(name))
                z.write(bytes)
                z.closeEntry()
            }
            put("[Content_Types].xml", """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>""".toByteArray())
            put("_rels/.rels", """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="$rel/officeDocument" Target="word/document.xml"/></Relationships>""".toByteArray())
            put("word/_rels/document.xml.rels", """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId7" Type="$rel/image" Target="media/a.png"/><Relationship Id="rId8" Type="$rel/settings" Target="settings.xml"/></Relationships>""".toByteArray())
            put("word/settings.xml", """<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="$mode"/></w:compat></w:settings>""".toByteArray())
            put("word/media/a.png", png)
            put(
                "word/document.xml",
                """<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="$rel" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:v="urn:schemas-microsoft-com:vml"><w:body><w:p><w:r><w:t>Chữ</w:t></w:r><w:r>$body</w:r></w:p></w:body></w:document>""".toByteArray(),
            )
        }
        return out
    }

    private fun emu(pt: Int) = pt * 12700

    /** The picture, 100 by 40 points. */
    private fun picture(xfrm: String, crop: String = "") =
        """<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="a"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId7"/>$crop<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm $xfrm><a:off x="0" y="0"/><a:ext cx="${emu(100)}" cy="${emu(40)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>"""

    private fun inline(xfrm: String, crop: String = "", effect: Int = 0) =
        """<w:drawing><wp:inline><wp:extent cx="${emu(100)}" cy="${emu(40)}"/><wp:effectExtent l="0" t="${emu(effect)}" r="0" b="${emu(effect)}"/><wp:docPr id="1" name="a"/>${picture(xfrm, crop)}</wp:inline></w:drawing>"""

    private fun objects(d: WordDocument) = d.blocks.filterIsInstance<WordParagraph>().flatMap { it.inlines }.filter { it !is WordInline.Text }
    private fun open(f: File) = objects(OfficeReader.read(f) as WordDocument).single()
    private fun image(body: String, mode: Int = 15) = open(docx(body, mode)) as WordInline.Image
    private fun WordInline.Image.room() = listOf(look.roomWidth(widthPt), look.roomHeight(heightPt))

    private val cut = """<a:srcRect l="10000" t="20000" r="30000" b="-5000"/>"""

    @Test
    fun cutPictureKeepsItsSize() {
        val i = image(inline("", cut))
        assertEquals(PictureLook(0.1f, 0.2f, 0.3f, -0.05f), i.look)
        assertEquals(listOf(100f, 40f), listOf(i.widthPt, i.heightPt))
        assertEquals(PictureLook.PLAIN, image(inline("")).look)
    }

    /** As LibreOffice found out of Word: the frame of one on its side lies too, and files add to it what more it needs. */
    @Test
    fun turnedPictureHasTheRoomThatWordGivesIt() {
        val i = image(inline("""rot="5400000" flipV="1""""))
        assertEquals(listOf(90f, false, true), listOf(i.look.rotation, i.look.flipH, i.look.flipV))
        assertEquals(listOf(100f, 40f), listOf(i.widthPt, i.heightPt))
        assertEquals(listOf(40f, 100f), i.room())
        assertEquals("a little turned", listOf(100f, 60f), image(inline("""rot="1200000"""", effect = 10)).room())
        assertEquals("upside down", listOf(100f, 40f), image(inline("""rot="10800000"""")).room())
        assertEquals("Word 2007 counts from the picture before it is turned", listOf(100f, 100f), image(inline("""rot="16200000"""", effect = 30), mode = 12).room())
    }

    @Test
    fun outlineTurnsWithThePicture() {
        val anchor = """<w:drawing><wp:anchor behindDoc="0" relativeHeight="5"><wp:positionH relativeFrom="column"><wp:posOffset>${emu(60)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>${emu(50)}</wp:posOffset></wp:positionV><wp:extent cx="${emu(100)}" cy="${emu(40)}"/>""" +
            """<wp:wrapTight wrapText="bothSides"><wp:wrapPolygon><wp:start x="0" y="0"/><wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="21600"/></wp:wrapPolygon></wp:wrapTight><wp:docPr id="1" name="a"/>${picture("""rot="5400000"""")}</wp:anchor></w:drawing>"""
        val f = open(docx(anchor)) as WordInline.Floating
        assertEquals("the place is that of the picture before it is turned", listOf(60f, 50f, 100f, 40f), listOf(f.xPt, f.yPt, f.widthPt, f.heightPt))
        assertEquals(TextWrap.Kind.TIGHT, f.wrap!!.kind)
        // The top left corner goes to the top right one, that to the bottom right, and the bottom left to the top left.
        assertEquals(listOf(WrapPoint(1f, 0f), WrapPoint(1f, 1f), WrapPoint(0f, 0f)), f.wrap!!.outline!!.map { WrapPoint(Math.round(it.x * 1000) / 1000f + 0f, Math.round(it.y * 1000) / 1000f + 0f) })
    }

    @Test
    fun readsThemInTheOlderWay() {
        val i = image("""<w:pict><v:shape type="#_x0000_t75" style="width:100pt;height:40pt;rotation:270;flip:x"><v:imagedata r:id="rId7" cropleft="6554f" cropbottom=".25"/></v:shape></w:pict>""")
        assertEquals(listOf(270f, true, false), listOf(i.look.rotation, i.look.flipH, i.look.flipV))
        assertEquals(listOf(100, 0, 0, 250), with(i.look) { listOf(cropLeft, cropTop, cropRight, cropBottom).map { Math.round(it * 1000) } })
        assertEquals(listOf(40f, 100f), i.room())
    }

    @Test
    fun editingTheTextBesideKeepsThem() {
        val source = docx(inline("""rot="5400000" flipH="1"""", cut))
        val base = File(tmp.root, "base.docx").also { source.copyTo(it) }
        val session = DocxEditSession(base)
        val state = OfficeEditState(enabled = true, commentAuthor = "T").apply {
            attach(session, file = source, uri = null, fileName = source.name, overwriteAllowed = true, appCacheDir = tmp.root)
        }
        val first = (state.document as WordDocument).blocks.filterIsInstance<WordParagraph>().first()
        assertNotNull(state.setParagraphText(first.source!!, state.paragraphText(first.source!!)!!.replace("Chữ", "Chữ mới")))
        val shown = objects(state.document as WordDocument).single() as WordInline.Image
        val out = File(tmp.root, "out.docx")
        assertEquals(SaveResult.Saved, runBlocking { state.saveTo(out, tmp.root) })
        val saved = open(out) as WordInline.Image
        assertEquals(shown.look, saved.look)
        assertEquals(PictureLook(0.1f, 0.2f, 0.3f, -0.05f, 90f, flipH = true).withRoom(100f, 40f), saved.look)
        val xml = ZipFile(out).use { z -> z.getInputStream(z.getEntry("word/document.xml")).readBytes().decodeToString() }
        assertTrue(xml, "Chữ mới" in xml)
    }

    @Test
    fun saysWhetherItIsPlacedInItsCell() {
        fun inCell(said: String, h: String = "column", mode: Int = 14): Boolean {
            val anchor = """<w:drawing><wp:anchor behindDoc="0" $said><wp:positionH relativeFrom="$h"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="${emu(100)}" cy="${emu(40)}"/><wp:wrapNone/><wp:docPr id="1" name="a"/>${picture("")}</wp:anchor></w:drawing>"""
            return (open(docx(anchor, mode)) as WordInline.Floating).inCell
        }
        assertTrue(inCell(""))
        assertTrue(inCell("""layoutInCell="1""""))
        assertEquals(false, inCell("""layoutInCell="0""""))
        assertTrue("since Word 2013 it always is", inCell("""layoutInCell="0"""", mode = 15))
        assertTrue(inCell("""layoutInCell="0"""", h = "character"))
        val vml = { more: String -> """<w:pict><v:shape type="#_x0000_t75" style="position:absolute;width:100pt;height:40pt" xmlns:o="urn:schemas-microsoft-com:office:office" $more><v:imagedata r:id="rId7"/></v:shape></w:pict>""" }
        assertEquals(listOf(true, false), listOf("", """o:allowincell="f"""").map { (open(docx(vml(it), 12)) as WordInline.Floating).inCell })
    }
}
