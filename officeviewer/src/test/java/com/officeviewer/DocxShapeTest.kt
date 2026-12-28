package com.officeviewer

import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.docx.DocxEditSession
import com.officeviewer.internal.docx.DocxParser
import com.officeviewer.model.Fill
import com.officeviewer.model.HAlign
import com.officeviewer.model.ShapeElement
import com.officeviewer.model.TextWrap
import com.officeviewer.model.VAlign
import com.officeviewer.model.WordBlock
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordDrawing
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.WordTable
import com.officeviewer.model.withTextBoxes
import com.officeviewer.ui.OfficeEditState
import com.officeviewer.ui.SaveResult
import kotlinx.coroutines.runBlocking
import org.junit.Assert.assertEquals
import org.junit.Assert.assertNotNull
import org.junit.Assert.assertNull
import org.junit.Assert.assertTrue
import org.junit.Rule
import org.junit.Test
import org.junit.rules.TemporaryFolder
import java.io.File
import java.util.zip.ZipEntry
import java.util.zip.ZipFile
import java.util.zip.ZipOutputStream

/** Shapes and text boxes of Word files. The files are made here, not by Word. */
class DocxShapeTest {
    @get:Rule
    val tmp = TemporaryFolder()

    private fun docx(body: String): File {
        val out = File.createTempFile("made_", ".docx", tmp.root)
        ZipOutputStream(out.outputStream()).use { z ->
            fun put(name: String, text: String) {
                z.putNextEntry(ZipEntry(name))
                z.write(text.toByteArray())
                z.closeEntry()
            }
            put(
                "[Content_Types].xml",
                """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>""",
            )
            put(
                "_rels/.rels",
                """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>""",
            )
            put(
                "word/document.xml",
                """<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w10="urn:schemas-microsoft-com:office:word"><w:body>$body</w:body></w:document>""",
            )
        }
        return out
    }

    private fun open(file: File): WordDocument = OpcPackage(file).use { pkg -> DocxParser(pkg, pkg.mainPart()!!).parse() }

    /** Points as the file has them. */
    private fun emu(pt: Int) = pt * 12700

    private fun p(text: String, pPr: String = "") = "<w:p>${if (pPr.isEmpty()) "" else "<w:pPr>$pPr</w:pPr>"}<w:r><w:t>$text</w:t></w:r></w:p>"

    /** A paragraph with [text] and a drawing [w] by [h] points, 30 right of the column and 10 under the paragraph. */
    private fun holding(text: String, w: Int, h: Int, graphic: String, uri: String = "wordprocessingShape", order: Int = 5) =
        """<w:p><w:r><w:t>$text</w:t></w:r><w:r><w:drawing><wp:anchor behindDoc="0" relativeHeight="$order" distL="114300" distR="114300"><wp:positionH relativeFrom="column"><wp:posOffset>${emu(30)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>${emu(10)}</wp:posOffset></wp:positionV><wp:extent cx="${emu(w)}" cy="${emu(h)}"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="x"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/$uri">$graphic</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>"""

    private fun shape(x: Int, y: Int, w: Int, h: Int, preset: String, look: String = "", text: String = "", xfrm: String = "", style: String = "") =
        """<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm $xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="$preset"><a:avLst/></a:prstGeom>$look</wps:spPr>$style$text</wps:wsp>"""

    private fun textBox(blocks: String, bodyPr: String = "") = "<wps:txbx><w:txbxContent>$blocks</w:txbxContent></wps:txbx><wps:bodyPr $bodyPr/>"

    private fun WordParagraph.plain() = inlines.filterIsInstance<WordInline.Text>().joinToString("") { it.text }

    private fun texts(blocks: List<WordBlock>): List<String> = blocks.withTextBoxes().flatMap { b ->
        when (b) {
            is WordParagraph -> listOf(b.plain())
            is WordTable -> b.rows.flatMap { r -> r.cells.flatMap { texts(it.blocks) } }
        }
    }

    private fun WordDocument.floating() = blocks.filterIsInstance<WordParagraph>().flatMap { it.inlines }.filterIsInstance<WordInline.Floating>()
    private fun WordDrawing.shapes() = layers.flatMap { l -> l.shapes.elements.map { it as ShapeElement } }

    /** Where the middle of shape [i] is in the drawing, in points. */
    private fun WordDrawing.middle(i: Int): Pair<Float, Float> {
        val (l, e) = layers.flatMap { l -> l.shapes.elements.map { l to it } }[i]
        return l.xPt + (e.xf.x + e.xf.w / 2) / 12700f to l.yPt + (e.xf.y + e.xf.h / 2) / 12700f
    }

    @Test
    fun readsAShapeWithItsTextInside() {
        val doc = open(
            docx(
                holding(
                    "Trước", 200, 80,
                    shape(
                        0, 0, 200, 80, "roundRect", """<a:solidFill><a:srgbClr val="FFE699"/></a:solidFill><a:ln w="25400"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></a:ln>""",
                        textBox(p("Trong hộp", """<w:jc w:val="center"/>""") + "<w:tbl><w:tr><w:tc>${p("Ô")}</w:tc></w:tr></w:tbl>", """lIns="${emu(20)}" anchor="ctr""""),
                    ),
                ) + p("Sau"),
            ),
        )
        assertEquals(listOf("Trước", "Trong hộp", "Ô", "Sau"), texts(doc.blocks))
        assertEquals("the text is in the box only", 2, doc.blocks.size)
        val f = doc.floating().single()
        assertEquals(listOf(30f, 10f, 200f, 80f), listOf(f.xPt, f.yPt, f.widthPt, f.heightPt))
        assertEquals(TextWrap.Kind.SQUARE, f.wrap?.kind)
        val layer = f.drawing!!.layers.single()
        val s = layer.shapes.elements.single() as ShapeElement
        assertEquals("roundRect", s.geometry.preset)
        assertEquals(0xFFFFE699.toInt(), (s.fill as Fill.Solid).color)
        assertEquals(0xFFC00000.toInt(), s.line!!.color)
        assertEquals(25400f, s.line!!.widthEmu)
        assertEquals(100f to 40f, f.drawing!!.middle(0))
        val box = layer.box!!
        assertEquals(listOf(200f, 80f), listOf(box.widthPt, box.heightPt))
        assertEquals(VAlign.CENTER, box.anchor)
        assertTrue("inset ${box.insetLeftPt}", box.insetLeftPt >= 20f && box.insetLeftPt < 30f)
        assertEquals(HAlign.CENTER, (layer.blocks[0] as WordParagraph).props.alignment)
        assertTrue(layer.blocks[1] is WordTable)
    }

    @Test
    fun readsConnectorsWithArrows() {
        val doc = open(
            docx(holding("a", 100, 50, shape(0, 0, 100, 50, "straightConnector1", """<a:ln w="12700"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill><a:prstDash val="dash"/><a:tailEnd type="triangle"/></a:ln>""", xfrm = """flipV="1""""))),
        )
        val s = doc.floating().single().drawing!!.shapes().single()
        assertEquals("straightConnector1", s.geometry.preset)
        assertTrue(s.xf.flipV && s.line!!.tailArrow && s.line!!.dashed && !s.line!!.headArrow)
        assertNull(s.fill)
    }

    @Test
    fun placesShapesOfTurnedAndMirroredGroups() {
        // A group 200 by 100 turned a quarter: what was at its left end is at its top.
        fun group(xfrm: String) = """<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm $xfrm><a:off x="0" y="0"/><a:ext cx="${emu(200)}" cy="${emu(100)}"/><a:chOff x="0" y="0"/><a:chExt cx="${emu(400)}" cy="${emu(200)}"/></a:xfrm></wpg:grpSpPr>${shape(0, 80, 40, 40, "ellipse")}${shape(300, 0, 100, 100, "rect", text = textBox(p("Nhóm")))}</wpg:wgp>"""
        val plain = open(docx(holding("a", 200, 100, group(""), "wordprocessingGroup"))).floating().single().drawing!!
        assertEquals(listOf("ellipse", "rect"), plain.shapes().map { it.geometry.preset })
        assertEquals(10f to 50f, plain.middle(0))
        assertEquals(175f to 25f, plain.middle(1))
        assertEquals("Nhóm", (plain.layers.last().blocks.single() as WordParagraph).plain())

        val turned = open(docx(holding("a", 200, 100, group("""rot="5400000""""), "wordprocessingGroup"))).floating().single().drawing!!
        val (x, y) = turned.middle(0)
        assertEquals(100f, x, 0.01f)
        assertEquals(-40f, y, 0.01f)
        assertEquals(90f, turned.layers.last().box!!.rotation, 0.01f)

        val mirrored = open(docx(holding("a", 200, 100, group("""flipH="1""""), "wordprocessingGroup"))).floating().single().drawing!!
        assertEquals(190f, mirrored.middle(0).first, 0.01f)
        assertTrue(mirrored.shapes()[0].xf.flipH)
        assertEquals("text is not mirrored", 0f, mirrored.layers.last().box!!.rotation, 0.01f)
    }

    @Test
    fun keepsTheTextOfShapesThatAreNotKnown() {
        val doc = open(docx(holding("a", 100, 50, shape(0, 0, 100, 50, "khongCoHinhNay", text = textBox(p("Còn chữ"))))))
        assertEquals(listOf("a", "Còn chữ"), texts(doc.blocks))
        // Nothing says how large the drawing is.
        val vml = """<w:p><w:r><w:pict><v:shape type="#_x0000_t202"><v:textbox><w:txbxContent>${p("Không có cỡ")}</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>"""
        assertEquals(listOf("", "Không có cỡ"), texts(open(docx(vml)).blocks))
    }

    @Test
    fun givesTextTheColorOfTheStyleOfItsShape() {
        val style = """<wps:style><a:lnRef idx="0"><a:srgbClr val="000000"/></a:lnRef><a:fillRef idx="1"><a:srgbClr val="4472C4"/></a:fillRef><a:effectRef idx="0"><a:srgbClr val="000000"/></a:effectRef><a:fontRef idx="minor"><a:srgbClr val="FFFFFF"/></a:fontRef></wps:style>"""
        val red = """<w:p><w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:t>đỏ</w:t></w:r></w:p>"""
        val doc = open(docx(holding("a", 100, 50, shape(0, 0, 100, 50, "rect", text = textBox(p("trắng") + red), style = style))))
        val colors = doc.floating().single().drawing!!.layers.single().blocks.map { ((it as WordParagraph).inlines.first() as WordInline.Text).props.color }
        assertEquals(listOf(0xFFFFFFFF.toInt(), 0xFFFF0000.toInt()), colors)
    }

    @Test
    fun readsOldVmlShapes() {
        val box = """<v:shape type="#_x0000_t202" style="position:absolute;margin-left:20pt;margin-top:1in;width:150pt;height:60pt;z-index:3;v-text-anchor:middle" fillcolor="#ffc" strokecolor="red" strokeweight="2pt"><v:textbox inset="10pt,1mm,,"><w:txbxContent>${p("Hộp cũ")}</w:txbxContent></v:textbox><w10:wrap type="topAndBottom"/></v:shape>"""
        val group = """<v:group style="width:100pt;height:50pt" coordorigin="1000,0" coordsize="1000,500"><v:oval style="position:absolute;left:1000;top:0;width:200;height:200"/><v:line from="1200,100" to="2000,100"><v:stroke endarrow="block"/></v:line></v:group>"""
        val doc = open(docx("<w:p><w:r><w:t>a</w:t></w:r><w:r><w:pict>$box</w:pict></w:r></w:p><w:p><w:r><w:pict>$group</w:pict></w:r></w:p>"))
        assertEquals(listOf("a", "Hộp cũ", ""), texts(doc.blocks))
        val f = doc.floating().single()
        assertEquals(listOf(20f, 72f, 150f, 60f), listOf(f.xPt, f.yPt, f.widthPt, f.heightPt))
        assertEquals(TextWrap.Kind.TOP_AND_BOTTOM, f.wrap?.kind)
        val s = f.drawing!!.shapes().single()
        assertEquals(0xFFFFFFCC.toInt(), (s.fill as Fill.Solid).color)
        assertEquals(0xFFFF0000.toInt(), s.line!!.color)
        val b = f.drawing!!.layers.single().box!!
        assertEquals(VAlign.CENTER, b.anchor)
        assertEquals(10f, b.insetLeftPt, 0.01f)
        assertEquals(7.2f, b.insetRightPt, 0.01f)

        val inline = (doc.blocks[1] as WordParagraph).inlines.filterIsInstance<WordInline.DrawingObject>().single()
        assertEquals(100f to 50f, inline.widthPt to inline.heightPt)
        assertEquals(listOf("ellipse", "line"), inline.drawing.shapes().map { it.geometry.preset })
        assertEquals(10f to 10f, inline.drawing.middle(0))
        assertEquals(60f to 10f, inline.drawing.middle(1))
        assertTrue(inline.drawing.shapes()[1].line!!.tailArrow)
    }

    @Test
    fun editingTextAroundABoxKeepsTheBox() {
        val file = docx(holding("Ngoài hộp", 200, 80, shape(0, 0, 200, 80, "ellipse", text = textBox(p("Trong hộp") + p("Dòng hai")))) + p("Sau"))
        val baseline = File.createTempFile("base_", ".docx", tmp.root)
        file.copyTo(baseline, overwrite = true)
        val state = OfficeEditState(enabled = true).apply {
            attach(DocxEditSession(baseline), file = file, uri = null, fileName = file.name, overwriteAllowed = true, appCacheDir = tmp.root)
        }
        fun doc() = state.document as WordDocument
        fun id(text: String) = doc().blocks.filterIsInstance<WordParagraph>().first { it.plain() == text }.source!!
        val before = doc().floating().single().drawing!!.layers.single().shapes
        assertTrue("text in a box is only shown", doc().floating().single().drawing!!.layers.single().blocks.all { (it as WordParagraph).source == null })
        assertNotNull(state.setParagraphText(id("Ngoài hộp"), "Bên ngoài"))
        assertEquals(listOf("Bên ngoài", "Trong hộp", "Dòng hai", "Sau"), texts(doc().blocks))
        assertTrue("the shape is not read again", before === doc().floating().single().drawing!!.layers.single().shapes)

        val out = File.createTempFile("out_", ".docx", tmp.root)
        assertEquals(SaveResult.Saved, runBlocking { state.saveTo(out, tmp.root) })
        val again = open(out)
        assertEquals(listOf("Bên ngoài", "Trong hộp", "Dòng hai", "Sau"), texts(again.blocks))
        assertEquals("ellipse", again.floating().single().drawing!!.shapes().single().geometry.preset)
        assertTrue(ZipFile(out).use { z -> z.getInputStream(z.getEntry("word/document.xml")).readBytes().decodeToString() }.contains("prst=\"ellipse\""))
    }
}
