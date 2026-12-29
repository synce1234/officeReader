package com.officeviewer

import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.docx.DocxEditSession
import com.officeviewer.internal.docx.DocxParser
import com.officeviewer.internal.edit.WordFormat
import com.officeviewer.internal.edit.WordTableEdit
import com.officeviewer.model.Fill
import com.officeviewer.model.GeomPath
import com.officeviewer.model.HAlign
import com.officeviewer.model.LineStyle
import com.officeviewer.model.PathCommand
import com.officeviewer.model.RunProps
import com.officeviewer.model.ShapeElement
import com.officeviewer.model.TextEffect
import com.officeviewer.model.TextWrap
import com.officeviewer.model.VAlign
import com.officeviewer.model.WordArt
import com.officeviewer.model.WordBlock
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordDrawing
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.WordTable
import com.officeviewer.model.WordTextBox
import com.officeviewer.model.drawings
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
                """<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w10="urn:schemas-microsoft-com:office:word" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>$body</w:body></w:document>""",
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

    /** Where [path] goes, in hundredths of its size: the ends of its lines and curves. */
    private fun ends(path: GeomPath): List<Pair<Int, Int>?> = path.commands.map { c ->
        fun at(x: Float, y: Float) = Math.round(x / path.w * 100) to Math.round(y / path.h * 100)
        when (c) {
            is PathCommand.MoveTo -> at(c.x, c.y)
            is PathCommand.LineTo -> at(c.x, c.y)
            is PathCommand.CubicTo -> at(c.x3, c.y3)
            is PathCommand.QuadTo -> at(c.x2, c.y2)
            is PathCommand.ArcTo -> null
            PathCommand.Close -> null
        }
    }

    @Test
    fun readsPathsWithGuides() {
        val custom = """<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(200)}" cy="${emu(100)}"/></a:xfrm><a:custGeom><a:avLst><a:gd name="adj" fmla="val 25000"/></a:avLst>""" +
            """<a:gdLst><a:gd name="x1" fmla="*/ w adj 100000"/><a:gd name="y1" fmla="+- b 0 hd4"/><a:gd name="turn" fmla="+- cd4 0 0"/></a:gdLst><a:pathLst><a:path fill="darken"><a:moveTo><a:pt x="x1" y="t"/></a:moveTo><a:lnTo><a:pt x="r" y="y1"/></a:lnTo><a:arcTo wR="wd2" hR="100" stAng="0" swAng="turn"/><a:close/></a:path></a:pathLst></a:custGeom></wps:spPr></wps:wsp>"""
        val g = open(docx(holding("a", 200, 100, custom))).floating().single().drawing!!.shapes().single().geometry
        val path = g.paths.single()
        assertEquals(emu(200).toFloat() to emu(100).toFloat(), path.w to path.h)
        assertEquals(PathCommand.MoveTo(emu(50).toFloat(), 0f), path.commands[0])
        assertEquals(PathCommand.LineTo(emu(200).toFloat(), emu(75).toFloat()), path.commands[1])
        assertEquals(PathCommand.ArcTo(emu(100).toFloat(), 100f, 0f, 90f), path.commands[2])
        assertTrue(path.filled && path.shade < 0)
    }

    private fun vml(shapes: String): List<ShapeElement> =
        (open(docx("<w:p><w:r><w:pict>$shapes</w:pict></w:r></w:p>")).blocks[0] as WordParagraph).inlines.filterIsInstance<WordInline.DrawingObject>().flatMap { it.drawing.shapes() }

    @Test
    fun readsVmlPaths() {
        val size = "style=\"width:100pt;height:100pt\""
        fun one(attributes: String, inner: String = "") = vml("<v:shape $size $attributes>$inner</v:shape>").single()

        // Numbers left out are 0, "r" goes on from where it is; each part up to "e" is on its own.
        val lines = one("""coordsize="200,200" path="m,l,100r100,nsxem100,100l200,200nfe" fillcolor="red"""")
        assertEquals(listOf(listOf(0 to 0, 0 to 50, 50 to 50, null), listOf(50 to 50, 100 to 100)), lines.geometry.paths.map(::ends))
        assertEquals(listOf(true to false, false to true), lines.geometry.paths.map { it.filled to it.stroked })
        assertEquals(0xFFFF0000.toInt(), (lines.fill as Fill.Solid).color)

        // The outer circle of a ring, from quarters that turn one way and the other.
        val ring = one("""coordsize="21600,21600" path="m,10800qy10800,,21600,10800,10800,21600,,10800xe"""")
        assertEquals(listOf(0 to 50, 50 to 0, 100 to 50, 50 to 100, 0 to 50, null), ends(ring.geometry.paths.single()))
        val quarter = ring.geometry.paths.single().commands[1] as PathCommand.CubicTo
        assertEquals("starts upwards", 0f, quarter.x1)
        assertEquals("ends to the right", 0f, quarter.y2)

        // Turned from the left over the top to the right: angles go against the clock, the second is how far.
        val arch = one("""coordsize="21600,21600" path="al10800,10800,10800,10800,-11796480,-11796480e"""")
        assertEquals(listOf(0 to 50, 50 to 0, 100 to 50), ends(arch.geometry.paths.single()))
        // The same with a box around the circle and lines to its ends; the other way it goes under.
        assertEquals(listOf(0 to 50, 50 to 0, 100 to 50), ends(one("""coordsize="100,100" path="wr0,0,100,100,0,50,100,50e"""").geometry.paths.single()))
        assertEquals(listOf(0 to 50, 50 to 100, 100 to 50), ends(one("""coordsize="100,100" path="ar0,0,100,100,0,50,100,50e"""").geometry.paths.single()))
    }

    @Test
    fun readsVmlPathsWithFormulas() {
        val formulas = """<v:formulas><v:f eqn="val #0"/><v:f eqn="sum 21600 0 @0"/><v:f eqn="prod @0 1 2"/><v:f eqn="if @2 width 0"/></v:formulas>"""
        val type = """<v:shapetype id="_x0000_t999" coordsize="21600,21600" adj="5400" path="m@0,l@1,,@3,21600,@2,10800xe">$formulas</v:shapetype>"""
        val size = "style=\"width:100pt;height:50pt\""
        val shapes = vml("""$type<v:shape type="#_x0000_t999" $size/><v:shape type="#_x0000_t999" $size adj="10800"/>""")
        assertEquals(listOf(25 to 0, 75 to 0, 100 to 100, 13 to 50, null), ends(shapes[0].geometry.paths.single()))
        assertEquals(listOf(50 to 0, 50 to 0, 100 to 100, 25 to 50, null), ends(shapes[1].geometry.paths.single()))
        // A usual shape stays one, with what it is adjusted to.
        val arrow = vml("""<v:shape type="#_x0000_t13" $size adj="10800,2700"/>""").single().geometry
        assertEquals("rightArrow" to emptyList<GeomPath>(), arrow.preset to arrow.paths)
        // Three quarters of the height, and a head as long as the shape is high.
        assertEquals(mapOf("adj1" to 75000f, "adj2" to 100000f), arrow.adjust)
    }

    @Test
    fun readsVmlLinesWithPointsOfTheirOwn() {
        val shapes = vml(
            """<v:group style="width:100pt;height:100pt" coordsize="100,100"><v:polyline points="10,20,30,60,50,20" filled="f"/><v:curve from="0,0" control1="0,50" control2="100,50" to="100,100"/>""" +
                """<v:arc style="left:20;top:20;width:40;height:40" startangle="0" endangle="90"/></v:group>""",
        )
        assertEquals(40f to 40f, shapes[0].xf.w / 12700 to shapes[0].xf.h / 12700)
        assertEquals(listOf(0 to 0, 50 to 100, 100 to 0), ends(shapes[0].geometry.paths.single()))
        assertEquals(listOf(0 to 0, 100 to 100), ends(shapes[1].geometry.paths.single()))
        assertEquals(listOf(50 to 0, 100 to 50), ends(shapes[2].geometry.paths.single()))
    }

    private fun WordDocument.links() = blocks.filterIsInstance<WordParagraph>().flatMap { it.drawings() }.flatMap { d -> d.layers.mapNotNull { it.link } }

    @Test
    fun textOfLinkedBoxesIsThatOfTheFirst() {
        val first = shape(0, 0, 200, 80, "rect", text = """<wps:txbx id="3"><w:txbxContent>${p("Đoạn một")}${p("Đoạn hai")}</w:txbxContent></wps:txbx><wps:bodyPr/>""")
        val next = shape(0, 0, 100, 60, "rect", text = """<wps:linkedTxbx id="3" seq="1"/><wps:bodyPr lIns="0"/>""")
        val alone = shape(0, 0, 100, 60, "rect", text = """<wps:txbx id="4"><w:txbxContent>${p("Riêng")}</w:txbxContent></wps:txbx><wps:bodyPr/>""")
        val doc = open(docx(holding("A", 200, 80, first) + holding("B", 100, 60, next) + holding("C", 100, 60, alone)))
        assertEquals(listOf("A", "Đoạn một", "Đoạn hai", "B", "C", "Riêng"), texts(doc.blocks))
        val (a, b) = doc.links()
        assertEquals("a box with a number may be the only one with it", 2, doc.links().size)
        assertTrue(a.chain === b.chain)
        assertEquals(listOf(0, 1), listOf(a.index, b.index))
        assertEquals(listOf(200f to 7.2f, 100f to 0f), a.chain.boxes.map { it.widthPt to it.insetLeftPt })
        assertEquals(listOf("Đoạn một", "Đoạn hai"), texts(a.chain.blocks))
    }

    @Test
    fun oldVmlBoxesAreLinkedByName() {
        fun box(id: String, next: String?, inside: String) = """<w:p><w:r><w:pict><v:rect id="$id" style="width:100pt;height:50pt"><v:textbox${next?.let { """ style="mso-next-textbox:#$it"""" }.orEmpty()}><w:txbxContent>$inside</w:txbxContent></v:textbox></v:rect></w:pict></w:r></w:p>"""
        val doc = open(docx(box("s1", "s2", p("Chữ")) + box("s2", "s3", "<w:p/>") + box("s3", null, "")))
        assertEquals(listOf(0, 1, 2), doc.links().map { it.index })
        assertEquals(3, doc.links()[0].chain.boxes.size)
        // One that goes on in a box with text of its own, or in itself, is left as it is.
        val own = open(docx(box("s1", "s2", p("Một")) + box("s2", "s2", p("Hai"))))
        assertEquals(emptyList<Any>(), own.links())
        assertTrue(texts(own.blocks).containsAll(listOf("Một", "Hai")))
    }

    private fun mc(choice: String, fallback: String) = """<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="wps">$choice</mc:Choice><mc:Fallback>$fallback</mc:Fallback></mc:AlternateContent>"""

    /** A paragraph with [text] and a box with [inside], as Word saves it: a shape, and one of VML for older versions. */
    private fun boxed(text: String, inside: String, old: String = inside): String {
        val drawing = holding("", 200, 80, shape(0, 0, 200, 80, "ellipse", text = textBox(inside))).substringAfter("</w:r><w:r>").substringBeforeLast("</w:r>")
        val vml = """<w:pict><v:oval id="o1" style="position:absolute;width:200pt;height:80pt" fillcolor="#abcdef"><v:textbox><w:txbxContent>$old</w:txbxContent></v:textbox></v:oval></w:pict>"""
        return "<w:p><w:r><w:t>$text</w:t></w:r><w:r>${mc(drawing, vml)}</w:r></w:p>"
    }

    private inner class Editing(body: String) {
        val file = docx(body)
        val state = OfficeEditState(enabled = true, commentAuthor = "Lan").apply {
            val baseline = File.createTempFile("base_", ".docx", tmp.root)
            file.copyTo(baseline, overwrite = true)
            attach(DocxEditSession(baseline), file = file, uri = null, fileName = file.name, overwriteAllowed = true, appCacheDir = tmp.root)
        }
        val doc get() = state.document as WordDocument
        fun texts() = texts(doc.blocks)

        private fun all(blocks: List<WordBlock>): List<WordParagraph> = blocks.withTextBoxes().flatMap { b ->
            when (b) {
                is WordParagraph -> listOf(b)
                is WordTable -> b.rows.flatMap { r -> r.cells.flatMap { all(it.blocks) } }
            }
        }

        fun find(text: String) = all(doc.blocks).first { it.plain() == text }
        fun id(text: String) = find(text).source!!

        fun saved(): String {
            val out = File.createTempFile("out_", ".docx", tmp.root)
            assertEquals(SaveResult.Saved, runBlocking { state.saveTo(out, tmp.root) })
            assertEquals("as it was shown", texts(), texts(open(out).blocks))
            return ZipFile(out).use { z -> z.getInputStream(z.getEntry("word/document.xml")).readBytes().decodeToString() }
        }

        /** What the texts of the boxes in the saved file say, in both versions. */
        fun boxes(): List<List<String>> = Regex("<w:txbxContent>(.*?)</w:txbxContent>").findAll(saved()).map { m ->
            Regex("<w:p[ >].*?</w:p>").findAll(m.groupValues[1]).map { p -> Regex("<w:t(?: [^>]*)?>(.*?)</w:t>").findAll(p.value).joinToString("") { it.groupValues[1] } }.toList()
        }.toList()
    }

    @Test
    fun editsTextInABoxInBothItsVersions() {
        val e = Editing(boxed("Ngoài", p("Một") + p("Hai")) + p("Sau"))
        val before = e.doc.floating().single().drawing!!.layers.single().shapes
        assertNotNull(e.state.setParagraphText(e.id("Một"), "Một\nrưỡi".replace("\n", " ")))
        assertEquals(listOf("Ngoài", "Một rưỡi", "Hai", "Sau"), e.texts())
        assertTrue("the shape is not read again", before === e.doc.floating().single().drawing!!.layers.single().shapes)
        assertEquals(listOf("Một rưỡi", "Hai").let { listOf(it, it) }, e.boxes())
        assertTrue(e.saved().let { "prst=\"ellipse\"" in it && "fillcolor=\"#abcdef\"" in it })

        assertNotNull(e.state.mergeWithPrevious(e.id("Hai")))
        assertEquals(listOf("Một rưỡiHai").let { listOf(it, it) }, e.boxes())
        assertNull("the first of a box has none before it", e.state.mergeWithPrevious(e.id("Một rưỡiHai")))
        assertNotNull(e.state.formatText(e.id("Một rưỡiHai"), 0, 3, WordFormat(bold = true)))
        assertEquals(2, Regex("<w:b/>").findAll(e.saved()).count())
        repeat(3) { assertTrue(e.state.undo()) }
        assertEquals(listOf("Một", "Hai").let { listOf(it, it) }, e.boxes())
        repeat(3) { assertTrue(e.state.redo()) }
        assertEquals(listOf("Một rưỡiHai").let { listOf(it, it) }, e.boxes())
        assertEquals(2, Regex("<w:b/>").findAll(e.saved()).count())
    }

    @Test
    fun editingAroundABoxKeepsItsParagraphs() {
        val e = Editing(boxed("Ngoài", p("Một") + p("Hai")) + p("Sau"))
        val one = e.id("Một")
        assertNotNull(e.state.setParagraphText(e.id("Ngoài"), "Bên ngoài\uFFFC"))
        assertEquals(one, e.id("Một"))
        assertNotNull(e.state.setParagraphText(one, "Mới"))
        repeat(2) { assertTrue(e.state.undo()) }
        assertEquals(listOf("Ngoài", "Một", "Hai", "Sau"), e.texts())
        assertNotNull(e.state.setParagraphText(one, "Khác"))
        assertEquals(listOf("Ngoài", "Khác", "Hai", "Sau"), e.texts())
        assertEquals(listOf("Khác", "Hai").let { listOf(it, it) }, e.boxes())
    }

    @Test
    fun editsTablesInBoxesAndBoxesOfOldFiles() {
        val table = """<w:tbl><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr><w:tc>${p("Ô")}</w:tc></w:tr></w:tbl>"""
        val e = Editing(boxed("Ngoài", table + p("Cuối")))
        assertNotNull(e.state.setParagraphText(e.id("Ô"), "Ô mới"))
        assertNotNull(e.state.editWordTable(e.id("Ô mới"), WordTableEdit.ROW_BELOW))
        assertEquals(listOf("Ngoài", "Ô mới", "", "Cuối"), e.texts())
        assertEquals("both versions have the new row", 4, Regex("<w:tr[ >]").findAll(e.saved()).count())
        assertEquals(e.boxes()[0], e.boxes()[1])

        val old = Editing("""<w:p><w:r><w:pict><v:rect style="width:100pt;height:50pt"><v:textbox><w:txbxContent>${p("Cũ")}</w:txbxContent></v:textbox></v:rect></w:pict></w:r></w:p>""")
        assertNotNull(old.state.setParagraphText(old.id("Cũ"), "Vẫn cũ"))
        assertEquals(listOf(listOf("Vẫn cũ")), old.boxes())
    }

    @Test
    fun boxesWhoseVersionsDifferAndLockedOnesAreOnlyShown() {
        val differ = Editing("<w:p><w:r>${mc(holding("", 200, 80, shape(0, 0, 200, 80, "rect", text = textBox(p("Một")))).substringAfter("</w:r><w:r>").substringBeforeLast("</w:r>"), """<w:pict><v:rect style="width:9pt;height:9pt"><v:textbox><w:txbxContent>${p("Một")}</w:txbxContent></v:textbox></v:rect><v:rect style="width:9pt;height:9pt"><v:textbox><w:txbxContent>${p("Hai")}</w:txbxContent></v:textbox></v:rect></w:pict>""")}</w:r></w:p>")
        assertNull(differ.find("Một").source)
        val locked = Editing("""<w:p><w:sdt><w:sdtPr><w:lock w:val="sdtContentLocked"/></w:sdtPr><w:sdtContent>${boxed("x", p("Khoá")).removePrefix("<w:p>").removeSuffix("</w:p>")}</w:sdtContent></w:sdt></w:p>""")
        assertNull(locked.find("Khoá").source)
    }

    @Test
    fun tracksChangesInABox() {
        val e = Editing(boxed("Ngoài", p("Một") + p("Hai")))
        e.state.trackChanges = true
        assertNotNull(e.state.setParagraphText(e.id("Một"), "Một rưỡi"))
        assertNotNull(e.state.setParagraphText(e.id("Ngoài"), "Bên ngoài\uFFFC"))
        assertEquals("each version has the same changes", 2, Regex("rưỡi</w:t></w:r></w:ins>").findAll(e.saved()).count())
        val made = e.doc.changes
        assertTrue(made.any { it.paragraph == e.doc.blocks.withTextBoxes().filterIsInstance<WordParagraph>()[1].source })
        assertTrue(e.state.resolveChanges(made, accept = false))
        assertEquals(emptyList<Any>(), e.doc.changes)
        assertEquals(listOf("Ngoài", "Một", "Hai"), e.texts())
        assertEquals(listOf("Một", "Hai").let { listOf(it, it) }, e.boxes())
        assertTrue(e.state.undo())
        assertEquals(made.size, e.doc.changes.size)
        // Word has no comments in text boxes.
        assertNull(e.state.addWordComment(e.doc.blocks.withTextBoxes().filterIsInstance<WordParagraph>()[2].source!!, 0, 2, "Xem lại"))
    }

    /** The first WordArt of [doc]: its box and what it says, in what look. */
    private fun art(doc: WordDocument): Triple<WordTextBox, List<String>, RunProps> {
        val layer = (doc.blocks[0] as WordParagraph).drawings().single().layers.single { it.box?.art != null }
        val lines = layer.blocks.map { it as WordParagraph }
        return Triple(layer.box!!, lines.map { it.plain() }, (lines[0].inlines[0] as WordInline.Text).props)
    }

    @Test
    fun readsWordArt() {
        fun of(rPr: String, warp: String) = open(
            docx(
                holding(
                    "Trước", 200, 80,
                    shape(0, 0, 200, 80, "rect", text = """<wps:txbx><w:txbxContent><w:p><w:r><w:rPr><w:color w:val="112233"/>$rPr</w:rPr><w:t>Nghệ thuật</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr>$warp</wps:bodyPr>"""),
                ),
            ),
        )
        val outline = """<w14:textOutline w14:w="19050"><w14:solidFill><w14:srgbClr w14:val="C00000"/></w14:solidFill></w14:textOutline>"""
        val doc = of(
            """$outline<w14:textFill><w14:solidFill><w14:srgbClr w14:val="FFC000"><w14:alpha w14:val="40000"/></w14:srgbClr></w14:solidFill></w14:textFill>""",
            """<a:prstTxWarp prst="textArchUp"><a:avLst><a:gd name="adj" fmla="val 12000000"/></a:avLst></a:prstTxWarp>""",
        )
        val (box, lines, look) = art(doc)
        assertEquals(WordArt("textArchUp", mapOf("adj" to 12000000f)), box.art)
        assertEquals(listOf("Nghệ thuật"), lines)
        assertEquals("the number says how much is seen through", 0x99FFC000.toInt(), look.color)
        assertEquals(TextEffect(outline = LineStyle(19050f, 0xFFC00000.toInt())), look.effect)

        fun effect(rPr: String) = art(of(rPr, """<a:prstTxWarp prst="textWave1"/>""")).third.effect
        assertEquals(TextEffect(hollow = true), effect("<w14:textFill><w14:noFill/></w14:textFill>"))
        assertNull("a line that is not drawn", effect("""<w14:textOutline w14:w="9525"><w14:noFill/></w14:textOutline>"""))
        val stops = """<w14:gs w14:pos="0"><w14:srgbClr w14:val="FF0000"/></w14:gs><w14:gs w14:pos="100000"><w14:srgbClr w14:val="0000FF"/></w14:gs>"""
        assertEquals(
            Fill.Gradient(listOf(0f to 0xFFFF0000.toInt(), 1f to 0xFF0000FF.toInt()), 90f, false),
            effect("""<w14:textFill><w14:gradFill><w14:gsLst>$stops</w14:gsLst><w14:lin w14:ang="5400000" w14:scaled="0"/></w14:gradFill></w14:textFill>""")!!.fill,
        )
        // Text that keeps its form is that of any box.
        assertTrue((of(outline, """<a:prstTxWarp prst="textNoShape"/>""").blocks[0] as WordParagraph).drawings().single().layers.none { it.box?.art != null })
    }

    @Test
    fun readsVmlWordArt() {
        fun of(attributes: String, inner: String) =
            open(docx("""<w:p><w:r><w:pict><v:shape style="width:200pt;height:80pt;rotation:-45" $attributes>$inner</v:shape></w:pict></w:r></w:p>"""))
        val (box, lines, look) = art(
            of(
                """type="#_x0000_t144" adj="-11796480" fillcolor="#369" strokecolor="red" strokeweight="2pt"""",
                """<v:textpath style="font-family:&quot;Arial Black&quot;;font-size:1pt;font-weight:bold;font-style:italic" string="Dòng một&#xA;Dòng hai"/>""",
            ),
        )
        assertEquals(WordArt("textArchUp", mapOf("adj" to 10800000f)), box.art)
        assertEquals(listOf(200f, 80f, -45f), listOf(box.widthPt, box.heightPt, box.rotation))
        assertEquals(listOf("Dòng một", "Dòng hai"), lines)
        assertEquals(listOf("Arial Black", true, true, 0xFF336699.toInt()), listOf(look.fontFamily, look.bold, look.italic, look.color))
        assertEquals(TextEffect(outline = LineStyle(2 * 12700f, 0xFFFF0000.toInt())), look.effect)

        // A watermark: half seen through and without a line. Its size is that of its frame.
        val mark = art(of("""type="#_x0000_t136" fillcolor="silver" stroked="f"""", """<v:fill opacity=".5"/><v:textpath style="font-family:&quot;Calibri&quot;;font-size:1pt" string="MẬT"/>"""))
        assertEquals("textPlain", mark.first.art!!.warp)
        assertEquals(0x7FC0C0C0, mark.third.color)
        assertNull(mark.third.effect)
        assertTrue("${mark.third.sizePt}", mark.third.sizePt in 40f..80f)

        val doc = of("""type="#_x0000_t136"""", """<v:textpath on="f" string="không"/>""")
        assertTrue(texts(doc.blocks).none { "không" in it })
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
