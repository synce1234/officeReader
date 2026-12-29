package com.officeviewer

import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.docx.DocxEditSession
import com.officeviewer.internal.docx.DocxParser
import com.officeviewer.internal.edit.NewImage
import com.officeviewer.internal.edit.OpcMedia
import com.officeviewer.internal.edit.XmlDom
import com.officeviewer.internal.pptx.PptxEditSession
import com.officeviewer.internal.pptx.PptxParser
import com.officeviewer.internal.xlsx.XlsxEditSession
import com.officeviewer.internal.xlsx.XlsxParser
import com.officeviewer.model.PictureElement
import com.officeviewer.model.Presentation
import com.officeviewer.model.Sheet
import com.officeviewer.model.WordBlock
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.WordTable
import com.officeviewer.model.withTextBoxes
import com.officeviewer.model.Workbook
import com.officeviewer.model.source
import com.officeviewer.ui.OfficeEditState
import com.officeviewer.ui.SaveResult
import kotlinx.coroutines.runBlocking
import org.junit.Assert.assertArrayEquals
import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertNotNull
import org.junit.Assert.assertNull
import org.junit.Assert.assertTrue
import org.junit.Rule
import org.junit.Test
import org.junit.rules.TemporaryFolder
import org.w3c.dom.Element
import java.io.File
import java.util.zip.ZipEntry
import java.util.zip.ZipFile
import java.util.zip.ZipOutputStream

class ImageInsertTest {
    @get:Rule
    val tmp = TemporaryFolder()

    // ------------------------------------------------------------------ helpers

    private fun be(v: Int) = byteArrayOf((v shr 24).toByte(), (v shr 16).toByte(), (v shr 8).toByte(), v.toByte())

    /** The start of a PNG file, as far as its size, then [tag] so that pictures can be told apart. */
    private fun png(w: Int, h: Int, tag: Int = 0): NewImage = NewImage.of(
        byteArrayOf(0x89.toByte(), 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A) + be(13) + "IHDR".toByteArray() + be(w) + be(h) + byteArrayOf(8, 6, 0, 0, 0, tag.toByte()),
    )!!

    private fun jpegBytes(w: Int, h: Int): ByteArray {
        val app0 = byteArrayOf(0xFF.toByte(), 0xE0.toByte(), 0, 4, 1, 2)
        val sof = byteArrayOf(0xFF.toByte(), 0xC2.toByte(), 0, 11, 8, (h shr 8).toByte(), h.toByte(), (w shr 8).toByte(), w.toByte(), 1, 1, 0x11, 0)
        return byteArrayOf(0xFF.toByte(), 0xD8.toByte()) + app0 + sof + byteArrayOf(0xFF.toByte(), 0xD9.toByte())
    }

    private fun resource(name: String): File {
        val url = javaClass.classLoader!!.getResource(name) ?: error("Missing test resource $name")
        val out = File(tmp.root, "src_$name")
        url.openStream().use { input -> out.outputStream().use { input.copyTo(it) } }
        return out
    }

    private fun zip(ext: String, parts: Map<String, ByteArray>): File {
        val out = File.createTempFile("made_", ext, tmp.root)
        ZipOutputStream(out.outputStream()).use { z ->
            for ((name, bytes) in parts) {
                z.putNextEntry(ZipEntry(name))
                z.write(bytes)
                z.closeEntry()
            }
        }
        return out
    }

    private fun open(file: File): OfficeEditState {
        val base = File.createTempFile("base_", "." + file.extension, tmp.root)
        file.copyTo(base, overwrite = true)
        val session = when (file.extension) {
            "docx" -> DocxEditSession(base)
            "pptx" -> PptxEditSession(base)
            else -> XlsxEditSession(OpcPackage(file).use { pkg -> XlsxParser(pkg, pkg.mainPart()!!).parseEditable() }, base)
        }
        return OfficeEditState(enabled = true, commentAuthor = "T").apply {
            attach(session, file = file, uri = null, fileName = file.name, overwriteAllowed = true, appCacheDir = tmp.root)
        }
    }

    private fun save(state: OfficeEditState, ext: String): File {
        val out = File.createTempFile("out_", ".$ext", tmp.root)
        assertEquals(SaveResult.Saved, runBlocking { state.saveTo(out, tmp.root) })
        assertValid(out)
        return out
    }

    private fun parts(file: File): Map<String, ByteArray> = ZipFile(file).use { z ->
        z.entries().asSequence().filter { !it.isDirectory }.associate { it.name to z.getInputStream(it).readBytes() }
    }

    private fun assertSameParts(a: File, b: File) {
        val pa = parts(a)
        val pb = parts(b)
        assertEquals(pa.keys, pb.keys)
        for ((name, bytes) in pa) assertArrayEquals("$name changed", bytes, pb[name])
    }

    private fun xml(file: File, part: String): Element = XmlDom.parse(parts(file)[part] ?: error("No $part")).documentElement

    private fun all(root: Element, local: String): List<Element> =
        root.getElementsByTagNameNS("*", local).let { l -> (0 until l.length).map { l.item(it) as Element } }

    /** Every part has one content type, every relationship a target that is there, and no names clash. */
    private fun assertValid(file: File) {
        val all = parts(file)
        val names = all.keys.map { it.lowercase() }
        assertEquals("names clash", names.size, names.toSet().size)
        val ct = XmlDom.parse(all.getValue("[Content_Types].xml")).documentElement
        val defaults = XmlDom.childElements(ct, "Default").map { it.getAttribute("Extension").lowercase() }
        assertEquals("Default repeated", defaults.size, defaults.toSet().size)
        val overrides = XmlDom.childElements(ct, "Override").map { it.getAttribute("PartName").trimStart('/').lowercase() }
        assertEquals("Override repeated", overrides.size, overrides.toSet().size)
        for (o in overrides) assertTrue("Override of missing $o", o in names)
        for (n in names) if (n != "[content_types].xml") assertTrue("No type for $n", n in overrides || n.substringAfterLast('.') in defaults)
        for (rels in all.keys.filter { it.endsWith(".rels") }) {
            val owner = rels.replace("_rels/", "").removeSuffix(".rels")
            val list = XmlDom.childElements(XmlDom.parse(all.getValue(rels)).documentElement, "Relationship")
            assertEquals("ids clash in $rels", list.size, list.map { it.getAttribute("Id") }.toSet().size)
            for (r in list) if (!r.getAttribute("TargetMode").equals("External", true)) {
                val target = OpcPackage.resolve(owner.substringBeforeLast('/', ""), r.getAttribute("Target"))
                assertTrue("$owner points at missing $target", target.lowercase() in names)
            }
            if (owner.isEmpty()) continue
            val ids = list.map { it.getAttribute("Id") }.toSet()
            for (b in all(XmlDom.parse(all.getValue(owner)).documentElement, "blip")) {
                val id = b.getAttributeNS(XmlDom.REL_NS, "embed")
                assertTrue("$owner has no relationship $id", id.isEmpty() || id in ids)
            }
        }
    }

    private fun media(file: File) = parts(file).keys.filter { "/media/" in it }.toSet()

    // ------------------------------------------------------------------ the picture

    @Test
    fun readsTheSizeOfPngAndJpegOnly() {
        assertEquals(listOf("png", 640, 480), png(640, 480).let { listOf(it.extension, it.widthPx, it.heightPx) })
        assertEquals(listOf("jpeg", 300, 1000), NewImage.of(jpegBytes(300, 1000))!!.let { listOf(it.extension, it.widthPx, it.heightPx) })
        assertNull(NewImage.of("RIFF....WEBPVP8 and more of it".toByteArray()))
        assertNull(NewImage.of(ByteArray(0)))
        assertNull(NewImage.of(jpegBytes(300, 1000).copyOf(12)))
        assertEquals(75f to 37.5f, png(100, 50).fit(500f, 500f))
        val (w, h) = png(1000, 500).fit(100f, 500f)
        assertEquals(100f, w, 0.01f)
        assertEquals(50f, h, 0.01f)
        assertEquals(20f, png(1000, 500).fit(100f, 10f).first, 0.01f)
    }

    @Test
    fun declaresATypeOnceAndOverridesADifferentOne() {
        fun types(inner: String) = XmlDom.parse("""<Types xmlns="${XmlDom.CONTENT_TYPES_NS}">$inner<Override PartName="/a.xml" ContentType="x"/></Types>""".toByteArray())
        val none = types("")
        assertTrue(OpcMedia.declare(none, "word/media/image1.png", png(1, 1)))
        assertFalse(OpcMedia.declare(none, "word/media/image2.png", png(1, 1)))
        assertEquals("Default", XmlDom.localNameOf(XmlDom.childElements(none.documentElement).first()))
        assertFalse(OpcMedia.declare(types("""<Default Extension="PNG" ContentType="image/png"/>"""), "word/media/image1.png", png(1, 1)))
        val other = types("""<Default Extension="png" ContentType="application/octet-stream"/>""")
        assertTrue(OpcMedia.declare(other, "word/media/image1.png", png(1, 1)))
        assertEquals(1, XmlDom.childElements(other.documentElement, "Default").size)
        assertEquals("/word/media/image1.png", XmlDom.childElements(other.documentElement, "Override").last().getAttribute("PartName"))
    }

    // ------------------------------------------------------------------ DOCX

    private fun docx(body: String, extra: Map<String, String> = emptyMap(), rels: String = ""): File {
        val p = LinkedHashMap<String, String>()
        p["[Content_Types].xml"] = """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"""
        p["_rels/.rels"] = """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"""
        if (rels.isNotEmpty()) p["word/_rels/document.xml.rels"] = """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">$rels</Relationships>"""
        p["word/document.xml"] = """<w:document xmlns:w="$W" xmlns:r="${XmlDom.REL_NS}"><w:body>$body</w:body></w:document>"""
        p.putAll(extra)
        return zip(".docx", p.mapValues { it.value.toByteArray() })
    }

    private fun paragraphs(blocks: List<WordBlock>): List<WordParagraph> = blocks.flatMap { b ->
        when (b) {
            is WordParagraph -> listOf(b)
            is WordTable -> b.rows.flatMap { r -> r.cells.flatMap { paragraphs(it.blocks) } }
        }
    }

    private fun shape(p: WordParagraph) = p.inlines.joinToString("|") {
        when (it) {
            is WordInline.Text -> it.text
            is WordInline.Image -> "[${it.widthPt.toInt()}x${it.heightPt.toInt()}]"
            else -> "?"
        }
    }

    private fun shapes(doc: Any?) = paragraphs((doc as WordDocument).blocks).map { shape(it) }

    private fun readDocx(file: File) = OpcPackage(file).use { pkg -> DocxParser(pkg, pkg.mainPart()!!).parse() }

    private fun OfficeEditState.wordId(i: Int) = paragraphs((document as WordDocument).blocks)[i].source!!

    @Test
    fun putsAPictureInTheMiddleOfWordTextAndUndoesIt() {
        val file = docx("""<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Trước sau</w:t></w:r></w:p>""")
        val state = open(file)
        val done = state.insertWordImage(state.wordId(0), 6, png(100, 40))
        assertEquals(7, done!!.caret)
        assertEquals(listOf("Trước |[75x30]|sau"), shapes(state.document))
        val out = save(state, "docx")
        assertEquals(listOf("Trước |[75x30]|sau"), shapes(readDocx(out)))
        assertEquals(setOf("word/media/image1.png"), media(out))
        val root = xml(out, "word/document.xml")
        assertEquals(1, all(root, "r").size)
        assertEquals("952500", all(root, "extent").single().getAttribute("cx"))
        assertEquals("381000", all(root, "extent").single().getAttribute("cy"))
        state.undo()
        assertEquals(listOf("Trước sau"), shapes(state.document))
        assertSameParts(file, save(state, "docx"))
        state.redo()
        assertEquals(listOf("Trước |[75x30]|sau"), shapes(readDocx(save(state, "docx"))))
    }

    @Test
    fun aPictureInATextBoxFitsTheBox() {
        val a = "http://schemas.openxmlformats.org/drawingml/2006/main"
        val wps = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
        val wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
        val shape = """<wps:wsp xmlns:wps="$wps"><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="1270000"/></a:xfrm><a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>ab</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr lIns="127000" rIns="127000"/></wps:wsp>"""
        val state = open(docx("""<w:p><w:r><w:drawing><wp:inline xmlns:wp="$wp"><wp:extent cx="1270000" cy="1270000"/><wp:docPr id="1" name="x"/><a:graphic xmlns:a="$a"><a:graphicData uri="$wps">$shape</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"""))
        val inside = (state.document as WordDocument).blocks.withTextBoxes()[1] as WordParagraph
        assertNotNull(state.insertWordImage(inside.source!!, 1, png(400, 200)))
        assertEquals("80 points between the insets", "a|[80x40]|b", shape(readDocx(save(state, "docx")).blocks.withTextBoxes()[1] as WordParagraph))
    }

    @Test
    fun aPictureInAnOldTextBoxFitsTheBox() {
        val state = open(docx("""<w:p><w:r><w:pict><v:rect xmlns:v="urn:schemas-microsoft-com:vml" style="width:100pt;height:100pt"><v:textbox inset="10pt,0,10pt,0"><w:txbxContent><w:p><w:r><w:t>ab</w:t></w:r></w:p></w:txbxContent></v:textbox></v:rect></w:pict></w:r></w:p>"""))
        val inside = (state.document as WordDocument).blocks.withTextBoxes()[1] as WordParagraph
        assertNotNull(state.insertWordImage(inside.source!!, 1, png(400, 200)))
        assertEquals("a|[80x40]|b", shape((state.document as WordDocument).blocks.withTextBoxes()[1] as WordParagraph))
    }

    @Test
    fun picturesGoAtEitherEndAndInAnEmptyParagraph() {
        val state = open(docx("""<w:p><w:r><w:t>ab</w:t></w:r></w:p><w:p/>"""))
        assertNotNull(state.insertWordImage(state.wordId(0), 0, png(8, 8)))
        assertNotNull(state.insertWordImage(state.wordId(0), 3, png(16, 16)))
        assertNotNull(state.insertWordImage(state.wordId(1), 0, png(4, 4)))
        val out = save(state, "docx")
        assertEquals(listOf("[6x6]|ab|[12x12]", "[3x3]"), shapes(readDocx(out)))
        assertEquals(3, media(out).size)
        // Typing beside a picture keeps it.
        assertNotNull(state.paragraphText(state.wordId(0)))
    }

    @Test
    fun drawingIdsAreUniqueInAllPartsOfTheText() {
        val wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
        fun drawn(id: Int) = """<w:p><w:r><w:drawing><wp:inline xmlns:wp="$wp"><wp:docPr id="$id" name="x"/></wp:inline></w:drawing></w:r></w:p>"""
        val file = docx(
            drawn(3) + "<w:p><w:r><w:t>a</w:t></w:r></w:p>",
            mapOf("word/header1.xml" to """<w:hdr xmlns:w="$W">${drawn(41)}</w:hdr>"""),
            """<Relationship Id="rId1" Type="${XmlDom.REL_NS}/header" Target="header1.xml"/>""",
        )
        val state = open(file)
        state.insertWordImage(state.wordId(1), 1, png(8, 8))
        state.insertWordImage(state.wordId(1), 1, png(8, 8))
        val ids = all(xml(save(state, "docx"), "word/document.xml"), "docPr").map { it.getAttribute("id").toInt() }
        assertEquals(setOf(3, 42, 43), ids.toSet())
        assertEquals(3, ids.size)
    }

    @Test
    fun wordPicturesFitTheirPageOrCell() {
        val sect = """<w:sectPr><w:pgSz w:w="10000" w:h="8000"/><w:pgMar w:left="1000" w:right="1000" w:top="1000" w:bottom="1000"/></w:sectPr>"""
        val cell = """<w:tbl><w:tblGrid><w:gridCol w:w="2216"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2216" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>c</w:t></w:r></w:p></w:tc><w:tc><w:p/></w:tc></w:tr></w:tbl>"""
        val state = open(docx("""<w:p><w:r><w:t>a</w:t></w:r></w:p>$cell<w:p><w:pPr><w:ind w:left="2000"/></w:pPr></w:p>$sect"""))
        state.insertWordImage(state.wordId(0), 1, png(4000, 1000))
        state.insertWordImage(state.wordId(1), 1, png(4000, 1000))
        state.insertWordImage(state.wordId(3), 0, png(4000, 1000))
        assertEquals(listOf("a|[400x100]", "c|[100x25]", "", "[300x75]"), shapes(state.document))
        // As high as the page's text, less a little.
        state.insertWordImage(state.wordId(0), 0, png(1000, 4000))
        assertTrue(shapes(state.document)[0], shapes(state.document)[0].startsWith("[67x270]"))
    }

    @Test
    fun picturesInAFileThatHasSome() {
        val file = resource("mau_word.docx")
        val state = open(file)
        val before = shapes(state.document)
        val i = before.indexOfFirst { it.length > 10 && "[" !in it && "?" !in it }
        state.insertWordImage(state.wordId(i), 2, NewImage.of(jpegBytes(40, 40))!!)
        val out = save(state, "docx")
        val image = parts(out).entries.single { "/media/" in it.key && it.key.endsWith(".jpeg") }
        assertEquals("word/media/image2.jpeg", image.key)
        assertArrayEquals(jpegBytes(40, 40), image.value)
        val after = shapes(readDocx(out))
        assertEquals(before.size, after.size)
        assertEquals(before.filterIndexed { n, _ -> n != i }, after.filterIndexed { n, _ -> n != i })
        val ids = all(xml(out, "word/document.xml"), "docPr").map { it.getAttribute("id") }
        assertEquals(ids.size, ids.toSet().size)
    }

    @Test
    fun aNewPictureAfterUndoShowsItself() {
        val state = open(docx("<w:p><w:r><w:t>a</w:t></w:r></w:p>"))
        state.insertWordImage(state.wordId(0), 0, png(8, 8, tag = 1))
        state.undo()
        state.insertWordImage(state.wordId(0), 0, png(8, 8, tag = 2))
        val shown = paragraphs((state.document as WordDocument).blocks)[0].inlines.filterIsInstance<WordInline.Image>().single()
        assertEquals(2, shown.image.bytes.last().toInt())
        val out = save(state, "docx")
        assertEquals(1, media(out).size)
    }

    // ------------------------------------------------------------------ PPTX

    private fun readPptx(file: File) = OpcPackage(file).use { pkg -> PptxParser(pkg, pkg.mainPart()!!).parse() }

    private fun Presentation.picture(slide: Int, item: Int) =
        slides[slide].elements.filterIsInstance<PictureElement>().single { it.source?.path == listOf(item) }

    @Test
    fun putsAPictureOnASlideMovesItAndUndoesAll() {
        val file = resource("mau_powerpoint.pptx")
        val state = open(file)
        val item = state.insertSlideImage(0, png(4000, 1000))!!
        val doc = state.document as Presentation
        val xf = doc.picture(0, item).xf
        assertEquals(doc.widthEmu * 0.6f, xf.w, 20f)
        assertEquals(xf.w / 4, xf.h, 20f)
        assertEquals((doc.widthEmu - xf.w) / 2, xf.x, 20f)
        assertEquals((doc.heightEmu - xf.h) / 2, xf.y, 20f)
        assertTrue(state.setSlideItemFrame(0, item, 1000f, 2000f, 400000f, 100000f))
        val out = save(state, "pptx")
        val again = readPptx(out).picture(0, item)
        assertEquals(listOf(1000f, 2000f, 400000f, 100000f), listOf(again.xf.x, again.xf.y, again.xf.w, again.xf.h))
        assertArrayEquals(png(4000, 1000).bytes, again.image.bytes)
        val slide = parts(out).keys.first { it.startsWith("ppt/slides/slide") && all(xml(out, it), "pic").isNotEmpty() }
        val ids = all(xml(out, slide), "cNvPr").map { it.getAttribute("id") }
        assertEquals(ids.size, ids.toSet().size)
        state.undo()
        assertEquals(xf.x, (state.document as Presentation).picture(0, item).xf.x, 1f)
        state.undo()
        assertSameParts(file, save(state, "pptx"))
    }

    @Test
    fun aDuplicateSlideKeepsItsPicturesAndTakesItsOwn() {
        val state = open(resource("mau_powerpoint.pptx"))
        val first = state.insertSlideImage(0, png(100, 100, tag = 1))!!
        assertTrue(state.duplicateSlide(0))
        val second = state.insertSlideImage(1, png(100, 100, tag = 2))!!
        assertEquals(first + 1, second)
        val doc = readPptx(save(state, "pptx"))
        assertEquals(1, doc.picture(0, first).image.bytes.last().toInt())
        assertEquals(1, doc.picture(1, first).image.bytes.last().toInt())
        assertEquals(2, doc.picture(1, second).image.bytes.last().toInt())
        assertTrue(doc.slides[0].elements.none { it.source?.path == listOf(second) })
        // The file goes with the last slide that shows it.
        assertTrue(state.deleteSlide(1))
        assertEquals(1, media(save(state, "pptx")).count { it.endsWith(".png") && parts(save(state, "pptx"))[it]!!.size == png(1, 1).bytes.size })
    }

    // ------------------------------------------------------------------ XLSX

    private fun xlsx(sheet: String, png: Boolean = false): File = zip(
        ".xlsx",
        mapOf(
            "[Content_Types].xml" to """<Types xmlns="${XmlDom.CONTENT_TYPES_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${if (png) """<Default Extension="png" ContentType="image/png"/>""" else ""}<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>""",
            "_rels/.rels" to """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${XmlDom.REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>""",
            "xl/workbook.xml" to """<workbook xmlns="$S" xmlns:r="${XmlDom.REL_NS}"><sheets><sheet name="A" sheetId="1" r:id="rId1"/></sheets></workbook>""",
            "xl/_rels/workbook.xml.rels" to """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${XmlDom.REL_NS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>""",
            "xl/worksheets/sheet1.xml" to """<worksheet xmlns="$S">$sheet</worksheet>""",
        ).mapValues { it.value.toByteArray() },
    )

    private val rows = """<sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row></sheetData>"""

    private fun readXlsx(file: File): Workbook = OpcPackage(file).use { pkg -> XlsxParser(pkg, pkg.mainPart()!!).parse() }

    private fun images(s: Sheet) = s.images.map { listOf(it.row, it.col, it.widthPt.toInt(), it.heightPt.toInt()) }

    private fun OfficeEditState.sheet() = (document as Workbook).sheets[0]

    @Test
    fun putsAPictureOnASheetThatHadNone() {
        val file = xlsx("""$rows<pageMargins left="1" right="1" top="1" bottom="1" header="0" footer="0"/><extLst/>""")
        val state = open(file)
        assertTrue(state.insertSheetImage(0, 1, 2, png(200, 100)))
        assertEquals(listOf(listOf(1, 2, 150, 75)), images(state.sheet()))
        // The grid reaches as far as the picture.
        assertTrue(state.sheet().rowHeightsPt.drop(1).sum() >= 75f)
        assertTrue(state.sheet().columnWidthsPt.drop(2).sum() >= 150f)
        val out = save(state, "xlsx")
        val root = xml(out, "xl/worksheets/sheet1.xml")
        assertEquals(listOf("sheetData", "pageMargins", "drawing", "extLst"), XmlDom.childElements(root).map { XmlDom.localNameOf(it) })
        assertEquals(setOf("xl/media/image1.png"), media(out))
        val again = readXlsx(out).sheets[0]
        assertEquals(listOf(listOf(1, 2, 150, 75)), images(again))
        assertTrue(again.rowHeightsPt.drop(1).sum() >= 75f)
        assertTrue(again.columnWidthsPt.drop(2).sum() >= 150f)
        state.undo()
        assertEquals(2, state.sheet().rowHeightsPt.size)
        assertTrue(state.sheet().images.isEmpty())
        assertSameParts(file, save(state, "xlsx"))
        state.redo()
        assertEquals(images(again), images(readXlsx(save(state, "xlsx")).sheets[0]))
    }

    @Test
    fun rowsAddedAboveAPictureMoveIt() {
        val state = open(xlsx(rows, png = true))
        assertTrue(state.insertSheetImage(0, 1, 0, png(20, 20)))
        assertTrue(state.insertRow(0, 0))
        assertTrue(state.insertSheetImage(0, 0, 1, png(20, 20)))
        val want = listOf(listOf(2, 0, 15, 15), listOf(0, 1, 15, 15))
        assertEquals(want, images(state.sheet()))
        val out = save(state, "xlsx")
        assertEquals(want, images(readXlsx(out).sheets[0]))
        val ids = all(xml(out, "xl/drawings/drawing1.xml"), "cNvPr").map { it.getAttribute("id") }
        assertEquals(listOf("1", "2"), ids)
        repeat(2) { state.undo() }
        assertEquals(listOf(listOf(1, 0, 15, 15)), images(state.sheet()))
    }

    @Test
    fun addsToTheDrawingASheetHas() {
        val file = resource("smartart_excel.xlsx")
        val state = open(file)
        val had = all(xml(file, "xl/drawings/drawing1.xml"), "clientData").size
        assertTrue(state.insertSheetImage(0, 0, 0, NewImage.of(jpegBytes(40, 20))!!))
        val out = save(state, "xlsx")
        assertArrayEquals(parts(file)["xl/worksheets/sheet1.xml"], parts(out)["xl/worksheets/sheet1.xml"])
        assertEquals(setOf("xl/drawings/drawing1.xml"), parts(out).keys.filter { it.matches(Regex("xl/drawings/drawing\\d+\\.xml")) }.toSet())
        val root = xml(out, "xl/drawings/drawing1.xml")
        assertEquals(had + 1, all(root, "clientData").size)
        val ids = all(root, "cNvPr").map { it.getAttribute("id") }
        assertEquals(ids.size, ids.toSet().size)
        assertEquals(listOf(0, 0, 30, 15), images(readXlsx(out).sheets[0]).last())
    }

    @Test
    fun aPictureAndAFirstCommentShareTheSheetsRelationships() {
        val state = open(xlsx(rows))
        assertTrue(state.setComment(0, 0, 0, "Xem ảnh"))
        assertTrue(state.insertSheetImage(0, 0, 2, png(20, 20)))
        val out = save(state, "xlsx")
        val names = XmlDom.childElements(xml(out, "xl/worksheets/sheet1.xml")).map { XmlDom.localNameOf(it) }
        assertEquals(listOf("sheetData", "drawing", "legacyDrawing"), names)
        assertEquals(1, readXlsx(out).sheets[0].images.size)
    }

    private companion object {
        const val W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        const val S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    }
}
