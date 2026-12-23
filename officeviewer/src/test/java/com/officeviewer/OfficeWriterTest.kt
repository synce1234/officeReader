package com.officeviewer

import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.edit.OpcPatcher
import com.officeviewer.internal.edit.SheetEditSession
import com.officeviewer.internal.edit.SlideEditSession
import com.officeviewer.internal.edit.WordEditSession
import com.officeviewer.internal.edit.XmlDom
import com.officeviewer.internal.export.DocxExporter
import com.officeviewer.internal.export.PackageWriter
import com.officeviewer.internal.export.PptxExporter
import com.officeviewer.internal.xls.XlsFormulas
import com.officeviewer.model.CellKind
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.PictureElement
import com.officeviewer.model.Presentation
import com.officeviewer.model.ShapeElement
import com.officeviewer.model.TextBody
import com.officeviewer.model.Workbook
import com.officeviewer.model.WordBlock
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.WordTable
import com.officeviewer.ui.OfficeEditState
import com.officeviewer.ui.SaveResult
import com.officeviewer.ui.slide.emptyTextBoxes
import kotlinx.coroutines.runBlocking
import org.junit.Assert.assertArrayEquals
import org.junit.Assert.assertEquals
import org.junit.Assert.assertNotNull
import org.junit.Assert.assertNull
import org.junit.Assert.assertTrue
import org.junit.Assert.fail
import org.junit.Test
import org.w3c.dom.Element
import java.io.File

/** Converting DOC, XLS and PPT files, and creating blank ones. The files made are kept in build/office-writer. */
class OfficeWriterTest {
    private val out = File("build/office-writer").apply { mkdirs() }

    private fun resource(name: String): File = File(javaClass.classLoader!!.getResource(name)!!.toURI())

    private fun convert(name: String, password: String? = null): File {
        val source = resource(name)
        val before = source.readBytes()
        val target = File(out, name + "x")
        OfficeWriter.convert(source, target, password)
        assertArrayEquals("the original is left alone", before, source.readBytes())
        checkPackage(target)
        return target
    }

    /** What any reader relies on: well-formed parts of a known type, and relationships that lead somewhere. */
    private fun checkPackage(file: File) = OpcPackage(file).use { pkg ->
        val names = pkg.partNames().toList()
        assertEquals("parts named twice", names.size, names.map { it.lowercase() }.toSet().size)
        val types = XmlDom.parse(pkg.bytes(OpcPatcher.CONTENT_TYPES)!!).documentElement
        val defaults = XmlDom.childElements(types, "Default").map { it.getAttribute("Extension") }
        val overrides = XmlDom.childElements(types, "Override").map { it.getAttribute("PartName").removePrefix("/") }
        assertTrue(overrides.toString(), names.containsAll(overrides))
        assertNotNull(pkg.mainPart())
        for (name in names) {
            if (name != OpcPatcher.CONTENT_TYPES) assertTrue("$name has a type", name in overrides || name.substringAfterLast('.') in defaults)
            if (!name.endsWith(".xml") && !name.endsWith(".rels")) continue
            val root = XmlDom.parse(pkg.bytes(name)!!).documentElement
            if (name.endsWith(".rels")) continue
            val rels = pkg.rels(name)
            for (r in rels.values) if (!r.external) assertTrue("$name -> ${r.target}", pkg.has(r.target))
            fun walk(e: Element) {
                for (i in 0 until e.attributes.length) {
                    val a = e.attributes.item(i)
                    if (a.namespaceURI == XmlDom.REL_NS) assertTrue("$name uses ${a.nodeValue}", a.nodeValue in rels)
                }
                XmlDom.childElements(e).forEach { walk(it) }
            }
            walk(root)
        }
    }

    // ------------------------------------------------------------------ Word

    /** Text, labels and looks of a document, a line for each paragraph and cell. */
    private fun outline(blocks: List<WordBlock>): String = buildString {
        for (b in blocks) when (b) {
            is WordParagraph -> {
                append(b.listLabel?.trim().orEmpty()).append('|')
                append(b.props.alignment).append(' ')
                for (n in listOf(b.props.indentLeftPt, b.props.firstLinePt, b.props.spaceBeforePt, b.props.spaceAfterPt)) append((n * 2).toInt()).append(' ')
                // Runs of the same look are one, however they are cut.
                var look = ""
                for (i in b.inlines) when (i) {
                    is WordInline.Text -> with(i.props) {
                        val now = "[$fontFamily $sizePt $bold $italic $underline $strike ${color ?: -0x1000000} $vertAlign $comments]"
                        if (now != look) append(now)
                        look = now
                        append(i.text)
                    }
                    is WordInline.Image -> append("<image ${i.widthPt.toInt()}x${i.heightPt.toInt()} ${i.image.bytes.size}>")
                    is WordInline.Field -> append("<${i.type}>")
                    is WordInline.NoteRef -> append("<note ${i.text} ${i.footnote}>")
                    is WordInline.Floating -> append("<floating>")
                    else -> append("<object>")
                }
                append('\n')
            }
            is WordTable -> {
                append("table ${b.gridColumnsPt.map { it.toInt() }}\n")
                for (r in b.rows) for (c in r.cells) append("cell ${c.gridSpan} ${c.vMerge} ${c.shading} ${c.borders.top != null}:\n${outline(c.blocks)}")
            }
        }
    }

    private fun assertSameWord(name: String, password: String? = null): WordDocument {
        val old = OfficeReader.read(resource(name), password) as WordDocument
        val new = OfficeReader.read(convert(name, password)) as WordDocument
        assertEquals(OfficeFormat.DOCX, new.format)
        assertEquals(outline(old.blocks), outline(new.blocks))
        assertEquals(outline(old.header), outline(new.header))
        assertEquals(outline(old.footer), outline(new.footer))
        assertEquals(old.footnotes.map { outline(it.blocks) }, new.footnotes.map { outline(it.blocks) })
        assertEquals(old.endnotes.map { outline(it.blocks) }, new.endnotes.map { outline(it.blocks) })
        assertEquals(old.comments.map { it.author to it.text }, new.comments.map { it.author to it.text })
        assertEquals(old.page.widthPt, new.page.widthPt, 0.1f)
        assertEquals(old.page.marginLeftPt, new.page.marginLeftPt, 0.1f)
        return new
    }

    @Test
    fun docKeepsTextLooksListsTablesAndPictures() {
        assertSameWord("mau_word97.doc")
    }

    @Test
    fun docKeepsNotesCommentsAndHeaders() {
        assertTrue(assertSameWord("footnotes97.doc").footnotes.isNotEmpty())
        assertTrue(assertSameWord("comments97.doc").comments.isNotEmpty())
        val h = assertSameWord("header_footer97.doc")
        assertTrue(h.header.isNotEmpty() || h.footer.isNotEmpty())
    }

    @Test
    fun convertedDocCanBeEdited() {
        val opened = OfficeReader.readEditable(convert("mau_word97.doc"), workDir = out)
        val session = opened.session as WordEditSession
        try {
            val p = session.document.blocks.filterIsInstance<WordParagraph>().first { it.source != null && it.inlines.isNotEmpty() }
            assertNotNull(session.setParagraphText(p.source!!, "Đã sửa"))
            val saved = File(out, "edited.docx")
            session.writeTo(saved)
            checkPackage(saved)
            assertTrue("Đã sửa" in outline((OfficeReader.read(saved) as WordDocument).blocks))
        } finally {
            session.close()
        }
    }

    // ------------------------------------------------------------------ Excel

    private fun assertSameSheets(name: String, password: String? = null): Workbook {
        val old = OfficeReader.read(resource(name), password) as Workbook
        val new = OfficeReader.read(convert(name, password)) as Workbook
        assertEquals(OfficeFormat.XLSX, new.format)
        assertEquals(old.sheets.map { it.name }, new.sheets.map { it.name })
        assertEquals(old.activeSheet, new.activeSheet)
        for ((a, b) in old.sheets.zip(new.sheets)) {
            assertEquals(a.merges, b.merges)
            assertEquals(a.showGridLines, b.showGridLines)
            assertEquals(a.frozenRows to a.frozenCols, b.frozenRows to b.frozenCols)
            assertEquals(a.links.map { it.range to it.target }, b.links.map { it.range to it.target })
            assertEquals(a.comments.map { listOf(it.row, it.col, it.author, it.text) }, b.comments.map { listOf(it.row, it.col, it.author, it.text) })
            for (r in 0 until a.rowCount) for (c in 0 until a.colCount) {
                val x = a.cell(r, c)
                val y = b.cell(r, c)
                assertEquals("$name ${a.name} $r,$c", x?.text.orEmpty(), y?.text.orEmpty())
                assertEquals("$name ${a.name} $r,$c", x?.kind ?: CellKind.EMPTY, y?.kind ?: CellKind.EMPTY)
                // A file with no fonts gets one.
                if (x != null) assertEquals("$name ${a.name} $r,$c", x.style.copy(fontName = x.style.fontName ?: "Calibri"), y!!.style)
            }
            for (c in 0 until a.colCount) assertEquals("width $c", a.columnWidthsPt[c], b.columnWidthsPt[c], 0.8f)
            for (r in 0 until a.rowCount) assertEquals("height $r", a.rowHeightsPt[r], b.rowHeightsPt[r], 0.1f)
        }
        return new
    }

    @Test
    fun xlsKeepsCellsLooksAndLayout() {
        assertSameSheets("mau_excel97.xls")
        assertTrue(assertSameSheets("comments97.xls").sheets.any { it.comments.isNotEmpty() })
        assertSameSheets("formulas97.xls")
    }

    @Test
    fun xlsKeepsConditionalFormatsAsRules() {
        assertSameSheets("conditional_formats97.xls")
        OpcPackage(File(out, "conditional_formats97.xlsx")).use { pkg ->
            assertTrue("<conditionalFormatting" in pkg.bytes("xl/worksheets/sheet1.xml")!!.decodeToString())
        }
    }

    @Test
    fun xlsKeepsFormulasNamesAndHiddenSheets() {
        val file = convert("formulas97.xls")
        OpcPackage(file).use { pkg ->
            val sheet = XmlDom.parse(pkg.bytes("xl/worksheets/sheet1.xml")!!).documentElement
            val formulas = XmlDom.childElements(XmlDom.firstChild(sheet, "sheetData")!!, "row").flatMap { XmlDom.childElements(it, "c") }
                .mapNotNull { c -> XmlDom.firstChild(c, "f")?.let { c.getAttribute("r") to it.textContent } }.toMap()
            // Column G holds each formula as it was typed.
            val typed = (OfficeReader.read(file) as Workbook).sheets[0]
            for (r in 0 until 20) {
                val expected = typed.cell(r, 6)!!.text
                assertEquals(expected, formulas["D${r + 1}"])
            }
            val book = XmlDom.parse(pkg.bytes("xl/workbook.xml")!!).documentElement
            val sheets = XmlDom.childElements(XmlDom.firstChild(book, "sheets")!!, "sheet")
            assertEquals(listOf("", "hidden", ""), sheets.map { it.getAttribute("state") })
            val names = XmlDom.childElements(XmlDom.firstChild(book, "definedNames")!!, "definedName")
                .associate { it.getAttribute("name") + it.getAttribute("localSheetId") to it.textContent }
            assertEquals("'Tính toán'!\$A\$1:\$A\$5", names["ThueSuat"])
            assertEquals("'It''s 3'!\$B\$2", names["CucBo2"])
            assertEquals("'Tính toán'!\$A\$1:\$B\$5", names["_xlnm.Print_Area0"])
        }
    }

    @Test
    fun conditionalFormulasKeepWhichPartIsFixed() {
        // Rows whose value in column A is over 3 are yellow: "$A1>3" on A1:B5.
        for (file in listOf(resource("formulas97.xls"), convert("formulas97.xls"))) {
            val sheet = (OfficeReader.read(file) as Workbook).sheets[0]
            for (r in 0 until 5) for (c in 0..1) assertEquals("$r,$c", if (r >= 3) 0xFFFFFF00.toInt() else null, sheet.cell(r, c)?.style?.fill)
        }
    }

    @Test
    fun sharedFormulasCountFromEachCell() {
        val formulas = XlsFormulas({ _, _, _ -> "" })
        // The cell to the left, and a fixed row: RefN with both parts relative, then row 1 fixed; multiplied.
        val d = byteArrayOf(0x4C, 0, 0, 0xFF.toByte(), 0xC0.toByte(), 0x4C, 0, 0, 0xFF.toByte(), 0x40, 0x05)
        assertEquals("B3*B\$1", formulas.text(d, 0, d.size, 2, 2))
        assertEquals("C9*C\$1", formulas.text(d, 0, d.size, 8, 3))
        // Left of the first column there is nothing.
        assertNull(formulas.text(d, 0, d.size, 8, 0))
        // Cut short, or a token that is not known.
        assertNull(formulas.text(d, 0, 40))
        assertNull(formulas.text(byteArrayOf(0x3F), 0, 1))
    }

    @Test
    fun convertedXlsCanBeEdited() {
        val session = OfficeReader.readEditable(convert("comments97.xls"), workDir = out).session as SheetEditSession
        try {
            assertNotNull(session.setCell(0, 0, 0, "Đã sửa"))
            assertNotNull(session.setComment(0, 1, 1, "ghi chú mới", "An"))
            val saved = File(out, "edited.xlsx")
            session.writeTo(saved)
            checkPackage(saved)
            val book = OfficeReader.read(saved) as Workbook
            assertEquals("Đã sửa", book.sheets[0].cell(0, 0)?.text)
            assertTrue(book.sheets[0].comments.any { it.text == "ghi chú mới" })
        } finally {
            session.close()
        }
    }

    // ------------------------------------------------------------------ PowerPoint

    private fun outline(t: TextBody?): String = t?.paragraphs?.joinToString("\n") { p ->
        "${p.align} ${(p.marginLeftEmu / 1000).toInt()} ${p.bullet?.text} " +
            p.runs.filter { it.text.isNotEmpty() }.joinToString("") { "[${it.sizePt} ${it.bold} ${it.italic} ${it.underline} ${it.color} ${font(it.font)}]${it.text}" }
    }.orEmpty()

    /** Text whose font the file does not say gets the theme's. */
    private fun font(name: String?) = name.takeUnless { it == "Calibri" || it == "Calibri Light" }

    private fun assertSameSlides(name: String, password: String? = null): Presentation {
        val old = OfficeReader.read(resource(name), password) as Presentation
        val new = OfficeReader.read(convert(name, password)) as Presentation
        assertEquals(OfficeFormat.PPTX, new.format)
        assertEquals(old.widthEmu, new.widthEmu, 1f)
        assertEquals(old.slides.size, new.slides.size)
        for ((a, b) in old.slides.zip(new.slides)) {
            assertEquals(a.background, b.background)
            assertEquals(a.elements.size, b.elements.size)
            for ((x, y) in a.elements.zip(b.elements)) {
                assertEquals(x.xf.x, y.xf.x, 1f)
                assertEquals(x.xf.h, y.xf.h, 1f)
                assertEquals(x.xf.rotation, y.xf.rotation, 0.01f)
                if (x is ShapeElement) {
                    y as ShapeElement
                    assertEquals(x.geometry.preset, y.geometry.preset)
                    assertEquals(x.fill, y.fill)
                    assertEquals(x.line?.color, y.line?.color)
                    assertEquals(outline(x.text), outline(y.text))
                } else {
                    assertArrayEquals((x as PictureElement).image.bytes, (y as PictureElement).image.bytes)
                }
            }
            assertEquals(
                a.notes?.paragraphs?.map { p -> p.runs.joinToString("") { it.text } },
                b.notes?.paragraphs?.map { p -> p.runs.joinToString("") { it.text } },
            )
        }
        return new
    }

    @Test
    fun pptKeepsShapesPicturesAndNotes() {
        assertSameSlides("mau_powerpoint97.ppt")
        assertTrue(assertSameSlides("notes97.ppt").slides.any { it.notes != null })
    }

    @Test
    fun convertedPptCanBeEdited() {
        val session = OfficeReader.readEditable(convert("mau_powerpoint97.ppt"), workDir = out).session as SlideEditSession
        try {
            val shape = session.document.slides[0].elements.first { it is ShapeElement && it.text != null } as ShapeElement
            assertNotNull(session.setShapeText(0, shape.source!!, -1, -1, "Đã sửa"))
            assertNotNull(session.setNotes(0, "Ghi chú mới"))
            val saved = File(out, "edited.pptx")
            session.writeTo(saved)
            checkPackage(saved)
            val slide = (OfficeReader.read(saved) as Presentation).slides[0]
            assertTrue(slide.elements.any { it is ShapeElement && "Đã sửa" in outline(it.text) })
            assertTrue("Ghi chú mới" in outline(slide.notes))
        } finally {
            session.close()
        }
    }

    // ------------------------------------------------------------------ pictures, which the old samples have none of

    private fun images(blocks: List<WordBlock>): List<WordInline.Image> = blocks.flatMap { b ->
        when (b) {
            is WordParagraph -> b.inlines.filterIsInstance<WordInline.Image>()
            is WordTable -> b.rows.flatMap { r -> r.cells.flatMap { images(it.blocks) } }
        }
    }

    @Test
    fun wordPicturesAreWritten() {
        val doc = OfficeReader.read(resource("mau_word.docx")) as WordDocument
        val target = File(out, "pictures.docx")
        DocxExporter.write(doc, target)
        checkPackage(target)
        val before = images(doc.blocks)
        val after = images((OfficeReader.read(target) as WordDocument).blocks)
        assertTrue(before.isNotEmpty())
        assertEquals(before.size, after.size)
        for ((a, b) in before.zip(after)) {
            assertArrayEquals(a.image.bytes, b.image.bytes)
            assertEquals(a.widthPt, b.widthPt, 0.1f)
            assertEquals(a.heightPt, b.heightPt, 0.1f)
        }
    }

    @Test
    fun slidePicturesAreWritten() {
        val doc = OfficeReader.read(resource("mau_powerpoint.pptx")) as Presentation
        val target = File(out, "pictures.pptx")
        PptxExporter.write(doc, target)
        checkPackage(target)
        fun pictures(p: Presentation) = p.slides.flatMap { it.elements.filterIsInstance<PictureElement>() }
        val before = pictures(doc)
        val after = pictures(OfficeReader.read(target) as Presentation)
        assertTrue(before.isNotEmpty())
        assertEquals(before.size, after.size)
        for ((a, b) in before.zip(after)) {
            assertArrayEquals(a.image.bytes, b.image.bytes)
            assertEquals(a.xf.w, b.xf.w, 1f)
            assertEquals(a.cropLeft, b.cropLeft, 0.001f)
        }
    }

    // ------------------------------------------------------------------ passwords, wrong files

    @Test
    fun protectedFilesNeedTheirPassword() {
        try {
            convert("password_protected.doc")
            fail()
        } catch (e: OfficeReadException) {
            assertEquals(OfficeReadException.Reason.PASSWORD_PROTECTED, e.reason)
        }
        assertSameWord("password_protected.doc", PASSWORD)
        assertSameSheets("password_protected.xls", PASSWORD)
        assertSameSlides("password_protected.ppt", PASSWORD)
    }

    @Test
    fun onlyOldFilesAreConverted() {
        for (name in listOf("mau_word.docx", "password_protected.docx")) {
            try {
                OfficeWriter.convert(resource(name), File(out, "none"))
                fail(name)
            } catch (e: OfficeReadException) {
                assertEquals(OfficeReadException.Reason.NOT_OFFICE, e.reason)
            }
        }
    }

    // ------------------------------------------------------------------ blank files

    @Test
    fun blankWordDocumentCanBeWrittenIn() {
        val file = File(out, "blank.docx").also { OfficeWriter.createBlank(OfficeFormat.DOCX, it) }
        checkPackage(file)
        val session = OfficeReader.readEditable(file, workDir = out).session as WordEditSession
        try {
            val p = session.document.blocks.single() as WordParagraph
            assertNotNull(session.setParagraphText(p.source!!, "Xin chào\nDòng hai"))
            assertNotNull(session.setHeading(p.source!!, 1))
            val saved = File(out, "blank-edited.docx")
            session.writeTo(saved)
            checkPackage(saved)
            val text = outline((OfficeReader.read(saved) as WordDocument).blocks)
            assertTrue(text, "Xin chào" in text && "Dòng hai" in text)
        } finally {
            session.close()
        }
    }

    @Test
    fun blankWorkbookCanBeFilled() {
        val file = File(out, "blank.xlsx").also { OfficeWriter.createBlank(OfficeFormat.XLSX, it) }
        checkPackage(file)
        val session = OfficeReader.readEditable(file, workDir = out).session as SheetEditSession
        try {
            assertEquals(listOf("Sheet1"), session.document.sheets.map { it.name })
            assertNotNull(session.setCell(0, 0, 0, "12"))
            assertNotNull(session.setCell(0, 4, 2, "Tổng"))
            val saved = File(out, "blank-edited.xlsx")
            session.writeTo(saved)
            checkPackage(saved)
            val sheet = (OfficeReader.read(saved) as Workbook).sheets.single()
            assertEquals("12", sheet.cell(0, 0)?.text)
            assertEquals("Tổng", sheet.cell(4, 2)?.text)
        } finally {
            session.close()
        }
    }

    @Test
    fun blankPresentationCanBeFilled() {
        val file = File(out, "blank.pptx").also { OfficeWriter.createBlank(OfficeFormat.PPTX, it) }
        checkPackage(file)
        val session = OfficeReader.readEditable(file, workDir = out).session as SlideEditSession
        try {
            val shapes = session.document.slides.single().elements.map { it as ShapeElement }
            assertEquals(2, shapes.size)
            assertNotNull(session.setShapeText(0, shapes[0].source!!, -1, -1, "Tiêu đề"))
            assertNotNull(session.setShapeText(0, shapes[1].source!!, -1, -1, "Phụ đề"))
            assertNotNull(session.setNotes(0, "Nói chậm"))
            assertNotNull(session.duplicateSlide(0))
            val saved = File(out, "blank-edited.pptx")
            session.writeTo(saved)
            checkPackage(saved)
            val slides = (OfficeReader.read(saved) as Presentation).slides
            assertEquals(2, slides.size)
            val title = (slides[0].elements[0] as ShapeElement).text!!.paragraphs.single()
            assertEquals("Tiêu đề", title.runs.single().text)
            assertEquals(60f, title.runs.single().sizePt)
        } finally {
            session.close()
        }
    }

    @Test
    fun onlyModernFormatsCanBeCreated() {
        for (format in listOf(OfficeFormat.DOC, OfficeFormat.XLS, OfficeFormat.PPT, OfficeFormat.CSV)) {
            try {
                OfficeWriter.createBlank(format, File(out, "none"))
                fail("$format")
            } catch (_: IllegalArgumentException) {
            }
        }
    }

    // ------------------------------------------------------------------ opening for editing

    private fun workFiles(dir: File) = dir.listFiles().orEmpty().size

    @Test
    fun aCopyIsEditedAndSavedAsANewFile(): Unit = runBlocking {
        val work = File(out, "work-convert").apply { deleteRecursively() }
        val edit = OfficeEditState()
        val old = resource("mau_excel97.xls")
        val before = old.readBytes()
        edit.attach(null, old, null, old.name, true, out, legacy = true)
        assertTrue(edit.needsConversion && !edit.isEditable)

        val opened = OfficeReader.convertEditable(old, null, work)
        assertEquals("mau_excel97.xlsx", opened.fileName)
        edit.attach(opened.session, null, null, opened.fileName, false, out)
        assertTrue(edit.isEditable && !edit.needsConversion && !edit.hasFile && !edit.canOverwrite && !edit.isDirty)
        assertEquals(OfficeFormat.XLSX, edit.format)
        assertTrue(edit.setCell(0, 0, 0, "Bản sao"))

        val saved = File(out, "saved-copy.xlsx")
        assertEquals(SaveResult.Saved, edit.saveTo(saved))
        assertTrue(edit.hasFile && !edit.isDirty)
        checkPackage(saved)
        assertEquals("Bản sao", (OfficeReader.read(saved) as Workbook).sheets[0].cell(0, 0)?.text)
        assertArrayEquals(before, old.readBytes())

        assertEquals(1, workFiles(work))
        edit.detach()
        assertEquals("nothing is left behind", 0, workFiles(work))
        assertTrue(!edit.hasFile && !edit.needsConversion)
    }

    @Test
    fun failedConversionLeavesNothingBehind() {
        val work = File(out, "work-failed").apply { deleteRecursively() }
        for (name in listOf("password_protected.xls", "mau_word.docx")) {
            try {
                OfficeReader.convertEditable(resource(name), null, work)
                fail(name)
            } catch (_: OfficeReadException) {
            }
        }
        assertEquals(0, workFiles(work))
    }

    @Test
    fun newDocumentsOpenForEditing() {
        val work = File(out, "work-new").apply { deleteRecursively() }
        for (format in listOf(OfficeFormat.DOCX, OfficeFormat.XLSX, OfficeFormat.PPTX)) {
            val opened = OfficeReader.blankEditable(format, work, "Mới")
            assertEquals(format, opened.session!!.format)
            assertEquals("Mới", opened.fileName)
            opened.session!!.close()
        }
        assertEquals(0, workFiles(work))
    }

    @Test
    fun emptyTextBoxesOfANewSlideAreMarked() {
        val session = OfficeReader.blankEditable(OfficeFormat.PPTX, File(out, "work-new"), "Mới").session as SlideEditSession
        try {
            assertEquals(2, emptyTextBoxes(session.document.slides[0]).size)
            val first = session.document.slides[0].elements[0] as ShapeElement
            session.setShapeText(0, first.source!!, -1, -1, "Chào")
            assertEquals(1, emptyTextBoxes(session.document.slides[0]).size)
        } finally {
            session.close()
        }
    }

    // ------------------------------------------------------------------ text for XML

    @Test
    fun xmlTextAndAddresses() {
        assertEquals("a&lt;b&gt;&amp;&quot;&#10;é😀", PackageWriter.esc("a<b>&\"\n\u0001é😀\uD800"))
        assertEquals("https://a.vn/t%E1%BB%87p%20m%E1%BB%9Bi?x=%25#a%23b".replace("%E1%BB%87", "ệ").replace("%E1%BB%9B", "ớ"), PackageWriter.uri("https://a.vn/tệp mới?x=%#a#b"))
        assertEquals("../th%C6%B0/a.doc".replace("%C6%B0", "ư"), PackageWriter.uri("..\\thư\\a.doc"))
        assertNull(PackageWriter.uri("  "))
    }

    private companion object {
        const val PASSWORD = "Test@1234"
    }
}
