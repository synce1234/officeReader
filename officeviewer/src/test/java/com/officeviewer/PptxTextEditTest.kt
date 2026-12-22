package com.officeviewer

import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.edit.XmlDom
import com.officeviewer.internal.pptx.PptxEditSession
import com.officeviewer.internal.pptx.PptxParser
import com.officeviewer.internal.pptx.PptxTextPatcher
import com.officeviewer.model.Presentation
import com.officeviewer.model.ShapeElement
import com.officeviewer.model.SlideOrigin
import com.officeviewer.model.TableElement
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
import java.util.zip.ZipFile

class PptxTextEditTest {
    @get:Rule
    val tmp = TemporaryFolder()

    private fun resource(name: String): File {
        val url = javaClass.classLoader!!.getResource(name) ?: error("Missing test resource $name")
        val out = File(tmp.root, "src_$name")
        url.openStream().use { input -> out.outputStream().use { input.copyTo(it) } }
        return out
    }

    private fun openState(file: File): OfficeEditState {
        val baseline = File.createTempFile("pptx_base_", ".pptx", tmp.root)
        file.copyTo(baseline, overwrite = true)
        return OfficeEditState(enabled = true).apply {
            attach(PptxEditSession(baseline), file = file, uri = null, fileName = file.name, overwriteAllowed = true, appCacheDir = tmp.root)
        }
    }

    private fun save(state: OfficeEditState, name: String): File {
        val out = File(tmp.root, name)
        val result = runBlocking { state.saveTo(out, tmp.root) }
        assertEquals(SaveResult.Saved, result)
        return out
    }

    private fun parts(file: File): Map<String, ByteArray> = ZipFile(file).use { z ->
        z.entries().asSequence().filter { !it.isDirectory }.associate { it.name to z.getInputStream(it).readBytes() }
    }

    private fun part(file: File, name: String): String? = parts(file)[name]?.toString(Charsets.UTF_8)

    private fun reopen(file: File): Presentation = OpcPackage(file).use { pkg -> PptxParser(pkg, pkg.mainPart()!!).parse() }

    private fun Presentation.shapeWith(slide: Int, text: String): ShapeElement =
        slides[slide].elements.filterIsInstance<ShapeElement>().first { el ->
            el.text?.paragraphs?.any { p -> p.runs.joinToString("") { it.text }.contains(text) } == true
        }

    private fun ShapeElement.plain(): String = text!!.paragraphs.joinToString("\n") { p -> p.runs.joinToString("") { it.text } }

    /** Every part of [a] is byte-equal in [b] except [changed]; [b] also holds [added]. */
    private fun assertOnlyChanged(a: File, b: File, changed: Set<String>, added: Set<String> = emptySet()) {
        val pa = parts(a)
        val pb = parts(b)
        assertEquals(pa.keys + added, pb.keys)
        for ((name, bytes) in pa) {
            if (name in changed) continue
            assertArrayEquals("$name changed", bytes, pb[name])
        }
    }

    @Test
    fun editShapeTextKeepsRunAndBodyFormattingAndOtherParts() {
        val src = resource("mau_powerpoint.pptx")
        val state = openState(src)
        val doc = state.document as Presentation
        val shape = doc.shapeWith(2, "Bắt đầu")
        val source = shape.source!!
        assertTrue(source.editable)
        assertEquals("Bắt đầu", state.slideText(2, source))
        val before = shape.text!!.paragraphs[0].runs[0]

        assertTrue(state.setSlideText(2, source, -1, -1, "Bắt đầu ngay"))
        assertTrue(state.isDirty)
        // The viewer shows the new text at once, with the run's formatting.
        val shown = (state.document as Presentation).shapeWith(2, "Bắt đầu ngay")
        assertEquals("Bắt đầu ngay", shown.plain())
        assertEquals(before.sizePt, shown.text!!.paragraphs[0].runs[0].sizePt)
        assertTrue(shown.text!!.paragraphs[0].runs[0].bold)

        val out = save(state, "shape.pptx")
        assertOnlyChanged(src, out, setOf("ppt/slides/slide3.xml"))
        val xml = part(out, "ppt/slides/slide3.xml")!!
        assertTrue(xml, xml.contains("""<a:p><a:pPr algn="ctr"/><a:r><a:rPr b="1" sz="2200"/><a:t>Bắt đầu ngay</a:t></a:r></a:p>"""))
        assertTrue(xml.contains("""<a:bodyPr anchor="ctr" rtlCol="0"/>"""))
        assertTrue(xml.contains("<a:t>Kiểm tra</a:t>"))
        assertTrue(xml.contains("""<a:prstGeom prst="roundRect">"""))
        assertTrue(xml.contains("""<a:effectRef idx="2">"""))
        assertEquals("Bắt đầu ngay", reopen(out).shapeWith(2, "Bắt đầu ngay").plain())

        // Undo returns to the original text (now different from the saved file); redo brings the edit back.
        assertTrue(state.undo())
        assertTrue(state.isDirty)
        assertEquals("Bắt đầu", state.slideText(2, source))
        assertEquals("Bắt đầu", (state.document as Presentation).shapeWith(2, "Bắt đầu").plain())
        assertTrue(state.redo())
        assertEquals("Bắt đầu ngay", state.slideText(2, source))
    }

    @Test
    fun emptyShapeGetsTextAndTitlePlaceholderKeepsInheritance() {
        val src = resource("mau_powerpoint.pptx")
        val state = openState(src)
        val doc = state.document as Presentation
        // The arrow between the boxes has a text body with an empty paragraph.
        val arrow = doc.slides[2].elements.filterIsInstance<ShapeElement>().first { it.geometry.preset == "rightArrow" }
        assertEquals("", state.slideText(2, arrow.source!!))
        assertTrue(state.setSlideText(2, arrow.source!!, -1, -1, "Sau đó"))
        // A title placeholder takes its look from the layout and master: the slide only holds text.
        val title = doc.shapeWith(0, "Thư viện Office Viewer")
        assertTrue(state.setSlideText(0, title.source!!, -1, -1, "Thư viện Office Viewer 2"))
        val out = save(state, "empty.pptx")
        assertOnlyChanged(src, out, setOf("ppt/slides/slide1.xml", "ppt/slides/slide3.xml"))
        val s3 = part(out, "ppt/slides/slide3.xml")!!
        assertTrue(s3, s3.contains("""<a:p><a:pPr algn="ctr"/><a:r><a:t>Sau đó</a:t></a:r></a:p>"""))
        val s1 = part(out, "ppt/slides/slide1.xml")!!
        assertTrue(s1, s1.contains("""<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Thư viện Office Viewer 2</a:t></a:r></a:p></p:txBody>"""))
        val newTitle = reopen(out).shapeWith(0, "Thư viện Office Viewer 2")
        val oldTitle = reopen(src).shapeWith(0, "Thư viện Office Viewer")
        assertEquals(oldTitle.xf, newTitle.xf)
        assertEquals(oldTitle.text!!.paragraphs[0].runs[0].sizePt, newTitle.text!!.paragraphs[0].runs[0].sizePt)
    }

    @Test
    fun editTableCellKeepsCellPropertiesAndOtherCells() {
        val src = resource("mau_powerpoint.pptx")
        val state = openState(src)
        val doc = state.document as Presentation
        val table = doc.slides[3].elements.filterIsInstance<TableElement>().single()
        val source = table.source!!
        assertTrue(source.editable)
        assertEquals("Doanh thu", state.slideText(3, source, 0, 1))
        assertTrue(state.setSlideText(3, source, 0, 1, "Doanh thu (tỷ)"))
        val shown = (state.document as Presentation).slides[3].elements.filterIsInstance<TableElement>().single()
        assertEquals("Doanh thu (tỷ)", shown.rows[0].cells[1].text.paragraphs[0].runs.joinToString("") { it.text })

        val out = save(state, "table.pptx")
        assertOnlyChanged(src, out, setOf("ppt/slides/slide4.xml"))
        val xml = part(out, "ppt/slides/slide4.xml")!!
        assertTrue(xml, xml.contains("""<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Doanh thu (tỷ)</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>"""))
        assertTrue(xml.contains("<a:t>Lợi nhuận</a:t>"))
        assertTrue(xml.contains("{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"))
        val back = reopen(out).slides[3].elements.filterIsInstance<TableElement>().single()
        assertEquals("Doanh thu (tỷ)", back.rows[0].cells[1].text.paragraphs[0].runs.joinToString("") { it.text })
        assertEquals("Quý", back.rows[0].cells[0].text.paragraphs[0].runs.joinToString("") { it.text })
    }

    @Test
    fun editExistingNotesKeepsRunFormattingAndLinks() {
        val src = resource("notes.pptx")
        val state = openState(src)
        val old = state.slideNotes(0)!!
        assertEquals(
            "Mở đầu: cảm ơn mọi người đã tham dự.\nNhấn mạnh: doanh thu tăng nhờ kênh trực tuyến.\nSố liệu chi tiết ở trang báo cáo",
            old,
        )
        assertTrue(state.setSlideNotes(0, old.replace("kênh trực tuyến", "kênh bán lẻ trực tuyến")))
        val notes = (state.document as Presentation).slides[0].notes!!
        assertEquals("Nhấn mạnh: doanh thu tăng nhờ kênh bán lẻ trực tuyến.", notes.paragraphs[1].runs.joinToString("") { it.text })
        assertTrue(notes.paragraphs[1].runs[0].bold)

        val out = save(state, "notes_edit.pptx")
        assertOnlyChanged(src, out, setOf("ppt/notesSlides/notesSlide1.xml"))
        val xml = part(out, "ppt/notesSlides/notesSlide1.xml")!!
        // Unchanged paragraphs are kept as they were, the changed one keeps its two runs.
        assertTrue(xml.contains("<a:p><a:r><a:t>Mở đầu: cảm ơn mọi người đã tham dự.</a:t></a:r></a:p>"))
        assertTrue(xml, xml.contains("""<a:p><a:r><a:rPr b="1"/><a:t>Nhấn mạnh: </a:t></a:r><a:r><a:t>doanh thu tăng nhờ kênh bán lẻ trực tuyến.</a:t></a:r></a:p>"""))
        assertTrue(xml.contains("""<a:hlinkClick r:id="rId3"/>"""))
        assertTrue(xml.contains("""<p:ph idx="5" sz="quarter" type="sldNum"/>""") || xml.contains("""<p:ph type="sldNum" idx="5" sz="quarter"/>"""))
    }

    @Test
    fun notesOnSlideWithoutNotesUseTheExistingNotesMaster() {
        val src = resource("notes.pptx")
        val state = openState(src)
        assertEquals("", state.slideNotes(2))
        assertTrue(state.setSlideNotes(2, "Kết thúc\nCảm ơn"))
        assertEquals(
            listOf("Kết thúc", "Cảm ơn"),
            (state.document as Presentation).slides[2].notes!!.paragraphs.map { p -> p.runs.joinToString("") { it.text } },
        )
        val out = save(state, "notes_new.pptx")
        val created = "ppt/notesSlides/notesSlide3.xml"
        val createdRels = "ppt/notesSlides/_rels/notesSlide3.xml.rels"
        assertOnlyChanged(src, out, setOf("ppt/slides/_rels/slide3.xml.rels", "[Content_Types].xml"), setOf(created, createdRels))
        val slideRels = part(out, "ppt/slides/_rels/slide3.xml.rels")!!
        assertTrue(slideRels, Regex("""<Relationship [^>]*relationships/notesSlide"[^>]*/>""").find(slideRels)!!.value.contains("""Target="../notesSlides/notesSlide3.xml""""))
        val rels = part(out, createdRels)!!
        assertTrue(rels, rels.contains("""Target="../notesMasters/notesMaster1.xml""""))
        assertTrue(rels.contains("""Target="../slides/slide3.xml""""))
        val ct = part(out, "[Content_Types].xml")!!
        assertTrue(ct, Regex("""<Override [^>]*PartName="/ppt/notesSlides/notesSlide3.xml"[^>]*/>""").find(ct)!!.value.contains("notesSlide+xml"))
        assertTrue(part(out, created)!!.contains("<a:p><a:r><a:t>Kết thúc</a:t></a:r></a:p><a:p><a:r><a:t>Cảm ơn</a:t></a:r></a:p>"))
        assertEquals(
            listOf("Kết thúc", "Cảm ơn"),
            reopen(out).slides[2].notes!!.paragraphs.map { p -> p.runs.joinToString("") { it.text } },
        )

        // Clearing the new notes again makes the file as it was.
        assertTrue(state.setSlideNotes(2, ""))
        assertTrue(state.isDirty)
        assertNull((state.document as Presentation).slides[2].notes)
        val again = save(state, "notes_none.pptx")
        assertOnlyChanged(src, again, emptySet())
    }

    @Test
    fun notesOnFileWithoutNotesMasterCreateTheMasterAndItsTheme() {
        val src = resource("mau_powerpoint.pptx")
        val state = openState(src)
        assertEquals("", state.slideNotes(0))
        assertTrue(state.setSlideNotes(0, "Giới thiệu thư viện"))
        assertTrue(state.setSlideNotes(1, "Trang hai"))
        val out = save(state, "notes_master.pptx")
        val added = setOf(
            "ppt/notesSlides/notesSlide1.xml", "ppt/notesSlides/_rels/notesSlide1.xml.rels",
            "ppt/notesSlides/notesSlide2.xml", "ppt/notesSlides/_rels/notesSlide2.xml.rels",
            "ppt/notesMasters/notesMaster1.xml", "ppt/notesMasters/_rels/notesMaster1.xml.rels",
            "ppt/theme/theme2.xml",
        )
        val changed = setOf(
            "ppt/presentation.xml", "ppt/_rels/presentation.xml.rels", "[Content_Types].xml",
            "ppt/slides/_rels/slide1.xml.rels", "ppt/slides/_rels/slide2.xml.rels",
        )
        assertOnlyChanged(src, out, changed, added)
        assertArrayEquals(parts(src)["ppt/theme/theme1.xml"], parts(out)["ppt/theme/theme2.xml"])
        val presRels = part(out, "ppt/_rels/presentation.xml.rels")!!
        val masterRel = Regex("""<Relationship [^>]*relationships/notesMaster"[^>]*/>""").find(presRels)
        assertNotNull(presRels, masterRel)
        val relId = Regex("""Id="(rId\d+)"""").find(masterRel!!.value)!!.groupValues[1]
        val pres = part(out, "ppt/presentation.xml")!!
        assertTrue(pres, pres.contains("""</p:sldMasterIdLst><p:notesMasterIdLst><p:notesMasterId r:id="$relId"/></p:notesMasterIdLst><p:sldIdLst>"""))
        val ct = part(out, "[Content_Types].xml")!!
        assertTrue(ct.contains("/ppt/notesMasters/notesMaster1.xml"))
        assertTrue(ct.contains("/ppt/theme/theme2.xml"))
        assertTrue(ct.contains("/ppt/notesSlides/notesSlide2.xml"))
        assertTrue(part(out, "ppt/notesMasters/_rels/notesMaster1.xml.rels")!!.contains("""Target="../theme/theme2.xml""""))
        // Every new XML part is well-formed.
        for (name in added) XmlDom.parse(parts(out)[name]!!)
        val back = reopen(out)
        assertEquals("Giới thiệu thư viện", back.slides[0].notes!!.paragraphs[0].runs.joinToString("") { it.text })
        assertEquals("Trang hai", back.slides[1].notes!!.paragraphs[0].runs.joinToString("") { it.text })
        // Editing again from the saved file reuses the master it now has.
        val second = openState(out)
        assertTrue(second.setSlideNotes(2, "Trang ba"))
        val out2 = save(second, "notes_master2.pptx")
        assertFalse(parts(out2).containsKey("ppt/notesMasters/notesMaster2.xml"))
        assertTrue(parts(out2).containsKey("ppt/notesSlides/notesSlide3.xml"))
    }

    @Test
    fun shapesFromLayoutMasterAndSmartArtCannotBeEdited() {
        val src = resource("smartart_slides.pptx")
        val state = openState(src)
        val doc = state.document as Presentation
        val smart = doc.slides[0].elements.filterIsInstance<ShapeElement>().filter { it.source?.origin == SlideOrigin.SMARTART }
        assertTrue(smart.isNotEmpty())
        for (el in smart) {
            assertFalse(el.source!!.editable)
            assertNull(state.slideText(0, el.source!!))
            assertFalse(state.setSlideText(0, el.source!!, -1, -1, "x"))
        }
        val inherited = doc.slides.flatMap { it.elements }.filterIsInstance<ShapeElement>()
            .filter { it.source?.origin == SlideOrigin.MASTER || it.source?.origin == SlideOrigin.LAYOUT }
        for (el in inherited) assertFalse(el.source!!.editable)
        assertFalse(state.isDirty)
    }

    // ------------------------------------------------------------------ text patcher

    private fun body(paragraphs: String): Element = XmlDom.parse(
        """<p:txBody xmlns:a="${PptxTextPatcher.A_NS}" xmlns:p="${PptxTextPatcher.P_NS}"><a:bodyPr wrap="none"/><a:lstStyle/>$paragraphs</p:txBody>""".toByteArray(),
    ).documentElement

    private fun inner(el: Element): String {
        val xml = XmlDom.serialize(el.ownerDocument).toString(Charsets.UTF_8)
        return xml.substringAfter("<a:lstStyle/>").substringBefore("</p:txBody>")
    }

    @Test
    fun typedTextJoinsTheRunNextToItAndOtherRunsKeepTheirFormatting() {
        val tx = body("""<a:p><a:r><a:rPr b="1"/><a:t>Xin chào </a:t></a:r><a:r><a:rPr i="1"/><a:t>thế giới</a:t></a:r><a:endParaRPr sz="1400"/></a:p>""")
        PptxTextPatcher.setText(tx, "Xin chào cả thế giới!")
        assertEquals(
            """<a:p><a:r><a:rPr b="1"/><a:t>Xin chào cả </a:t></a:r><a:r><a:rPr i="1"/><a:t>thế giới!</a:t></a:r><a:endParaRPr sz="1400"/></a:p>""",
            inner(tx),
        )
        assertTrue(XmlDom.serialize(tx.ownerDocument).toString(Charsets.UTF_8).contains("""<a:bodyPr wrap="none"/>"""))
        // A word typed over another takes the replaced word's formatting.
        PptxTextPatcher.setText(tx, "Xin chào cả vũ trụ!")
        assertEquals(
            """<a:p><a:r><a:rPr b="1"/><a:t>Xin chào cả </a:t></a:r><a:r><a:rPr i="1"/><a:t>vũ trụ!</a:t></a:r><a:endParaRPr sz="1400"/></a:p>""",
            inner(tx),
        )
    }

    @Test
    fun enterSplitsParagraphCopyingItsPropertiesAndDeletingJoinsThem() {
        val tx = body(
            """<a:p><a:pPr lvl="1"/><a:r><a:rPr sz="2000"/><a:t>Một hai</a:t></a:r><a:endParaRPr sz="2000"/></a:p>""" +
                """<a:p><a:pPr algn="r"/><a:r><a:t>Ba</a:t></a:r></a:p>""",
        )
        PptxTextPatcher.setText(tx, "Một\nhai\nBa")
        assertEquals(
            """<a:p><a:pPr lvl="1"/><a:r><a:rPr sz="2000"/><a:t>Một</a:t></a:r><a:endParaRPr sz="2000"/></a:p>""" +
                """<a:p><a:pPr lvl="1"/><a:r><a:rPr sz="2000"/><a:t>hai</a:t></a:r><a:endParaRPr sz="2000"/></a:p>""" +
                """<a:p><a:pPr algn="r"/><a:r><a:t>Ba</a:t></a:r></a:p>""",
            inner(tx),
        )
        PptxTextPatcher.setText(tx, "Một\nhaiBa")
        assertEquals(
            """<a:p><a:pPr lvl="1"/><a:r><a:rPr sz="2000"/><a:t>Một</a:t></a:r><a:endParaRPr sz="2000"/></a:p>""" +
                """<a:p><a:pPr lvl="1"/><a:r><a:rPr sz="2000"/><a:t>hai</a:t></a:r><a:r><a:t>Ba</a:t></a:r><a:endParaRPr sz="2000"/></a:p>""",
            inner(tx),
        )
    }

    @Test
    fun lineBreaksFieldsAndUnchangedParagraphsStayAsTheyWere() {
        val tx = body(
            """<a:p><a:r><a:t>Dòng một</a:t></a:r><a:br><a:rPr sz="1200"/></a:br><a:r><a:t>Dòng hai</a:t></a:r></a:p>""" +
                """<a:p><a:fld id="{A}" type="slidenum"><a:rPr lang="vi-VN"/><a:t>3</a:t></a:fld><a:r><a:t> / 9</a:t></a:r></a:p>""",
        )
        val second = XmlDom.childElements(tx, "p")[1]
        assertEquals("Dòng một\nDòng hai\n3 / 9", PptxTextPatcher.textOf(tx))
        PptxTextPatcher.setText(tx, "Dòng một\nDòng hai mới\n3 / 9")
        assertEquals(
            """<a:p><a:r><a:t>Dòng một</a:t></a:r><a:br><a:rPr sz="1200"/></a:br><a:r><a:t>Dòng hai mới</a:t></a:r></a:p>""" +
                """<a:p><a:fld id="{A}" type="slidenum"><a:rPr lang="vi-VN"/><a:t>3</a:t></a:fld><a:r><a:t> / 9</a:t></a:r></a:p>""",
            inner(tx),
        )
        // The second paragraph is the very same element.
        assertTrue(XmlDom.childElements(tx, "p")[1] === second)
        // Changing a field's text makes it a plain run with the field's formatting.
        PptxTextPatcher.setText(tx, "Dòng một\nDòng hai mới\nX / 9")
        assertTrue(inner(tx), inner(tx).endsWith("""<a:p><a:r><a:rPr lang="vi-VN"/><a:t>X</a:t></a:r><a:r><a:t> / 9</a:t></a:r></a:p>"""))
    }

    @Test
    fun clearingTextLeavesOneParagraphWithItsEndProperties() {
        val tx = body("""<a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="2400"/><a:t>Tiêu đề</a:t></a:r><a:endParaRPr sz="2400"/></a:p><a:p><a:r><a:t>Phụ</a:t></a:r></a:p>""")
        PptxTextPatcher.setText(tx, "")
        assertEquals("""<a:p><a:pPr algn="ctr"/><a:endParaRPr sz="2400"/></a:p>""", inner(tx))
        PptxTextPatcher.setText(tx, "Mới")
        assertEquals("""<a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="2400"/><a:t>Mới</a:t></a:r><a:endParaRPr sz="2400"/></a:p>""", inner(tx))
    }
}
