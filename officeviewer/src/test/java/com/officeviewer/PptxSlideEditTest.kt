package com.officeviewer

import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.edit.XmlDom
import com.officeviewer.internal.pptx.EmuFrame
import com.officeviewer.internal.pptx.PptxEditSession
import com.officeviewer.internal.pptx.PptxFramePatcher
import com.officeviewer.internal.pptx.PptxParser
import com.officeviewer.internal.pptx.PptxTextPatcher
import com.officeviewer.model.ChartElement
import com.officeviewer.model.Presentation
import com.officeviewer.model.ShapeElement
import com.officeviewer.model.SlideOrigin
import com.officeviewer.model.SlideSource
import com.officeviewer.model.Transform
import com.officeviewer.model.source
import com.officeviewer.ui.OfficeEditState
import com.officeviewer.ui.SaveResult
import kotlinx.coroutines.runBlocking
import org.junit.Assert.assertArrayEquals
import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertNotEquals
import org.junit.Assert.assertNotNull
import org.junit.Assert.assertNull
import org.junit.Assert.assertTrue
import org.junit.Rule
import org.junit.Test
import org.junit.rules.TemporaryFolder
import org.w3c.dom.Document
import org.w3c.dom.Element
import java.io.File
import java.util.zip.ZipEntry
import java.util.zip.ZipFile
import java.util.zip.ZipOutputStream

class PptxSlideEditTest {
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

    private fun doc(file: File, name: String): Document = XmlDom.parse(parts(file)[name] ?: error("No $name in $file"))

    private fun reopen(file: File): Presentation = OpcPackage(file).use { pkg -> PptxParser(pkg, pkg.mainPart()!!).parse() }

    private fun OfficeEditState.presentation() = document as Presentation

    private fun Presentation.texts(slide: Int): List<String> = slides[slide].elements.filterIsInstance<ShapeElement>()
        .filter { it.source?.origin == SlideOrigin.SLIDE }
        .mapNotNull { el -> el.text?.paragraphs?.joinToString("\n") { p -> p.runs.joinToString("") { it.text } } }
        .filter { it.isNotBlank() }

    private fun Presentation.notes(slide: Int): String? =
        slides[slide].notes?.paragraphs?.joinToString("\n") { p -> p.runs.joinToString("") { it.text } }

    private fun Presentation.sourceOf(slide: Int, item: Int): SlideSource =
        slides[slide].elements.first { it.source?.path == listOf(item) }.source!!

    /** Every part of [a] is byte-equal in [b] except [changed]. */
    private fun assertOnlyChanged(a: File, b: File, changed: Set<String>) {
        val pa = parts(a)
        val pb = parts(b)
        assertEquals(pa.keys, pb.keys)
        for ((name, bytes) in pa) if (name !in changed) assertArrayEquals("$name changed", bytes, pb[name])
    }

    /** (id, slide part) of the slide list, in order. */
    private fun slideList(file: File): List<Pair<Long, String>> {
        val pres = doc(file, "ppt/presentation.xml")
        val rels = relsOf(file, "ppt/presentation.xml").associate { it.first to it.third }
        val lst = XmlDom.firstChild(pres.documentElement, "sldIdLst")!!
        return XmlDom.childElements(lst, "sldId").map { el ->
            el.getAttribute("id").toLong() to rels.getValue(el.getAttributeNS(XmlDom.REL_NS, "id"))
        }
    }

    /** (id, type's last segment, resolved target) of the internal relationships of [part]. */
    private fun relsOf(file: File, part: String): List<Triple<String, String, String>> {
        val dir = part.substringBeforeLast('/', "")
        val name = part.substringAfterLast('/')
        val relsPath = if (dir.isEmpty()) "_rels/$name.rels" else "$dir/_rels/$name.rels"
        val bytes = parts(file)[relsPath] ?: return emptyList()
        return XmlDom.childElements(XmlDom.parse(bytes).documentElement, "Relationship")
            .filter { !it.getAttribute("TargetMode").equals("External", true) }
            .map { Triple(it.getAttribute("Id"), it.getAttribute("Type").substringAfterLast('/'), OpcPackage.resolve(dir, it.getAttribute("Target"))) }
    }

    /**
     * The package is whole: every relationship points at a part that is there, every part has a
     * content type and every override names a part, slide ids are unique and in range, and no two
     * owners share a notes page, chart, diagram or embedded workbook.
     */
    private fun assertValidPackage(file: File) {
        val all = parts(file)
        val names = all.keys.map { it.lowercase() }.toSet()
        val ct = XmlDom.parse(all.getValue("[Content_Types].xml")).documentElement
        val overrides = XmlDom.childElements(ct, "Override").map { it.getAttribute("PartName").trimStart('/').lowercase() }
        val defaults = XmlDom.childElements(ct, "Default").map { it.getAttribute("Extension").lowercase() }.toSet()
        for (o in overrides) assertTrue("Override for missing part $o", o in names)
        for (name in all.keys) {
            if (name == "[Content_Types].xml") continue
            val ext = name.substringAfterLast('.').lowercase()
            assertTrue("No content type for $name", name.lowercase() in overrides || ext in defaults)
        }
        val owners = HashMap<String, MutableList<String>>()
        for (relsPath in all.keys.filter { it.endsWith(".rels") }) {
            val owner = relsPath.replace("_rels/", "").removeSuffix(".rels")
            if (owner.isNotEmpty()) assertTrue("Relationships of missing part $owner", owner.lowercase() in names)
            for ((_, type, target) in relsOf(file, owner)) {
                assertTrue("$owner points at missing $target", target.lowercase() in names)
                if (type in OWNED) owners.getOrPut(target) { ArrayList() }.add(owner)
            }
        }
        for ((target, by) in owners) assertEquals("$target shared by $by", 1, by.size)
        val ids = slideList(file).map { it.first }
        assertEquals(ids.size, ids.toSet().size)
        assertTrue(ids.all { it in 256 until 2147483648L })
    }

    private val OWNED = setOf("notesSlide", "chart", "diagramData", "diagramDrawing", "package")

    private fun frameIn(file: File, slidePart: String, item: Int): Transform =
        PptxFramePatcher.frameOf(PptxFramePatcher.xfrmOf(PptxTextPatcher.locate(doc(file, slidePart), listOf(item))!!)!!)!!

    /** [src] with [edit] applied to the text of its part [part]. */
    private fun rewrite(src: File, name: String, part: String, edit: (String) -> String): File {
        val out = File(tmp.root, name)
        ZipFile(src).use { z ->
            ZipOutputStream(out.outputStream()).use { zos ->
                for (e in z.entries()) {
                    var bytes = z.getInputStream(e).readBytes()
                    if (e.name == part) bytes = edit(String(bytes)).toByteArray()
                    zos.putNextEntry(ZipEntry(e.name))
                    zos.write(bytes)
                    zos.closeEntry()
                }
            }
        }
        return out
    }

    // ------------------------------------------------------------------ position and size

    @Test
    fun moveAndResizeWriteEmuOfThatShapeOnly() {
        val src = resource("mau_powerpoint.pptx")
        val state = openState(src)
        // Slide 3, item 5 (after the tree's own nvGrpSpPr and grpSpPr): the diamond at (4572000, 2286000), 2743200 x 1463040.
        val before = state.slideItemFrame(2, 5)!!
        assertEquals(4572000f, before.x)
        assertEquals(2743200f, before.w)
        assertTrue(state.setSlideItemFrame(2, 5, 5000000f, 2500000f, 3000000f, 1500000f))
        assertEquals(5000000f, state.slideItemFrame(2, 5)!!.x)
        assertEquals(5000000f, state.presentation().slides[2].elements.first { it.source?.path == listOf(5) }.xf.x)

        val out = save(state, "moved.pptx")
        assertOnlyChanged(src, out, setOf("ppt/slides/slide3.xml"))
        val f = frameIn(out, "ppt/slides/slide3.xml", 5)
        assertEquals(listOf(5000000f, 2500000f, 3000000f, 1500000f), listOf(f.x, f.y, f.w, f.h))
        assertEquals(frameIn(src, "ppt/slides/slide3.xml", 3), frameIn(out, "ppt/slides/slide3.xml", 3))
        val shape = reopen(out).slides[2].elements.filterIsInstance<ShapeElement>().first { it.source?.path == listOf(5) }
        assertEquals(5000000f, shape.xf.x)
        assertEquals(1500000f, shape.xf.h)
        assertEquals("Kiểm tra", shape.text!!.paragraphs[0].runs.joinToString("") { it.text })

        assertTrue(state.undo())
        assertEquals(before, state.slideItemFrame(2, 5))
        assertTrue(state.redo())
        assertEquals(3000000f, state.slideItemFrame(2, 5)!!.w)
        assertFalse(state.setSlideItemFrame(2, 5, 5000000f, 2500000f, 3000000f, 1500000f))
    }

    @Test
    fun placeholderTakingItsPlaceFromTheLayoutGetsItsOwnTransform() {
        val src = resource("mau_powerpoint.pptx")
        assertNull(PptxFramePatcher.xfrmOf(PptxTextPatcher.locate(doc(src, "ppt/slides/slide3.xml"), listOf(2))!!))
        val state = openState(src)
        val inherited = state.slideItemFrame(2, 2)!!
        val shown = state.presentation().slides[2].elements.filterIsInstance<ShapeElement>().first { it.source?.path == listOf(2) }
        assertEquals(shown.xf, inherited)

        assertTrue(state.setSlideItemFrame(2, 2, inherited.x + 914400f, inherited.y, inherited.w - 914400f, inherited.h))
        val out = save(state, "title.pptx")
        val title = PptxTextPatcher.locate(doc(out, "ppt/slides/slide3.xml"), listOf(2))!!
        val spPr = XmlDom.firstChild(title, "spPr")!!
        assertEquals("xfrm", XmlDom.localNameOf(XmlDom.childElements(spPr).first()))
        val f = PptxFramePatcher.frameOf(PptxFramePatcher.xfrmOf(title)!!)!!
        assertEquals(inherited.x + 914400f, f.x)
        assertEquals(inherited.w - 914400f, f.w)
        // Still a placeholder: its text keeps the style it inherits.
        assertNotNull(XmlDom.firstChild(XmlDom.firstChild(XmlDom.firstChild(title, "nvSpPr")!!, "nvPr")!!, "ph"))
        val reread = reopen(out).slides[2].elements.filterIsInstance<ShapeElement>().first { it.source?.path == listOf(2) }
        assertEquals(inherited.x + 914400f, reread.xf.x)
        assertEquals(shown.text!!.paragraphs[0].runs[0].sizePt, reread.text!!.paragraphs[0].runs[0].sizePt)
    }

    @Test
    fun tablePictureAndConnectorMoveTheirOwnTransforms() {
        val src = resource("mau_powerpoint.pptx")
        val state = openState(src)
        val table = state.slideItemFrame(3, 3)!!
        val picture = state.slideItemFrame(3, 4)!!
        val line = state.slideItemFrame(2, 9)!!
        assertTrue(state.setSlideItemFrame(3, 3, table.x, table.y + 12700f, table.w, table.h))
        assertTrue(state.setSlideItemFrame(3, 4, picture.x - 12700f, picture.y, picture.w / 2, picture.h / 2))
        assertTrue(state.setSlideItemFrame(2, 9, line.x, line.y - 914400f, line.w, line.h))
        val out = save(state, "frames.pptx")
        assertOnlyChanged(src, out, setOf("ppt/slides/slide3.xml", "ppt/slides/slide4.xml"))
        val frame = PptxTextPatcher.locate(doc(out, "ppt/slides/slide4.xml"), listOf(3))!!
        assertEquals("p:xfrm", XmlDom.firstChild(frame, "xfrm")!!.nodeName)
        assertEquals(table.y + 12700f, frameIn(out, "ppt/slides/slide4.xml", 3).y)
        assertEquals(picture.w / 2, frameIn(out, "ppt/slides/slide4.xml", 4).w)
        assertEquals(line.y - 914400f, frameIn(out, "ppt/slides/slide3.xml", 9).y)
    }

    @Test
    fun movingAGroupKeepsItsChildSpaceSoChildrenFollow() {
        val doc = XmlDom.parse(
            ("""<p:sld xmlns:a="${PptxTextPatcher.A_NS}" xmlns:p="${PptxTextPatcher.P_NS}"><p:cSld><p:spTree>""" +
                """<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>""" +
                """<p:grpSp><p:nvGrpSpPr><p:cNvPr id="2" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>""" +
                """<p:grpSpPr><a:xfrm rot="600000"><a:off x="100" y="200"/><a:ext cx="1000" cy="500"/></a:xfrm></p:grpSpPr>""" +
                """<p:sp><p:nvSpPr><p:cNvPr id="3" name="S"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp>""" +
                """</p:grpSp></p:spTree></p:cSld></p:sld>""").toByteArray(),
        )
        val group = PptxTextPatcher.locate(doc, listOf(2))!!
        assertEquals("grpSp", XmlDom.localNameOf(group))
        PptxFramePatcher.setFrame(group, EmuFrame(300, 400, 2000, 1000), null)
        val xfrm = PptxFramePatcher.xfrmOf(group)!!
        assertEquals("600000", xfrm.getAttribute("rot"))
        assertEquals(listOf("off", "ext", "chOff", "chExt"), XmlDom.childElements(xfrm).map { XmlDom.localNameOf(it) })
        assertEquals("100", XmlDom.firstChild(xfrm, "chOff")!!.getAttribute("x"))
        assertEquals("1000", XmlDom.firstChild(xfrm, "chExt")!!.getAttribute("cx"))
        assertEquals("2000", XmlDom.firstChild(xfrm, "ext")!!.getAttribute("cx"))

        // A shape with no transform of its own gets one at the start of spPr, with the rotation it showed.
        val sp = XmlDom.firstChild(group, "sp")!!
        PptxFramePatcher.setFrame(sp, EmuFrame(1, 2, 3, 4), Transform(0f, 0f, 0f, 0f, rotation = 90f, flipH = true))
        val spX = PptxFramePatcher.xfrmOf(sp)!!
        assertEquals("5400000", spX.getAttribute("rot"))
        assertEquals("1", spX.getAttribute("flipH"))
        val f = PptxFramePatcher.frameOf(spX)!!
        assertEquals(listOf(1f, 2f, 3f, 4f), listOf(f.x, f.y, f.w, f.h))
    }

    @Test
    fun smartArtShapesMoveWithTheirFrame() {
        val state = openState(resource("smartart_slides.pptx"))
        val inner = state.presentation().slides[0].elements.first { it.source?.origin == SlideOrigin.SMARTART }
        assertEquals(2, inner.source!!.item)
        assertFalse(inner.source!!.editable)
        val frame = state.slideItemFrame(0, 2)!!
        assertTrue(state.setSlideItemFrame(0, 2, frame.x + 100000f, frame.y, frame.w, frame.h))
        val moved = state.presentation().slides[0].elements.first { it.source?.origin == SlideOrigin.SMARTART }
        assertEquals(inner.xf.x + 100000f, moved.xf.x, 0.5f)
    }

    @Test
    fun itemsOutsideTheSlidesOwnTreeCannotBeMoved() {
        val state = openState(resource("mau_powerpoint.pptx"))
        assertNull(state.slideItemFrame(2, 99))
        assertNull(state.slideItemFrame(9, 0))
        assertFalse(state.setSlideItemFrame(9, 0, 0f, 0f, 1f, 1f))
        assertNull(SlideSource(SlideOrigin.LAYOUT, null).item)
        assertNull(SlideSource(SlideOrigin.MASTER, listOf(1)).item)
        assertEquals(2, SlideSource(SlideOrigin.SLIDE, listOf(2, 0)).item)
    }

    // ------------------------------------------------------------------ order

    @Test
    fun reorderingChangesOnlyTheSlideList() {
        val src = resource("mau_powerpoint.pptx")
        val state = openState(src)
        val first = state.presentation().texts(0)
        val list = slideList(src)
        assertTrue(state.moveSlide(0, 2))
        assertEquals(first, state.presentation().texts(2))
        assertFalse(state.moveSlide(1, 1))

        val out = save(state, "order.pptx")
        assertOnlyChanged(src, out, setOf("ppt/presentation.xml"))
        assertEquals(listOf(list[1], list[2], list[0], list[3]), slideList(out))
        assertEquals(first, reopen(out).texts(2))
        assertValidPackage(out)

        assertTrue(state.moveSlide(3, 0))
        assertEquals(list[3], slideList(save(state, "order2.pptx")).first())
        assertTrue(state.undo())
        assertTrue(state.undo())
        assertEquals(list, slideList(save(state, "order3.pptx")))
    }

    @Test
    fun editsFollowTheirSlideWhenSlidesMove() {
        val state = openState(resource("mau_powerpoint.pptx"))
        val source = state.presentation().sourceOf(2, 3)
        assertTrue(state.setSlideText(2, source, -1, -1, "Bắt đầu ngay"))
        assertTrue(state.moveSlide(2, 0))
        assertTrue("Bắt đầu ngay" in state.presentation().texts(0))
        assertEquals("Bắt đầu ngay", state.slideText(0, source))
        assertTrue(state.undo())
        assertTrue("Bắt đầu ngay" in state.presentation().texts(2))
        assertTrue(state.undo())
        assertEquals("Bắt đầu", state.slideText(2, source))
    }

    @Test
    fun hiddenSlidesKeepTheirPlaceWhenShownSlidesMove() {
        val src = rewrite(resource("mau_powerpoint.pptx"), "hidden.pptx", "ppt/slides/slide2.xml") {
            it.replaceFirst("<p:sld ", "<p:sld show=\"0\" ")
        }
        val state = openState(src)
        assertEquals(3, state.presentation().slides.size)
        assertTrue(state.moveSlide(2, 0))
        val out = save(state, "hidden_moved.pptx")
        assertEquals(
            listOf("ppt/slides/slide4.xml", "ppt/slides/slide1.xml", "ppt/slides/slide2.xml", "ppt/slides/slide3.xml"),
            slideList(out).map { it.second },
        )
        assertTrue(state.deleteSlide(0))
        assertTrue(state.deleteSlide(0))
        assertFalse(state.deleteSlide(0))
        assertValidPackage(save(state, "hidden_deleted.pptx"))
    }

    // ------------------------------------------------------------------ duplicate

    @Test
    fun duplicateGetsItsOwnIdPartAndNotesPage() {
        val src = resource("notes.pptx")
        val state = openState(src)
        val p0 = state.presentation()
        val notes = p0.notes(0)
        assertNotNull(notes)
        assertTrue(state.duplicateSlide(0))
        val p = state.presentation()
        assertEquals(p0.slides.size + 1, p.slides.size)
        assertEquals(p0.texts(0), p.texts(1))
        assertEquals(notes, p.notes(1))
        // Its notes are its own.
        assertTrue(state.setSlideNotes(1, "Ghi chú của bản sao"))
        assertEquals(notes, state.presentation().notes(0))

        val out = save(state, "dup.pptx")
        assertValidPackage(out)
        val list = slideList(out)
        assertEquals(4, list.size)
        val copy = list[1].second
        assertFalse(copy in parts(src))
        assertTrue(list[1].first > slideList(src).maxOf { it.first })
        val copyNotes = relsOf(out, copy).single { it.second == "notesSlide" }.third
        assertNotEquals("ppt/notesSlides/notesSlide1.xml", copyNotes)
        assertEquals(copy, relsOf(out, copyNotes).single { it.second == "slide" }.third)
        assertArrayEquals(parts(src)["ppt/notesSlides/notesSlide1.xml"], parts(out)["ppt/notesSlides/notesSlide1.xml"])
        assertArrayEquals(parts(src)["ppt/slides/slide1.xml"], parts(out)["ppt/slides/slide1.xml"])
        val r = reopen(out)
        assertEquals(notes, r.notes(0))
        assertEquals("Ghi chú của bản sao", r.notes(1))
        assertEquals(r.texts(0), r.texts(1))

        assertTrue(state.undo())
        assertTrue(state.undo())
        assertEquals(parts(src).keys, parts(save(state, "undup.pptx")).keys)
    }

    @Test
    fun duplicateCarriesTheSlidesEditsAndThenGoesItsOwnWay() {
        val state = openState(resource("mau_powerpoint.pptx"))
        val source = state.presentation().sourceOf(2, 3)
        assertTrue(state.setSlideText(2, source, -1, -1, "Bắt đầu ngay"))
        assertTrue(state.setSlideItemFrame(2, 3, 1000000f, 2000000f, 2000000f, 1000000f))
        assertTrue(state.duplicateSlide(2))
        assertEquals("Bắt đầu ngay", state.slideText(3, source))
        assertEquals(1000000f, state.slideItemFrame(3, 3)!!.x)
        assertTrue(state.setSlideText(3, source, -1, -1, "Bản sao"))
        assertTrue(state.setSlideItemFrame(3, 3, 0f, 0f, 2000000f, 1000000f))
        assertEquals("Bắt đầu ngay", state.slideText(2, source))
        assertEquals(1000000f, state.slideItemFrame(2, 3)!!.x)

        val out = save(state, "dup_edits.pptx")
        assertValidPackage(out)
        val r = reopen(out)
        assertEquals(5, r.slides.size)
        assertTrue("Bắt đầu ngay" in r.texts(2))
        assertTrue("Bản sao" in r.texts(3))
        assertEquals(0f, r.slides[3].elements.first { it.source?.path == listOf(3) }.xf.x)
        assertEquals(1000000f, r.slides[2].elements.first { it.source?.path == listOf(3) }.xf.x)
    }

    @Test
    fun duplicateOwnsCopiesOfItsChartsAndTheirWorkbooks() {
        val src = resource("chart_slides.pptx")
        val state = openState(src)
        assertTrue(state.duplicateSlide(0))
        val out = save(state, "dup_charts.pptx")
        assertValidPackage(out)
        val copy = slideList(out)[1].second
        val charts = relsOf(out, copy).filter { it.second == "chart" }.map { it.third }
        assertEquals(2, charts.size)
        assertTrue(charts.none { it in parts(src) })
        val ct = String(parts(out).getValue("[Content_Types].xml"))
        for (chart in charts) {
            assertTrue(ct.contains("PartName=\"/$chart\""))
            val book = relsOf(out, chart).single { it.second == "package" }.third
            assertFalse(book in parts(src))
            assertTrue(parts(out).getValue(book).isNotEmpty())
        }
        val r = reopen(out)
        assertEquals(3, r.slides.size)
        assertEquals(2, r.slides[1].elements.filterIsInstance<ChartElement>().size)
    }

    @Test
    fun duplicateOwnsCopiesOfItsSmartArtParts() {
        val src = resource("smartart_slides.pptx")
        val state = openState(src)
        assertTrue(state.duplicateSlide(0))
        val out = save(state, "dup_smartart.pptx")
        assertValidPackage(out)
        val copy = slideList(out)[1].second
        val targets = relsOf(out, copy).map { it.third }
        assertEquals(2, targets.size)
        assertTrue(targets.none { it in parts(src) })
        val r = reopen(out)
        assertEquals(r.slides[0].elements.size, r.slides[1].elements.size)
    }

    // ------------------------------------------------------------------ delete

    @Test
    fun deleteRemovesTheSlideItsNotesAndEveryReferenceToThem() {
        val src = resource("notes.pptx")
        val state = openState(src)
        val third = state.presentation().texts(2)
        assertTrue(state.deleteSlide(1))
        assertEquals(2, state.presentation().slides.size)
        assertEquals(third, state.presentation().texts(1))

        val out = save(state, "deleted.pptx")
        assertValidPackage(out)
        val names = parts(out).keys
        for (gone in listOf(
            "ppt/slides/slide2.xml", "ppt/slides/_rels/slide2.xml.rels",
            "ppt/notesSlides/notesSlide2.xml", "ppt/notesSlides/_rels/notesSlide2.xml.rels",
        )) assertFalse("$gone left behind", gone in names)
        val ct = String(parts(out).getValue("[Content_Types].xml"))
        assertFalse(ct.contains("/ppt/slides/slide2.xml"))
        assertFalse(ct.contains("/ppt/notesSlides/notesSlide2.xml"))
        assertTrue(relsOf(out, "ppt/presentation.xml").none { it.third == "ppt/slides/slide2.xml" })
        assertEquals(listOf("ppt/slides/slide1.xml", "ppt/slides/slide3.xml"), slideList(out).map { it.second })
        // Shared parts stay.
        assertTrue("ppt/notesSlides/notesSlide1.xml" in names)
        assertTrue("ppt/slideLayouts/slideLayout2.xml" in names)

        assertTrue(state.undo())
        assertEquals(3, state.presentation().slides.size)
        assertEquals(parts(src).keys, parts(save(state, "undeleted.pptx")).keys)
    }

    @Test
    fun deletingALinkedSlideDropsTheLinksToIt() {
        val src = resource("links_slides.pptx")
        val state = openState(src)
        assertTrue(state.deleteSlide(state.presentation().slides.lastIndex))
        val out = save(state, "unlinked.pptx")
        assertValidPackage(out)
        assertTrue(relsOf(out, "ppt/slides/slide1.xml").none { it.second == "slide" })
        val slide1 = String(parts(out).getValue("ppt/slides/slide1.xml"))
        assertFalse(slide1.contains("hlinksldjump"))
        // The web link stays.
        assertTrue(slide1.contains("r:id=\"rId2\""))
        assertFalse("ppt/slides/slide3.xml" in parts(out))
    }

    @Test
    fun theOnlySlideCannotBeDeleted() {
        val state = openState(resource("smartart_slides.pptx"))
        assertFalse(state.deleteSlide(0))
        assertFalse(state.isDirty)
        assertTrue(state.duplicateSlide(0))
        assertTrue(state.deleteSlide(0))
        assertFalse(state.deleteSlide(0))
        val out = save(state, "only.pptx")
        assertValidPackage(out)
        assertEquals(1, slideList(out).size)
        assertFalse("ppt/slides/slide1.xml" in parts(out))
        assertFalse("ppt/diagrams/data1.xml" in parts(out))
        assertEquals(1, reopen(out).slides.size)
    }

    // ------------------------------------------------------------------ sections

    /** [src] with its slide sections set to [sections] (lists of slide ids). */
    private fun withSections(src: File, sections: List<List<Long>>): File {
        val p14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
        val list = sections.withIndex().joinToString("") { (i, ids) ->
            """<p14:section name="S$i" id="{00000000-0000-0000-0000-00000000000$i}"><p14:sldIdLst>""" +
                ids.joinToString("") { """<p14:sldId id="$it"/>""" } + "</p14:sldIdLst></p14:section>"
        }
        val ext = """<p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}">""" +
            """<p14:sectionLst xmlns:p14="$p14">$list</p14:sectionLst></p:ext></p:extLst>"""
        return rewrite(src, "sections_${src.name}", "ppt/presentation.xml") { xml ->
            xml.replace(Regex("<p:extLst>.*</p:extLst>", RegexOption.DOT_MATCHES_ALL), "").replace("</p:presentation>", "$ext</p:presentation>")
        }
    }

    private fun sections(file: File): List<List<Long>>? {
        val found = doc(file, "ppt/presentation.xml").getElementsByTagNameNS("*", "section")
        if (found.length == 0) return null
        return (0 until found.length).map { i ->
            val s = found.item(i) as Element
            XmlDom.childElements(XmlDom.firstChild(s, "sldIdLst")!!, "sldId").map { it.getAttribute("id").toLong() }
        }
    }

    @Test
    fun sectionsFollowCopiesAndDeletesAndAreDroppedWhenSplit() {
        val plain = resource("mau_powerpoint.pptx")
        val ids = slideList(plain).map { it.first }
        val src = withSections(plain, listOf(ids.take(2), ids.drop(2)))
        val state = openState(src)
        assertTrue(state.duplicateSlide(0))
        assertTrue(state.deleteSlide(3))
        val out = save(state, "sections.pptx")
        assertValidPackage(out)
        val copyId = slideList(out)[1].first
        assertEquals(listOf(listOf(ids[0], copyId, ids[1]), listOf(ids[3])), sections(out))

        // Moving the last slide to the front would split a section: the sections go.
        assertTrue(state.moveSlide(3, 0))
        assertNull(sections(save(state, "split.pptx")))
        // Moving within a section keeps them.
        assertTrue(state.undo())
        assertTrue(state.moveSlide(1, 0))
        assertEquals(listOf(listOf(copyId, ids[0], ids[1]), listOf(ids[3])), sections(save(state, "within.pptx")))
    }
}
