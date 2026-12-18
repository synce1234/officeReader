package com.officeviewer

import com.officeviewer.internal.TextSearch
import com.officeviewer.model.LinkTarget
import com.officeviewer.model.Presentation
import com.officeviewer.model.TextBody
import com.officeviewer.ui.slide.findInSlides
import org.junit.Assert.assertEquals
import org.junit.Assert.assertNull
import org.junit.Assert.assertTrue
import org.junit.Test
import java.io.File

class SpeakerNotesTest {
    private fun resource(name: String): File = File(javaClass.classLoader!!.getResource(name)!!.toURI())

    private fun lines(b: TextBody) = b.paragraphs.map { p -> p.runs.joinToString("") { it.text } }

    @Test
    fun pptxNotes() {
        val p = OfficeReader.read(resource("notes.pptx")) as Presentation
        val notes = p.slides[0].notes!!
        assertEquals(
            listOf(
                "Mở đầu: cảm ơn mọi người đã tham dự.",
                "Nhấn mạnh: doanh thu tăng nhờ kênh trực tuyến.",
                "Số liệu chi tiết ở trang báo cáo",
            ),
            lines(notes),
        )
        val emphasis = notes.paragraphs[1].runs
        assertTrue(emphasis[0].bold)
        assertTrue(!emphasis[1].bold)
        // A link in the notes resolves against the notes page's relationships.
        assertEquals(LinkTarget.Url("https://example.com/bao-cao"), notes.paragraphs[2].runs.last().link)
        assertTrue(notes.paragraphs[2].marginLeftEmu > notes.paragraphs[1].marginLeftEmu)
        // An empty notes page and no notes page both mean no notes; slide text is not taken for notes.
        assertNull(p.slides[1].notes)
        assertNull(p.slides[2].notes)
    }

    @Test
    fun pptNotes() {
        val p = OfficeReader.read(resource("notes97.ppt")) as Presentation
        assertEquals(2, p.slides.size)
        assertEquals(
            listOf("Nhắc khán giả về số liệu quý 4.", "Sau đó chuyển sang phần hỏi đáp."),
            lines(p.slides[0].notes!!),
        )
        assertNull(p.slides[1].notes)
    }

    @Test
    fun findSearchesNotesWhenShown() {
        val p = OfficeReader.read(resource("notes.pptx")) as Presentation
        val folded = TextSearch.query("kenh truc tuyen")!!
        val found = findInSlides(p, folded)
        assertEquals(1, found.size)
        assertEquals(0, found[0].slide)
        assertTrue(found[0].body === p.slides[0].notes)
        assertEquals(1, found[0].para)
        assertTrue(findInSlides(p, folded, notes = false).isEmpty())
    }

    @Test
    fun presentationsWithoutNotes() {
        val p = OfficeReader.read(resource("mau_powerpoint.pptx")) as Presentation
        assertTrue(p.slides.all { it.notes == null })
    }
}
