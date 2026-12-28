package com.officeviewer

import com.officeviewer.OfficeReadException.Reason
import com.officeviewer.model.OfficeFormat
import com.officeviewer.ui.OfficeErrorText
import com.officeviewer.ui.OfficeStrings
import com.officeviewer.ui.VietnameseOfficeStrings
import com.officeviewer.ui.formatCommentDate
import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertNotEquals
import org.junit.Assert.assertNull
import org.junit.Assert.assertTrue
import org.junit.Test
import java.io.File
import java.lang.reflect.Method
import java.lang.reflect.Modifier
import java.util.Locale

class OfficeStringsTest {
    private val english = OfficeStrings()
    private val vietnamese = VietnameseOfficeStrings()

    /** Every text an app can override: the public, non-final methods. */
    private val texts: List<Method> = OfficeStrings::class.java.declaredMethods.filter {
        Modifier.isPublic(it.modifiers) && !Modifier.isStatic(it.modifiers) && !Modifier.isFinal(it.modifiers) && !it.isSynthetic
    }

    @Test
    fun everyTextIsInVietnamese() {
        assertTrue(texts.size > 40)
        val own = VietnameseOfficeStrings::class.java.declaredMethods.filter { !it.isSynthetic }
        val missing = texts.filter { t -> own.none { it.name == t.name && it.parameterTypes.contentEquals(t.parameterTypes) } }
        assertEquals(emptyList<String>(), missing.map { it.name })
        for (t in texts.filter { it.parameterCount == 0 }) {
            val en = t.invoke(english) as String
            val vi = t.invoke(vietnamese) as String
            assertTrue(t.name, en.isNotBlank() && vi.isNotBlank())
            assertNotEquals(t.name, en, vi)
            assertFalse("${t.name}: $en", hasVietnamese(en))
        }
    }

    @Test
    fun errorsInBothLanguages() {
        val formats = listOf(null, "PDF", "RTF", "ODT", "ODS", "ODP", "EPUB", "TXT", "HTML", "JSON", "ZIP", "PNG", "MP4")
        for (reason in Reason.entries + null) for (format in formats) {
            val en = english.error(reason, format)
            val vi = vietnamese.error(reason, format)
            assertFalse(en.toString(), hasVietnamese(en.title + en.detail))
            assertNotEquals(en.title, vi.title)
            assertNotEquals(en.detail, vi.detail)
        }
        val pdf = OfficeReadException("x", reason = Reason.NOT_OFFICE, actualFormat = "PDF")
        assertEquals(
            "This is a PDF file, not a Word, Excel or PowerPoint document. Open it with a suitable app.",
            OfficeErrorText.describe(pdf, english).detail,
        )
    }

    @Test
    fun textsWithValues() {
        assertEquals("Comment", english.comments(1, null))
        assertEquals("3 comments · B4", english.comments(3, "B4"))
        assertEquals("Bình luận", vietnamese.comments(1, null))
        assertEquals("Bình luận · B4 (3)", vietnamese.comments(3, "B4"))
        assertEquals("Edit a .docx copy", english.convertTitle(".docx"))
        for (f in listOf(OfficeFormat.DOC, OfficeFormat.XLS, OfficeFormat.PPT)) {
            assertFalse(hasVietnamese(english.convertLosses(f)))
            assertEquals(f != OfficeFormat.PPT, hasVietnamese(vietnamese.convertLosses(f)))
        }
        assertEquals("With macros (.docm)", english.convertWithMacros(".docm"))
        assertEquals("Không có macro (.docx)", vietnamese.convertWithoutMacros(".docx"))
        assertEquals("This chart can't be shown (radar)", english.chartUnsupported("radar"))
        assertEquals("Chưa hiển thị được biểu đồ", vietnamese.chartUnsupported(""))
    }

    @Test
    fun dates() {
        assertEquals("18 Dec 2026, 09:30", formatCommentDate("2026-12-18T09:30:00Z", english))
        assertEquals("5 Jan 2026", formatCommentDate("2026-01-05", english))
        assertEquals("05/01/2026", formatCommentDate("2026-01-05", vietnamese))
        assertNull(formatCommentDate("2026-13-05", english))
    }

    @Test
    fun languageIsPicked() {
        assertTrue(OfficeStrings.forLocale(Locale("vi", "VN")) is VietnameseOfficeStrings)
        for (l in listOf(Locale.US, Locale.FRANCE, Locale.JAPAN)) assertFalse(OfficeStrings.forLocale(l) is VietnameseOfficeStrings)
        val before = Locale.getDefault()
        try {
            Locale.setDefault(Locale("vi"))
            assertEquals("Không mở được tệp", OfficeErrorText.describe(IllegalStateException()).title)
            Locale.setDefault(Locale.GERMANY)
            assertEquals("Can't open the file", OfficeErrorText.describe(IllegalStateException()).title)
        } finally {
            Locale.setDefault(before)
        }
    }

    @Test
    fun appsCanChangeOneText() {
        val own = object : VietnameseOfficeStrings() {
            override val findHint get() = "Tìm hợp đồng"
        }
        assertEquals("Tìm hợp đồng", own.findHint)
        assertEquals("Đóng", own.close)
    }

    /** Words shown to the user belong in [OfficeStrings], not in the code that shows them. */
    @Test
    fun noWordsOutsideOfficeStrings() {
        val root = File("src/main/java")
        assertTrue(root.absolutePath, root.isDirectory)
        val found = root.walk().filter { it.extension == "kt" && it.name != "OfficeStrings.kt" }.flatMap { f ->
            // Comments may quote Vietnamese examples.
            f.readLines().filterNot { it.trim().startsWith("*") || it.trim().startsWith("/*") }.filter { line ->
                SHOWN.containsMatchIn(line) || QUOTED.findAll(line.substringBefore(" // ")).any { hasVietnamese(it.value) }
            }.map { "${f.name}: ${it.trim()}" }
        }.toList()
        assertEquals(emptyList<String>(), found)
    }

    @Test
    fun editingTextsWithValues() {
        assertEquals("1 change is left in a locked area or automatic field.", english.changesLeft(1))
        assertEquals("4 changes are left in locked areas or automatic fields.", english.changesLeft(4))
        assertEquals("Slide 2 moved to position 1.", english.slideMoved(2, 1))
        assertEquals("Đã chuyển slide 2 tới vị trí 1.", vietnamese.slideMoved(2, 1))
        assertEquals("Ô bảng (hàng 3, cột 1)", vietnamese.slideTableCell(3, 1))
    }

    /** Each text that takes values gets them all into its words, and has no Vietnamese in English. */
    @Test
    fun valuesAreShown() {
        for (t in texts.filter { m -> m.parameterCount > 0 && m.parameterTypes.all { it == Int::class.java || it == String::class.java } && m.name != "date" }) {
            val values = t.parameterTypes.mapIndexed { i, type -> if (type == Int::class.java) 71 + i else "v${71 + i}" }.toTypedArray<Any>()
            for (s in listOf(english, vietnamese)) {
                val text = t.invoke(s, *values) as String
                for (v in values) assertTrue("${t.name}: $text", "$v" in text)
                if (s === english) assertFalse(text, hasVietnamese(text))
            }
        }
    }

    private fun hasVietnamese(s: String) = s.any { it.lowercaseChar() in LETTERS }

    private companion object {
        /** Words, or words after a sign, written straight into what draws them. */
        val SHOWN = Regex("""(\bText|Chip|Action)\(\s*"[^"$]*\p{L}{2,}|notice = "|(title|label|placeholder) = "[^"$]*\p{L}{2,}""")
        val QUOTED = Regex("\"[^\"]*\"")
        const val LETTERS = "ăâđêôơưàáảãạằắẳẵặầấẩẫậèéẻẽẹềếểễệìíỉĩịòóỏõọồốổỗộờớởỡợùúủũụừứửữựỳýỷỹỵ"
    }
}
