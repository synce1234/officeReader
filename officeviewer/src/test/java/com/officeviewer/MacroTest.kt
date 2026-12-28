package com.officeviewer

import com.officeviewer.internal.OpcPackage
import com.officeviewer.internal.edit.OpcPatcher
import com.officeviewer.internal.ole.CompoundFile
import com.officeviewer.internal.ole.CompoundFileWriter
import com.officeviewer.internal.ole.CompoundFileWriter.Node
import com.officeviewer.internal.ole.CompoundFileWriter.Storage
import com.officeviewer.internal.ole.CompoundFileWriter.Stream
import com.officeviewer.internal.ole.LE
import com.officeviewer.internal.vba.VbaProject
import com.officeviewer.model.OfficeDocument
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.Workbook
import com.officeviewer.model.WordDocument
import com.officeviewer.model.WordParagraph
import com.officeviewer.ui.OfficeEditState
import com.officeviewer.ui.SaveResult
import kotlinx.coroutines.runBlocking
import org.junit.Assert.assertArrayEquals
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
import java.util.zip.DeflaterOutputStream

/** Macros in DOC, XLS and PPT files when these are converted, and in DOCM, XLSM and PPTM files when saved. */
class MacroTest {
    private val out = File("build/macros").apply { mkdirs() }

    // ------------------------------------------------------------------ files with macros

    private val source = "Attribute VB_Name = \"Module1\"\r\nFunction Twice(n)\r\n    ' Gấp đôi\r\n    Twice = n * 2\r\nEnd Function\r\n" +
        (1..300).joinToString("") { "' line $it\r\n" }
    private val sourceBytes = source.toByteArray()
    private val classId = ByteArray(16) { (it + 1).toByte() }

    /** A project as Office keeps it, with a form, whose storage has a class of its own. */
    private val project: List<Node> = listOf(
        Storage(
            "VBA",
            listOf(
                Stream("dir", compress(ByteArray(40) { it.toByte() })),
                Stream("_VBA_PROJECT", byteArrayOf(0xCC.toByte(), 0x61, 0xFF.toByte(), 0xFF.toByte(), 0, 0, 0)),
                Stream("Module1", ByteArray(11) + compress(sourceBytes)),
                Stream("__SRP_0", ByteArray(5000) { (it * 7).toByte() }),
                Stream("Trống", ByteArray(0)),
            ),
        ),
        Storage("Form1", listOf(Stream("f", ByteArray(70) { 3 }), Stream("\u0001CompObj", ByteArray(9) { 4 })), classId),
        Stream("PROJECT", "ID=\"{0}\"\r\nDocument=ThisWorkbook/&H00000000\r\nModule=Module1\r\n".toByteArray()),
        Stream("PROJECTwm", ByteArray(30) { 5 }),
    )

    /** MS-OVBA 2.4.1 with every byte written as it is. */
    private fun compress(data: ByteArray): ByteArray {
        val all = ByteArrayOutputStream().apply { write(1) }
        for (chunk in data.toList().chunked(3000)) {
            val body = ByteArrayOutputStream()
            for (eight in chunk.chunked(8)) {
                body.write(0)
                body.write(eight.toByteArray())
            }
            val header = 0xB000 or (body.size() + 2 - 3)
            all.write(header and 0xFF)
            all.write(header shr 8)
            all.write(body.toByteArray())
        }
        return all.toByteArray()
    }

    private fun decompress(data: ByteArray, start: Int): ByteArray {
        val all = ByteArrayOutputStream()
        assertEquals(1, data[start].toInt())
        var p = start + 1
        while (p < data.size) {
            val end = p + (LE.u16(data, p) and 0xFFF) + 3
            p += 2
            while (p < end) {
                assertEquals("only literals", 0, data[p].toInt())
                val n = minOf(8, end - p - 1)
                all.write(data, p + 1, n)
                p += 1 + n
            }
        }
        return all.toByteArray()
    }

    private fun resource(name: String): File = File(javaClass.classLoader!!.getResource(name)!!.toURI())

    private fun nodes(name: String) = CompoundFile(resource(name).readBytes()).root!!.nodes()

    private fun file(name: String, nodes: List<Node>) = File(out, name).also { CompoundFileWriter.write(it, nodes) }

    private fun List<Node>.replaced(name: String, change: (ByteArray) -> ByteArray) =
        map { if (it is Stream && it.name == name) Stream(name, change(it.open().readBytes())) else it }

    private fun doc(name: String = "macros.doc", extra: List<Node> = emptyList(), project: List<Node> = this.project) =
        file(name, nodes("mau_word97.doc").filter { n -> extra.none { it.name == n.name } } + Storage("Macros", project) + extra)

    private fun bytes(size: Int, fill: ByteBuffer.() -> Unit): ByteArray = ByteBuffer.allocate(size).order(ByteOrder.LITTLE_ENDIAN).apply(fill).array()

    private fun biff(type: Int, body: ByteArray) = bytes(4 + body.size) { putShort(type.toShort()).putShort(body.size.toShort()).put(body) }

    private fun codeName(s: String) = biff(0x01BA, bytes(3 + s.length * 2) { putShort(s.length.toShort()).put(1); s.forEach { putChar(it) } })

    /** The workbook with code names, a name for the function "Twice", and a cell that uses it. */
    private fun xls() = file(
        "macros.xls",
        nodes("mau_excel97.xls").replaced("Workbook") { old ->
            val made = ByteArrayOutputStream()
            val moved = HashMap<Int, Int>()
            val bounds = ArrayList<Int>()
            var p = 0
            var depth = 0
            var part = 0
            var names = 0
            while (p + 4 <= old.size) {
                val type = LE.u16(old, p)
                val next = p + 4 + LE.u16(old, p + 2)
                if (type == 0x0809 && depth++ == 0) moved[p] = made.size()
                if (type == 0x0085) bounds.add(made.size() + 4)
                if (type == 0x0018) names++
                if (type == 0x000A && --depth == 0) {
                    if (part == 0) {
                        val name = "Twice"
                        made.write(biff(0x0018, bytes(15 + name.length) { putShort(0x0E).put(0).put(name.length.toByte()); position(15); put(name.toByteArray()) }))
                    } else if (part == 1) {
                        // =Twice(21), last 42, in A61.
                        val tokens = bytes(12) { put(0x23).putInt(names + 1).put(0x1E).putShort(21).put(0x42).put(2).putShort(255) }
                        made.write(biff(0x0006, bytes(22 + tokens.size) { putShort(60).putShort(0).putShort(15).putDouble(42.0).putShort(0).putInt(0).putShort(tokens.size.toShort()).put(tokens) }))
                    }
                    made.write(codeName(if (part == 0) "ThisWorkbook" else "Trang$part"))
                    part++
                }
                made.write(old, p, next - p)
                p = next
            }
            made.toByteArray().also { b -> for (at in bounds) ByteBuffer.wrap(b).order(ByteOrder.LITTLE_ENDIAN).putInt(at, moved.getValue(LE.i32(b, at))) }
        } + Storage("_VBA_PROJECT_CUR", project),
    )

    private fun record(type: Int, body: ByteArray, versionAndInstance: Int = 0) =
        bytes(8 + body.size) { putShort(versionAndInstance.toShort()).putShort(type.toShort()).putInt(body.size).put(body) }

    /** The presentation saved once more, with a project in a new object of its own. */
    private fun ppt(compressed: Boolean, name: String): File {
        val old = nodes("mau_powerpoint97.ppt")
        val current = (old.first { it.name == "Current User" } as Stream).open().readBytes()
        val edit = LE.i32(current, 16)
        return file(
            name,
            old.replaced("PowerPoint Document") { d ->
                val docRef = LE.i32(d, edit + 8 + 16)
                val dir = LE.i32(d, edit + 8 + 12)
                var at = -1
                var p = dir + 8
                while (p < dir + 8 + LE.i32(d, dir + 4)) {
                    val h = LE.i32(d, p)
                    val first = h and 0xFFFFF
                    val count = h ushr 20
                    if (docRef in first until first + count) at = LE.i32(d, p + 4 + 4 * (docRef - first))
                    p += 4 + 4 * count
                }
                val id = LE.i32(d, edit + 8 + 20) + 1
                val info = record(0x03FF, record(0x0400, bytes(12) { putInt(id).putInt(1).putInt(2) }, 2), 0x1F)
                // In place of what the list of information says now: that there are no macros.
                val body = ByteArrayOutputStream()
                var q = at + 8
                while (q < at + 8 + LE.i32(d, at + 4)) {
                    val end = q + 8 + LE.i32(d, q + 4)
                    if (LE.u16(d, q + 2) == 0x07D0) {
                        val list = ByteArrayOutputStream()
                        var r = q + 8
                        while (r < end) {
                            val n = 8 + LE.i32(d, r + 4)
                            if (LE.u16(d, r + 2) == 0x03FF) list.write(info) else list.write(d, r, n)
                            r += n
                        }
                        body.write(record(0x07D0, list.toByteArray(), 0x0F))
                    } else {
                        body.write(d, q, end - q)
                    }
                    q = end
                }
                val file = ByteArrayOutputStream().also { CompoundFileWriter.write(it, project) }.toByteArray()
                val packed = if (!compressed) file else bytes(4) { putInt(file.size) } + ByteArrayOutputStream().also { o -> DeflaterOutputStream(o).use { it.write(file) } }.toByteArray()
                val document = record(0x03E8, body.toByteArray(), 0x0F)
                val project = record(0x1011, packed, if (compressed) 0x10 else 0)
                val directory = record(0x1772, bytes(16) { putInt(docRef or (1 shl 20)).putInt(d.size).putInt(id or (1 shl 20)).putInt(d.size + document.size) })
                val last = d.copyOfRange(edit, edit + 8 + LE.i32(d, edit + 4))
                ByteBuffer.wrap(last).order(ByteOrder.LITTLE_ENDIAN).putInt(16, edit).putInt(20, d.size + document.size + project.size).putInt(28, id)
                current.also { ByteBuffer.wrap(it).order(ByteOrder.LITTLE_ENDIAN).putInt(16, d.size + document.size + project.size + directory.size) }
                d + document + project + directory + last
            }.map { if (it.name == "Current User") Stream(it.name, current) else it },
        )
    }

    // ------------------------------------------------------------------ checks

    /** Every stream by its path, and every storage with its class. */
    private fun contents(nodes: List<Node>, path: String = ""): Map<String, List<Byte>> = nodes.flatMap { n ->
        when (n) {
            is Stream -> listOf(path + n.name to n.open().readBytes().toList())
            is Storage -> listOf("$path${n.name}/" to (n.classId ?: ByteArray(16)).toList()) + contents(n.children, "$path${n.name}/").toList()
        }
    }.toMap()

    private fun checkMacros(file: File, main: String, type: String) = OpcPackage(file).use { pkg ->
        val part = main.substringBeforeLast('/') + "/vbaProject.bin"
        assertEquals(part, pkg.rels(main).values.single { it.type == VbaProject.RELATION }.target)
        val root = CompoundFile(pkg.bytes(part)!!).root!!
        assertEquals(contents(project), contents(root.nodes()))
        assertArrayEquals(sourceBytes, decompress(root.storage("VBA")!!.stream("Module1")!!, 11))
        val types = pkg.bytes(OpcPatcher.CONTENT_TYPES)!!.decodeToString()
        assertTrue(types, "\"$type.main+xml\"" in types && VbaProject.CONTENT_TYPE in types)
        assertEquals("$type.12", pkg.macroMimeType())
    }

    private fun checkNoMacros(file: File) = OpcPackage(file).use { pkg ->
        assertTrue(pkg.partNames().none { "vba" in it.lowercase() })
        val types = pkg.bytes(OpcPatcher.CONTENT_TYPES)!!.decodeToString()
        assertFalse(types, "macro" in types || "vba" in types)
        assertNull(pkg.macroMimeType())
    }

    private class Kind(val format: OfficeFormat, val main: String, val type: String)

    private val word = Kind(OfficeFormat.DOCX, "word/document.xml", "application/vnd.ms-word.document.macroEnabled")
    private val excel = Kind(OfficeFormat.XLSX, "xl/workbook.xml", "application/vnd.ms-excel.sheet.macroEnabled")
    private val powerPoint = Kind(OfficeFormat.PPTX, "ppt/presentation.xml", "application/vnd.ms-powerpoint.presentation.macroEnabled")

    private fun both(source: File, kind: Kind): File {
        val before = source.readBytes()
        assertFalse(OfficeWriter.macros(source)!!.signed)
        val plain = File(out, source.name + "x")
        assertEquals(kind.format, OfficeWriter.convert(source, plain))
        checkNoMacros(plain)
        val with = File(out, source.name + "m")
        assertEquals(kind.format, OfficeWriter.convert(source, with, keepMacros = true))
        checkMacros(with, kind.main, kind.type)
        assertArrayEquals("the original is left alone", before, source.readBytes())
        return with
    }

    // ------------------------------------------------------------------ tests

    @Test
    fun macrosOfDoc() {
        both(doc(), word)
    }

    @Test
    fun macrosOfPpt() {
        both(ppt(compressed = true, "macros.ppt"), powerPoint)
        both(ppt(compressed = false, "macros-raw.ppt"), powerPoint)
    }

    @Test
    fun macrosOfXlsFindTheirSheets() {
        val with = both(xls(), excel)
        OpcPackage(with).use { pkg ->
            assertTrue("<workbookPr codeName=\"ThisWorkbook\"/>" in pkg.bytes("xl/workbook.xml")!!.decodeToString())
            val sheets = pkg.partNames().count { it.startsWith("xl/worksheets/sheet") }
            assertTrue(sheets > 1)
            for (i in 1..sheets) assertTrue("<sheetPr codeName=\"Trang$i\"/><sheetViews>" in pkg.bytes("xl/worksheets/sheet$i.xml")!!.decodeToString())
            assertTrue("<f>Twice(21)</f><v>42</v>" in pkg.bytes("xl/worksheets/sheet1.xml")!!.decodeToString())
        }
        // Without the macros nothing refers to them.
        OpcPackage(File(out, "macros.xlsx")).use { pkg ->
            for (part in pkg.partNames().filter { it.endsWith(".xml") }) {
                val text = pkg.bytes(part)!!.decodeToString()
                assertFalse(part, "codeName" in text || "Twice" in text)
            }
            assertTrue("<v>42</v>" in pkg.bytes("xl/worksheets/sheet1.xml")!!.decodeToString())
        }
    }

    /** The section of a summary that holds a signature of [size] bytes. */
    private fun summary(size: Int) = Stream(
        "\u0005DocumentSummaryInformation",
        bytes(48 + 24 + size) {
            putShort(0xFFFE.toShort())
            putInt(24, 1).putInt(44, 48)
            putInt(48, 24 + size).putInt(52, 1).putInt(56, 0x18).putInt(60, 16).putInt(64, 0x41).putInt(68, size)
        },
    )

    @Test
    fun signatureIsLeftBehind() {
        assertTrue(OfficeWriter.macros(doc("signed.doc", listOf(summary(64))))!!.signed)
        assertFalse(OfficeWriter.macros(doc("unsigned.doc", listOf(summary(0))))!!.signed)
        val with = File(out, "signed.docm")
        OfficeWriter.convert(File(out, "signed.doc"), with, keepMacros = true)
        checkMacros(with, word.main, word.type)
        OpcPackage(with).use { pkg -> assertTrue(pkg.partNames().none { "signature" in it.lowercase() }) }
    }

    @Test
    fun filesWithoutMacros() {
        val without = listOf(
            resource("mau_word97.doc"),
            resource("mau_excel97.xls"),
            resource("mau_powerpoint97.ppt"),
            doc("empty.doc", project = emptyList()),
            doc("no-dir.doc", project = project.drop(1) + Storage("VBA", listOf(Stream("_VBA_PROJECT", ByteArray(7))))),
        )
        for (f in without) {
            assertNull(f.name, OfficeWriter.macros(f))
            val target = File(out, f.name + ".out")
            OfficeWriter.convert(f, target, keepMacros = true)
            checkNoMacros(target)
        }
        assertNull(OfficeWriter.macros(File(out, "empty.doc.out")))
    }

    @Test
    fun copyInTheEditorIsNamedByTheChoice() {
        val source = xls()
        assertNotNull(OfficeReader.readEditable(source, workDir = out).macros)
        assertNull(OfficeReader.readEditable(resource("mau_excel97.xls"), workDir = out).macros)
        for ((keep, name) in listOf(false to "macros.xlsx", true to "macros.xlsm")) {
            val opened = OfficeReader.convertEditable(source, null, out, keepMacros = keep)
            assertEquals(name, opened.fileName)
            val mime = if (keep) excel.type + ".12" else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            assertEquals(mime, opened.session!!.suggestedMimeType)
            opened.session!!.close()
        }
        // Nothing to keep: a plain copy, whatever was asked for.
        val plain = OfficeReader.convertEditable(resource("mau_excel97.xls"), null, out, keepMacros = true)
        assertEquals("mau_excel97.xlsx", plain.fileName)
        plain.session!!.close()
    }

    private fun change(edit: OfficeEditState, document: OfficeDocument): Boolean = when (document) {
        is Workbook -> edit.setCell(0, 0, 0, "Đã sửa")
        is WordDocument -> edit.setParagraphText(document.blocks.filterIsInstance<WordParagraph>().first { it.source != null && it.inlines.isNotEmpty() }.source!!, "Đã sửa") != null
        else -> edit.duplicateSlide(0)
    }

    @Test
    fun editingKeepsTheMacros() = runBlocking {
        val files = listOf(both(doc(), word) to word, both(xls(), excel) to excel, both(ppt(true, "macros.ppt"), powerPoint) to powerPoint)
        for ((file, kind) in files) {
            val edit = OfficeEditState()
            val opened = OfficeReader.readEditable(file, workDir = out)
            edit.attach(opened.session, file, null, opened.fileName, true, out)
            assertEquals(file.name, edit.suggestedFileName)
            assertEquals(kind.type + ".12", edit.suggestedMimeType)
            assertTrue(change(edit, opened.document))
            val saved = File(out, "edited-" + file.name)
            assertEquals(SaveResult.Saved, edit.saveTo(saved))
            edit.detach()
            checkMacros(saved, kind.main, kind.type)
            OpcPackage(file).use { a -> OpcPackage(saved).use { b -> assertFalse(a.partNames().all { a.bytes(it).contentEquals(b.bytes(it)) }) } }
            if (kind === excel) {
                val sheet = (OfficeReader.read(saved) as Workbook).sheets[0]
                assertEquals("Đã sửa", sheet.cell(0, 0)?.text)
                OpcPackage(saved).use { assertTrue("<sheetPr codeName=\"Trang1\"/>" in it.bytes("xl/worksheets/sheet1.xml")!!.decodeToString()) }
            }
        }
    }
}
