package com.officeviewer.ui

import androidx.compose.runtime.Composable
import androidx.compose.runtime.ProvidableCompositionLocal
import androidx.compose.runtime.ReadOnlyComposable
import androidx.compose.runtime.staticCompositionLocalOf
import androidx.compose.ui.platform.LocalConfiguration
import com.officeviewer.OfficeReadException.Reason
import com.officeviewer.model.FormatAspect
import com.officeviewer.model.FormatDetail
import com.officeviewer.model.OfficeFormat
import com.officeviewer.model.TrendlineType
import com.officeviewer.model.TablePart
import java.util.Locale

/**
 * The words of the built-in interface, in English. [VietnameseOfficeStrings] has them in Vietnamese.
 *
 * The device's language picks one of the two. To change a sentence or add a language, extend either
 * class, override what differs, and provide it around the viewer with [LocalOfficeStrings]. A text
 * added in a later version of the library is in English until it is overridden.
 */
open class OfficeStrings {

    // ---- Common buttons
    open val cancel: String get() = "Cancel"
    open val close: String get() = "Close"
    open val save: String get() = "Save"
    open val edit: String get() = "Edit"
    open val delete: String get() = "Delete"

    // ---- Opening a file
    open val openingFile: String get() = "Opening file…"

    /** The name, without extension, suggested for a document made in the app. */
    open val newDocumentName: String get() = "New document"

    /** What to show for a file that cannot be read; [reason] is null for an unexpected error. */
    open fun error(reason: Reason?, actualFormat: String?): OfficeErrorText.Text = when (reason) {
        null -> OfficeErrorText.Text("Can't open the file", "Something went wrong while reading this file. Try opening it again.")
        Reason.PASSWORD_PROTECTED -> OfficeErrorText.Text(
            "Password-protected file",
            "This file is protected by a password, so it can't be opened here yet.",
        )
        Reason.WRONG_PASSWORD -> OfficeErrorText.Text(
            "Wrong password",
            "The password is not correct. Check upper and lower case, then try again.",
        )
        Reason.ENCRYPTION_UNSUPPORTED -> OfficeErrorText.Text(
            "Password-protected file",
            "This file is locked in a way that the app can't open. Open it on a computer and save it " +
                "again with a newer version of Office, or remove the password.",
        )
        Reason.DAMAGED -> OfficeErrorText.Text(
            "Damaged file",
            "The file is damaged or was not fully downloaded. Try downloading it again.",
        )
        Reason.NOT_OFFICE -> OfficeErrorText.Text("Not an Office file", notOffice(actualFormat))
        Reason.OLD_VERSION -> OfficeErrorText.Text(
            "Office version too old",
            "The file was saved by Office 95 or older. Open it on a computer and save it again with a newer version of Office.",
        )
        Reason.TOO_LARGE -> OfficeErrorText.Text("File too large", "The file is too large to open on this device.")
        Reason.EMPTY -> OfficeErrorText.Text("Empty file", "The file has no content, or was not fully downloaded.")
        Reason.CANNOT_OPEN -> OfficeErrorText.Text(
            "Can't read the file",
            "The file was deleted or moved, or the app is not allowed to read it.",
        )
    }

    private fun notOffice(format: String?): String {
        val what = when (format) {
            null -> return "This file is not a Word, Excel or PowerPoint document."
            "PDF" -> "a PDF file"
            "RTF" -> "an RTF document"
            "ODT" -> "an OpenDocument text document (ODT)"
            "ODS" -> "an OpenDocument spreadsheet (ODS)"
            "ODP" -> "an OpenDocument presentation (ODP)"
            "EPUB" -> "an EPUB e-book"
            "TXT" -> "a plain text file"
            "HTML" -> "an HTML web page"
            "XML", "JSON" -> "a data file ($format)"
            "ZIP", "GZIP", "RAR", "7Z" -> "a compressed file ($format)"
            "PNG", "JPEG", "GIF", "WebP", "HEIC", "BMP", "TIFF" -> "an image ($format)"
            else -> "another kind of file ($format)"
        }
        return "This is $what, not a Word, Excel or PowerPoint document. Open it with a suitable app."
    }

    // ---- Passwords
    open val passwordTitle: String get() = "Password-protected file"
    open val passwordHint: String get() = "Enter the password to open the file."
    open val password: String get() = "Password"
    open val passwordWrong: String get() = "Wrong password. Try again."
    open val passwordShow: String get() = "Show"
    open val passwordHide: String get() = "Hide"
    open val passwordOpen: String get() = "Open"
    open val passwordSetTitle: String get() = "Set a password"
    open val passwordChangeTitle: String get() = "Change the password"
    open val passwordNotice: String get() = "The password applies from the next save. If you forget it, the file can't be opened again."
    open val passwordNew: String get() = "New password"
    open val passwordRepeat: String get() = "Repeat the password"
    open val passwordsDiffer: String get() = "The two passwords are not the same."
    open val passwordRemove: String get() = "Remove the password"
    open val passwordSet: String get() = "Set"
    open val passwordChange: String get() = "Change"

    // ---- Converting an old file; [to] and [from] are extensions such as ".docx"
    open fun convertTitle(to: String): String = "Edit a $to copy"
    open fun convertMessage(from: String, to: String): String =
        "This older $from file will be saved as a $to copy for editing. The original file is kept as it is."

    /** What a copy of a [from] file leaves out, macros aside; empty for nothing worth telling. */
    open fun convertLosses(from: OfficeFormat): String = when (from) {
        OfficeFormat.XLS -> "Drawings and pictures on sheets other than charts and SmartArt are not carried over to the copy."
        OfficeFormat.DOC -> "Text boxes and drawn shapes that float over the text are not carried over to the copy."
        else -> ""
    }
    open val convertHasMacros: String get() = "This file has macros. How should the copy be saved?"
    open fun convertWithoutMacros(to: String): String = "Without macros ($to)"
    open fun convertWithMacros(to: String): String = "With macros ($to)"
    open val convertMacroWarning: String
        get() = "Macros are only copied here, never run. Other apps may run them, so keep them only if you trust this file."
    open val convertDropsSignature: String get() = "The macros' digital signature will be removed. They have to be signed again."
    open val convertKeepsPassword: String get() = "The copy keeps the original file's password."
    open fun convertFailed(detail: String): String = "Can't convert the file: $detail"
    open val converting: String get() = "Converting…"
    open val convert: String get() = "Create copy"

    // ---- Finding and copying text
    open val findHint: String get() = "Find in document"
    open val findNothing: String get() = "Not found"
    open val copied: String get() = "Copied"

    // ---- Comments
    /** Title of the card with [count] comments; [cell] is the cell they are on, such as "B4", in a sheet. */
    open fun comments(count: Int, cell: String?): String {
        val what = if (count == 1) "Comment" else "$count comments"
        return if (cell == null) what else "$what · $cell"
    }

    /** Stands in for the name of a comment or change without an author. */
    open val anonymous: String get() = "Anonymous"
    open val commentResolved: String get() = "Resolved"
    open val commentResolve: String get() = "Resolve"
    open val commentReopen: String get() = "Reopen"
    open val commentHint: String get() = "Write a comment…"
    open val commentDelete: String get() = "Delete comment"

    /** The date of a comment or change; [month] is 1 to 12 and [time], such as "09:30", may be missing. */
    open fun date(year: Int, month: Int, day: Int, time: String?): String =
        "$day ${MONTHS[month - 1]} $year" + if (time == null) "" else ", $time"

    // ---- Slides
    open val notes: String get() = "Notes"
    open val notesEdit: String get() = "Edit notes"

    // ---- Charts
    /** In place of a chart that is not drawn; [type] is its name in the file, such as "radar", or empty. */
    open fun chartUnsupported(type: String): String =
        if (type.isEmpty()) "This chart can't be shown" else "This chart can't be shown (${if (type == "regionMap") "map" else type})"

    /** Legend of a waterfall chart. */
    open val chartIncrease: String get() = "Increase"
    open val chartDecrease: String get() = "Decrease"
    open val chartTotal: String get() = "Total"

    /** Label of the slice that stands for all of the second plot, in pie-of-pie and bar-of-pie charts. */
    open val chartOther: String get() = "Other"

    /** Name of a trendline of [series] in the legend; [period] is how many points a moving average is of. */
    open fun trendlineName(type: TrendlineType, period: Int, series: String): String = when (type) {
        TrendlineType.LINEAR -> "Linear ($series)"
        TrendlineType.EXPONENTIAL -> "Expon. ($series)"
        TrendlineType.LOGARITHMIC -> "Log. ($series)"
        TrendlineType.POLYNOMIAL -> "Poly. ($series)"
        TrendlineType.POWER -> "Power ($series)"
        TrendlineType.MOVING_AVERAGE -> "$period per. Mov. Avg. ($series)"
    }

    // ---- Pictures and slides being edited
    open val imageUnreadable: String get() = "This picture can't be read."
    open val image: String get() = "Image"
    open val duplicate: String get() = "Duplicate"
    open fun slide(number: Int): String = "Slide $number"
    open val slideHint: String get() = "Tap a shape, then drag to move it or drag a round handle to resize it. Double-tap to edit text."
    open val slideEmptyBox: String get() = "Double-tap to add text"
    open val slideImageFailed: String get() = "The picture can't be added to this slide."
    open val slideImageAdded: String get() = "Picture added. Drag to move it, or drag a round handle to resize it."
    open fun slideMoved(from: Int, to: Int): String = "Slide $from moved to position $to."
    open fun slideDuplicated(number: Int): String = "Slide $number duplicated."
    open fun slideDeleted(number: Int): String = "Slide $number deleted. Tap ↶ to undo."
    open fun slideTableCell(row: Int, column: Int): String = "Table cell (row $row, column $column)"
    open val textEdit: String get() = "Edit text"
    open val textHint: String get() = "Type text…"
    open val speakerNotes: String get() = "Speaker notes"
    open val speakerNotesAdd: String get() = "Add speaker notes"
    open val speakerNotesHint: String get() = "Type speaker notes…"
    open val slideSmartArtLocked: String get() = "Text in SmartArt can't be edited yet."
    open val slideMasterLocked: String get() = "This shape belongs to the layout or slide master, so it can't be edited on the slide."
    open val slideShapeLocked: String get() = "This shape can't be edited."

    // ---- Formatting, rows and columns
    open val textColor: String get() = "Color"
    open val fillColor: String get() = "Fill"
    open val colorAutomatic: String get() = "Automatic"
    open val fillNone: String get() = "No fill"
    open val alignLeft: String get() = "Left"
    open val alignCenter: String get() = "Center"
    open val alignRight: String get() = "Right"
    open val alignTop: String get() = "Top"
    open val alignMiddle: String get() = "Middle"
    open val alignBottom: String get() = "Bottom"
    open val wrapText: String get() = "Wrap text"
    open val row: String get() = "Row"
    open val rowAbove: String get() = "Row above"
    open val rowBelow: String get() = "Row below"
    open val column: String get() = "Column"
    open val columnLeft: String get() = "Column left"
    open val columnRight: String get() = "Column right"
    open val commentAdd: String get() = "Add comment"
    open val commentEdit: String get() = "Edit comment"

    // ---- Sheets being edited
    open val cellHint: String get() = "Enter a value or =formula"
    open val insertImage: String get() = "Insert picture"
    open val mergeCells: String get() = "Merge cells"
    open val unmergeCells: String get() = "Unmerge cells"
    open val mergeHint: String get() = "Drag the round handle at the corner of the cell to choose the cells to merge."
    open val mergeKeepsFirst: String get() = "Only the first value is kept. Undo to get the others back."
    open val mergeInTable: String get() = "Cells inside a table can't be merged."
    /** Said when a cell filled by the array formula in [cell] is edited. */
    open fun filledByArray(cell: String): String = "This cell is filled by the array formula in $cell. Edit that formula instead."
    open val arrayFormulaOnly: String get() = "This array formula fills several cells: change the formula, or clear the cell to remove it."
    open val arrayKeptWhole: String get() = "The cells filled by an array formula can't be split up or merged."
    open val rowKeptByTable: String get() = "A table needs its header row and at least one more row, so this row can't be deleted."
    open val columnKeptByTable: String get() = "This is the table's only column, so it can't be deleted."
    open val sheetFull: String get() = "The last column of the sheet is in use, so no column can be inserted."

    // ---- Word documents being edited
    open val pagesMode: String get() = "Pages"
    open val draftMode: String get() = "Draft"
    open val paragraphHint: String get() = "Tap a paragraph to edit it."
    open val paragraphEdit: String get() = "Edit paragraph"
    open val paragraphDelete: String get() = "Delete paragraph"
    open val paragraphLocked: String get() = "This part can't be edited yet (header, footer, note, contents table or locked area)."
    open val paragraphDeleteFailed: String get() = "This paragraph can't be deleted."
    open val paragraphJoinFailed: String get() = "Can't join with what comes before (a table, contents table, section break or the start of the document)."
    open val objectsKept: String get() = "Pictures, notes and automatic fields (▣) are kept when text is edited."
    open val selectTextFirst: String get() = "Select the text to format first."
    open val paragraphImageFailed: String get() = "The picture can't be added to this paragraph."
    open val textBoxNoComments: String get() = "Word has no comments on text in text boxes."
    open val commentEmpty: String get() = "The comment is empty."
    open val bulletList: String get() = "List"
    open val numberedList: String get() = "Numbering"
    open val listOutdent: String get() = "Outdent"
    open val listIndent: String get() = "Indent"
    open val headingNone: String get() = "Normal"
    open fun heading(level: Int): String = "Heading $level"
    open val table: String get() = "Table"
    open val tableDelete: String get() = "Delete table"
    open val tableLocked: String get() = "The table can't be changed here (a locked area or automatic field)."
    open val chartInPages: String get() = "[Chart – see Pages]"
    open val diagramInPages: String get() = "[Diagram – see Pages]"
    open val drawingInPages: String get() = "[Drawing – see Pages]"
    open val pageNumberField: String get() = "[Page]"
    open val pageCountField: String get() = "[Pages]"

    // ---- Tracked changes
    open val trackChanges: String get() = "Track changes"
    open val trackingOn: String get() = "Changes to text and formatting are tracked from here on."
    open val trackingOff: String get() = "Changes are no longer tracked."
    open fun changePosition(number: Int, count: Int): String = "Change $number/$count"
    open val changePrevious: String get() = "Previous"
    open val changeNext: String get() = "Next"
    open fun changeAdded(text: String): String = "Added: $text"
    open fun changeDeleted(text: String): String = "Deleted: $text"
    /** What of a table was added or deleted. */
    open fun changeTablePart(part: TablePart, count: Int): String {
        fun counted(one: String) = if (count == 1) "1 $one" else "$count ${one}s"
        return when (part) {
            TablePart.TABLE -> "table"
            TablePart.ROWS -> counted("row")
            TablePart.COLUMNS -> counted("column")
            TablePart.CELLS -> counted("cell")
        }
    }
    open val changeParagraphMark: String get() = "paragraph mark (¶)"
    /** One thing a change did to how text looks, as part of a list: "bold", "size 14". */
    open fun formatDetail(detail: FormatDetail): String {
        fun toggled(name: String) = if (detail.on) name else "not $name"
        val number = formatNumber(detail.number)
        return when (detail.aspect) {
            FormatAspect.BOLD -> toggled("bold")
            FormatAspect.ITALIC -> toggled("italic")
            FormatAspect.UNDERLINE -> toggled("underlined")
            FormatAspect.STRIKE -> toggled("struck through")
            FormatAspect.ALL_CAPS -> toggled("all caps")
            FormatAspect.HIDDEN -> toggled("hidden")
            FormatAspect.SUPERSCRIPT -> toggled("superscript")
            FormatAspect.SUBSCRIPT -> toggled("subscript")
            FormatAspect.SIZE -> "size $number"
            FormatAspect.COLOR -> if (detail.on) "text color" else "automatic text color"
            FormatAspect.HIGHLIGHT -> if (detail.on) "highlight" else "no highlight"
            FormatAspect.FONT -> "font ${detail.name}"
            FormatAspect.HEADING -> if (detail.number == 0f) "normal text" else "heading $number"
            FormatAspect.STYLE -> "style ${detail.name}"
            FormatAspect.BULLETS -> if (detail.on) "bulleted list" else "not in a list"
            FormatAspect.NUMBERS -> if (detail.on) "numbered list" else "not in a list"
            FormatAspect.LIST_LEVEL -> "list level $number"
            FormatAspect.ALIGN_LEFT -> "aligned left"
            FormatAspect.ALIGN_CENTER -> "centered"
            FormatAspect.ALIGN_RIGHT -> "aligned right"
            FormatAspect.JUSTIFY -> "justified"
            FormatAspect.INDENT -> "indent"
            FormatAspect.SPACING -> "spacing"
            FormatAspect.TABLE -> "table formatting"
            FormatAspect.OTHER -> "other formatting"
        }
    }
    protected fun formatNumber(n: Float?): String = n?.toString()?.removeSuffix(".0").orEmpty()
    open val changeAccept: String get() = "Accept"
    open val changeReject: String get() = "Reject"
    open val changeAcceptAll: String get() = "Accept all"
    open val changeRejectAll: String get() = "Reject all"
    open val changeLocked: String get() = "This change can't be accepted or rejected (a locked area or automatic field)."
    open val changesDone: String get() = "No changes are left."
    open fun changesLeft(count: Int): String =
        if (count == 1) "1 change is left in a locked area or automatic field." else "$count changes are left in locked areas or automatic fields."

    companion object {
        private val MONTHS = listOf("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")
        private val ENGLISH = OfficeStrings()
        private val VIETNAMESE by lazy { VietnameseOfficeStrings() }

        /** The built-in words for [locale]: Vietnamese for Vietnamese, English for every other language. */
        fun forLocale(locale: Locale = Locale.getDefault()): OfficeStrings = if (locale.language == "vi") VIETNAMESE else ENGLISH
    }
}

/** The words of the built-in interface in Vietnamese. */
open class VietnameseOfficeStrings : OfficeStrings() {
    override val cancel get() = "Huỷ"
    override val close get() = "Đóng"
    override val save get() = "Lưu"
    override val edit get() = "Sửa"
    override val delete get() = "Xoá"

    override val openingFile get() = "Đang mở tệp…"
    override val newDocumentName get() = "Tài liệu mới"

    override fun error(reason: Reason?, actualFormat: String?): OfficeErrorText.Text = when (reason) {
        null -> OfficeErrorText.Text("Không mở được tệp", "Đã có lỗi khi đọc tệp này. Hãy thử mở lại.")
        Reason.PASSWORD_PROTECTED -> OfficeErrorText.Text(
            "Tệp có mật khẩu",
            "Tệp này được bảo vệ bằng mật khẩu nên chưa mở được ở đây.",
        )
        Reason.WRONG_PASSWORD -> OfficeErrorText.Text(
            "Sai mật khẩu",
            "Mật khẩu không đúng. Hãy kiểm tra chữ hoa, chữ thường rồi thử lại.",
        )
        Reason.ENCRYPTION_UNSUPPORTED -> OfficeErrorText.Text(
            "Tệp có mật khẩu",
            "Tệp này được đặt mật khẩu theo kiểu mà ứng dụng chưa mở được. Hãy mở trên máy tính, " +
                "lưu lại bằng Office mới hơn, hoặc bỏ mật khẩu rồi gửi lại.",
        )
        Reason.DAMAGED -> OfficeErrorText.Text(
            "Tệp bị hỏng",
            "Nội dung tệp bị hỏng hoặc chưa tải về hết. Hãy thử tải lại tệp.",
        )
        Reason.NOT_OFFICE -> OfficeErrorText.Text("Không phải tệp Office", notOffice(actualFormat))
        Reason.OLD_VERSION -> OfficeErrorText.Text(
            "Phiên bản Office quá cũ",
            "Tệp được lưu bằng Office 95 hoặc cũ hơn. Hãy mở trên máy tính và lưu lại bằng Office mới hơn.",
        )
        Reason.TOO_LARGE -> OfficeErrorText.Text("Tệp quá lớn", "Tệp quá lớn để mở trên thiết bị này.")
        Reason.EMPTY -> OfficeErrorText.Text("Tệp trống", "Tệp không có nội dung, hoặc chưa tải về hết.")
        Reason.CANNOT_OPEN -> OfficeErrorText.Text(
            "Không đọc được tệp",
            "Tệp đã bị xoá hoặc di chuyển, hoặc ứng dụng không có quyền đọc tệp.",
        )
    }

    private fun notOffice(format: String?): String {
        val what = when (format) {
            null -> return "Tệp này không phải tài liệu Word, Excel hay PowerPoint."
            "PDF" -> "tệp PDF"
            "RTF" -> "tài liệu RTF"
            "ODT" -> "tài liệu OpenDocument (ODT)"
            "ODS" -> "bảng tính OpenDocument (ODS)"
            "ODP" -> "bản trình chiếu OpenDocument (ODP)"
            "EPUB" -> "sách điện tử EPUB"
            "TXT" -> "tệp văn bản thường"
            "HTML" -> "trang web HTML"
            "XML", "JSON" -> "tệp dữ liệu $format"
            "ZIP", "GZIP", "RAR", "7Z" -> "tệp nén $format"
            "PNG", "JPEG", "GIF", "WebP", "HEIC", "BMP", "TIFF" -> "ảnh $format"
            else -> "tệp $format"
        }
        return "Đây là $what, không phải tài liệu Word, Excel hay PowerPoint. Hãy mở bằng ứng dụng phù hợp."
    }

    override val passwordTitle get() = "Tệp có mật khẩu"
    override val passwordHint get() = "Nhập mật khẩu để mở tệp."
    override val password get() = "Mật khẩu"
    override val passwordWrong get() = "Sai mật khẩu. Hãy thử lại."
    override val passwordShow get() = "Hiện"
    override val passwordHide get() = "Ẩn"
    override val passwordOpen get() = "Mở"
    override val passwordSetTitle get() = "Đặt mật khẩu"
    override val passwordChangeTitle get() = "Đổi mật khẩu"
    override val passwordNotice get() = "Mật khẩu có hiệu lực từ lần lưu tới. Nếu quên mật khẩu thì không có cách nào mở lại tệp."
    override val passwordNew get() = "Mật khẩu mới"
    override val passwordRepeat get() = "Nhập lại mật khẩu"
    override val passwordsDiffer get() = "Hai mật khẩu không giống nhau."
    override val passwordRemove get() = "Gỡ mật khẩu"
    override val passwordSet get() = "Đặt"
    override val passwordChange get() = "Đổi"

    override fun convertTitle(to: String) = "Chỉnh sửa bản sao $to"
    override fun convertMessage(from: String, to: String) =
        "Tệp định dạng cũ $from sẽ được lưu thành bản sao $to để chỉnh sửa. Tệp gốc được giữ nguyên."

    override fun convertLosses(from: OfficeFormat) = when (from) {
        OfficeFormat.XLS -> "Hình vẽ và ảnh trên trang tính (trừ biểu đồ, SmartArt) không được chuyển sang bản sao."
        OfficeFormat.DOC -> "Hộp chữ và hình vẽ nằm nổi trên chữ không được chuyển sang bản sao."
        else -> ""
    }
    override val convertHasMacros get() = "Tệp này có macro. Bạn muốn lưu bản sao thế nào?"
    override fun convertWithoutMacros(to: String) = "Không có macro ($to)"
    override fun convertWithMacros(to: String) = "Giữ macro ($to)"
    override val convertMacroWarning
        get() = "Ở đây macro chỉ được chép, không bao giờ chạy. Ứng dụng khác có thể chạy chúng, nên chỉ giữ nếu bạn tin tệp này."
    override val convertDropsSignature get() = "Chữ ký số của macro sẽ bị bỏ. Muốn có lại thì phải ký lại."
    override val convertKeepsPassword get() = "Bản sao giữ mật khẩu của tệp gốc."
    override fun convertFailed(detail: String) = "Không chuyển đổi được: $detail"
    override val converting get() = "Đang chuyển đổi…"
    override val convert get() = "Tạo bản sao"

    override val findHint get() = "Tìm trong tài liệu"
    override val findNothing get() = "Không thấy"
    override val copied get() = "Đã chép"

    override fun comments(count: Int, cell: String?) =
        "Bình luận" + (if (cell == null) "" else " · $cell") + if (count == 1) "" else " ($count)"

    override val anonymous get() = "Ẩn danh"
    override val commentResolved get() = "Đã giải quyết"
    override val commentResolve get() = "Giải quyết"
    override val commentReopen get() = "Mở lại"
    override val commentHint get() = "Nhập bình luận…"
    override val commentDelete get() = "Xoá bình luận"

    override fun date(year: Int, month: Int, day: Int, time: String?): String {
        fun two(n: Int) = n.toString().padStart(2, '0')
        return "${two(day)}/${two(month)}/$year" + if (time == null) "" else " $time"
    }

    override val notes get() = "Ghi chú"
    override val notesEdit get() = "Sửa ghi chú"

    override fun chartUnsupported(type: String) = "Chưa hiển thị được biểu đồ ${if (type == "regionMap") "bản đồ" else type}".trim()
    override val chartIncrease get() = "Tăng"
    override val chartDecrease get() = "Giảm"
    override val chartTotal get() = "Tổng"
    override val chartOther get() = "Khác"
    override fun trendlineName(type: TrendlineType, period: Int, series: String) = when (type) {
        TrendlineType.LINEAR -> "Tuyến tính ($series)"
        TrendlineType.EXPONENTIAL -> "Hàm mũ ($series)"
        TrendlineType.LOGARITHMIC -> "Logarit ($series)"
        TrendlineType.POLYNOMIAL -> "Đa thức ($series)"
        TrendlineType.POWER -> "Lũy thừa ($series)"
        TrendlineType.MOVING_AVERAGE -> "Trung bình trượt $period kỳ ($series)"
    }

    override val imageUnreadable get() = "Không đọc được ảnh này."
    override val image get() = "Ảnh"
    override val duplicate get() = "Nhân bản"
    override fun slide(number: Int) = "Slide $number"
    override val slideHint get() = "Chạm để chọn hình rồi kéo để di chuyển, kéo chấm tròn để đổi cỡ; chạm đúp để sửa chữ."
    override val slideEmptyBox get() = "Chạm đúp để nhập chữ"
    override val slideImageFailed get() = "Không chèn được ảnh vào slide này."
    override val slideImageAdded get() = "Đã chèn ảnh. Kéo để di chuyển, kéo chấm tròn để đổi cỡ."
    override fun slideMoved(from: Int, to: Int) = "Đã chuyển slide $from tới vị trí $to."
    override fun slideDuplicated(number: Int) = "Đã nhân bản slide $number."
    override fun slideDeleted(number: Int) = "Đã xoá slide $number. Bấm ↶ để hoàn tác."
    override fun slideTableCell(row: Int, column: Int) = "Ô bảng (hàng $row, cột $column)"
    override val textEdit get() = "Sửa chữ"
    override val textHint get() = "Nhập chữ…"
    override val speakerNotes get() = "Ghi chú thuyết trình"
    override val speakerNotesAdd get() = "Thêm ghi chú thuyết trình"
    override val speakerNotesHint get() = "Nhập ghi chú thuyết trình…"
    override val slideSmartArtLocked get() = "Chữ trong SmartArt chưa sửa được."
    override val slideMasterLocked get() = "Hình này thuộc bố cục / slide master nên không sửa được trên slide."
    override val slideShapeLocked get() = "Hình này không sửa được."

    override val textColor get() = "Màu"
    override val fillColor get() = "Nền"
    override val colorAutomatic get() = "Tự động"
    override val fillNone get() = "Không nền"
    override val alignLeft get() = "Trái"
    override val alignCenter get() = "Giữa"
    override val alignRight get() = "Phải"
    override val alignTop get() = "Trên"
    override val alignMiddle get() = "Giữa↕"
    override val alignBottom get() = "Dưới"
    override val wrapText get() = "Bọc chữ"
    override val row get() = "Hàng"
    override val rowAbove get() = "Hàng trên"
    override val rowBelow get() = "Hàng dưới"
    override val column get() = "Cột"
    override val columnLeft get() = "Cột trái"
    override val columnRight get() = "Cột phải"
    override val commentAdd get() = "Thêm bình luận"
    override val commentEdit get() = "Sửa bình luận"

    override val cellHint get() = "Nhập giá trị hoặc =công thức"
    override val insertImage get() = "Chèn ảnh"
    override val mergeCells get() = "Gộp ô"
    override val unmergeCells get() = "Tách ô"
    override val mergeHint get() = "Kéo chấm tròn ở góc ô để chọn vùng cần gộp."
    override val mergeKeepsFirst get() = "Chỉ giữ lại giá trị đầu tiên của vùng; hoàn tác để lấy lại các giá trị khác."
    override val mergeInTable get() = "Không gộp được ô nằm trong bảng (Table)."
    override fun filledByArray(cell: String) = "Ô này do công thức mảng ở ô $cell điền vào. Hãy sửa công thức ở ô đó."
    override val arrayFormulaOnly get() = "Công thức mảng này điền nhiều ô: chỉ có thể sửa công thức, hoặc xoá trống ô này để bỏ cả vùng."
    override val arrayKeptWhole get() = "Không thể chia cắt hay gộp các ô do một công thức mảng điền vào."
    override val rowKeptByTable get() = "Bảng (Table) cần hàng tiêu đề và ít nhất một hàng nữa, nên không xoá được hàng này."
    override val columnKeptByTable get() = "Đây là cột duy nhất của bảng (Table) nên không xoá được."
    override val sheetFull get() = "Cột cuối cùng của trang tính đang có dữ liệu nên không chèn thêm cột được."

    override val pagesMode get() = "Trang in"
    override val draftMode get() = "Soạn thảo"
    override val paragraphHint get() = "Chạm vào đoạn văn để sửa."
    override val paragraphEdit get() = "Sửa đoạn"
    override val paragraphDelete get() = "Xoá đoạn"
    override val paragraphLocked get() = "Phần này chưa sửa được (đầu/chân trang, chú thích, mục lục hoặc vùng bị khoá)."
    override val paragraphDeleteFailed get() = "Không xoá được đoạn này."
    override val paragraphJoinFailed get() = "Không gộp được với phần phía trước (bảng, mục lục, ngắt section hoặc đầu tài liệu)."
    override val objectsKept get() = "Ảnh, chú thích và trường tự động (▣) được giữ lại, không xoá khi sửa chữ."
    override val selectTextFirst get() = "Bôi đen chữ cần định dạng trước."
    override val paragraphImageFailed get() = "Không chèn được ảnh vào đoạn này."
    override val textBoxNoComments get() = "Word không có bình luận cho chữ trong hộp chữ."
    override val commentEmpty get() = "Bình luận chưa có nội dung."
    override val bulletList get() = "Danh sách"
    override val numberedList get() = "Đánh số"
    override val listOutdent get() = "Lùi ra"
    override val listIndent get() = "Thụt vào"
    override val headingNone get() = "Thường"
    override fun heading(level: Int) = "Tiêu đề $level"
    override val table get() = "Bảng"
    override val tableDelete get() = "Xoá bảng"
    override val tableLocked get() = "Không sửa được bảng ở đây (có vùng bị khoá hoặc trường tự động)."
    override val chartInPages get() = "[Biểu đồ – xem ở Trang in]"
    override val diagramInPages get() = "[Sơ đồ – xem ở Trang in]"
    override val drawingInPages get() = "[Hình vẽ – xem ở Trang in]"
    override val pageNumberField get() = "[Trang]"
    override val pageCountField get() = "[Số trang]"

    override val trackChanges get() = "Ghi thay đổi"
    override val trackingOn get() = "Từ đây, sửa chữ và định dạng được ghi thành thay đổi."
    override val trackingOff get() = "Đã tắt ghi thay đổi."
    override fun changePosition(number: Int, count: Int) = "Thay đổi $number/$count"
    override val changePrevious get() = "Trước"
    override val changeNext get() = "Sau"
    override fun changeAdded(text: String) = "Đã thêm: $text"
    override fun changeDeleted(text: String) = "Đã xoá: $text"
    override fun changeTablePart(part: TablePart, count: Int) = when (part) {
        TablePart.TABLE -> "bảng"
        TablePart.ROWS -> "$count hàng"
        TablePart.COLUMNS -> "$count cột"
        TablePart.CELLS -> "$count ô"
    }
    override val changeParagraphMark get() = "dấu xuống đoạn (¶)"
    override fun formatDetail(detail: FormatDetail): String {
        fun toggled(name: String) = if (detail.on) name else "bỏ $name"
        val number = formatNumber(detail.number).replace('.', ',')
        return when (detail.aspect) {
            FormatAspect.BOLD -> toggled("đậm")
            FormatAspect.ITALIC -> toggled("nghiêng")
            FormatAspect.UNDERLINE -> toggled("gạch chân")
            FormatAspect.STRIKE -> toggled("gạch ngang")
            FormatAspect.ALL_CAPS -> toggled("in hoa")
            FormatAspect.HIDDEN -> toggled("ẩn chữ")
            FormatAspect.SUPERSCRIPT -> toggled("chỉ số trên")
            FormatAspect.SUBSCRIPT -> toggled("chỉ số dưới")
            FormatAspect.SIZE -> "cỡ $number"
            FormatAspect.COLOR -> if (detail.on) "màu chữ" else "màu chữ tự động"
            FormatAspect.HIGHLIGHT -> toggled("tô nền")
            FormatAspect.FONT -> "phông ${detail.name}"
            FormatAspect.HEADING -> if (detail.number == 0f) "chữ thường" else "tiêu đề $number"
            FormatAspect.STYLE -> "kiểu ${detail.name}"
            FormatAspect.BULLETS -> if (detail.on) "danh sách dấu đầu dòng" else "ra khỏi danh sách"
            FormatAspect.NUMBERS -> if (detail.on) "danh sách đánh số" else "ra khỏi danh sách"
            FormatAspect.LIST_LEVEL -> "cấp danh sách $number"
            FormatAspect.ALIGN_LEFT -> "căn trái"
            FormatAspect.ALIGN_CENTER -> "căn giữa"
            FormatAspect.ALIGN_RIGHT -> "căn phải"
            FormatAspect.JUSTIFY -> "căn đều hai bên"
            FormatAspect.INDENT -> "thụt lề"
            FormatAspect.SPACING -> "giãn cách"
            FormatAspect.TABLE -> "định dạng bảng"
            FormatAspect.OTHER -> "định dạng khác"
        }
    }
    override val changeAccept get() = "Chấp nhận"
    override val changeReject get() = "Từ chối"
    override val changeAcceptAll get() = "Chấp nhận tất cả"
    override val changeRejectAll get() = "Từ chối tất cả"
    override val changeLocked get() = "Không xử lý được thay đổi này (vùng bị khoá hoặc trường tự động)."
    override val changesDone get() = "Đã xử lý hết các thay đổi."
    override fun changesLeft(count: Int) = "Còn $count thay đổi ở vùng bị khoá hoặc trường tự động."
}

/**
 * The words the viewers inside use. By default null: the built-in ones for the device's language,
 * or the app's own language where Android or the app sets one.
 */
val LocalOfficeStrings: ProvidableCompositionLocal<OfficeStrings?> = staticCompositionLocalOf { null }

/** The words to use here. */
@Composable
@ReadOnlyComposable
internal fun officeStrings(): OfficeStrings =
    LocalOfficeStrings.current ?: OfficeStrings.forLocale(LocalConfiguration.current.locales[0] ?: Locale.getDefault())
