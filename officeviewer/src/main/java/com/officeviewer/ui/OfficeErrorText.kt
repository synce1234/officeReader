package com.officeviewer.ui

import com.officeviewer.OfficeReadException
import com.officeviewer.OfficeReadException.Reason
import java.io.FileNotFoundException

/** Vietnamese text for an error from [com.officeviewer.OfficeReader], as shown by [OfficeViewer]. */
object OfficeErrorText {

    /** A short [title] and a sentence or two of [detail] saying what to do. */
    data class Text(val title: String, val detail: String)

    fun describe(error: Throwable): Text {
        val reason = when (error) {
            is OfficeReadException -> error.reason
            is FileNotFoundException, is SecurityException -> Reason.CANNOT_OPEN
            is OutOfMemoryError -> Reason.TOO_LARGE
            else -> return Text("Không mở được tệp", "Đã có lỗi khi đọc tệp này. Hãy thử mở lại.")
        }
        return when (reason) {
            Reason.PASSWORD_PROTECTED -> Text(
                "Tệp có mật khẩu",
                "Tệp này được bảo vệ bằng mật khẩu nên chưa mở được ở đây.",
            )
            Reason.WRONG_PASSWORD -> Text(
                "Sai mật khẩu",
                "Mật khẩu không đúng. Hãy kiểm tra chữ hoa, chữ thường rồi thử lại.",
            )
            Reason.ENCRYPTION_UNSUPPORTED -> Text(
                "Tệp có mật khẩu",
                "Tệp này được đặt mật khẩu theo kiểu cũ mà ứng dụng chưa mở được. Hãy mở trên máy tính, " +
                    "lưu lại bằng Office mới hơn, hoặc bỏ mật khẩu rồi gửi lại.",
            )
            Reason.DAMAGED -> Text(
                "Tệp bị hỏng",
                "Nội dung tệp bị hỏng hoặc chưa tải về hết. Hãy thử tải lại tệp.",
            )
            Reason.NOT_OFFICE -> Text(
                "Không phải tệp Office",
                notOfficeDetail((error as? OfficeReadException)?.actualFormat),
            )
            Reason.OLD_VERSION -> Text(
                "Phiên bản Office quá cũ",
                "Tệp được lưu bằng Office 95 hoặc cũ hơn. Hãy mở trên máy tính và lưu lại bằng Office mới hơn.",
            )
            Reason.TOO_LARGE -> Text(
                "Tệp quá lớn",
                "Tệp quá lớn để mở trên thiết bị này.",
            )
            Reason.EMPTY -> Text(
                "Tệp trống",
                "Tệp không có nội dung, hoặc chưa tải về hết.",
            )
            Reason.CANNOT_OPEN -> Text(
                "Không đọc được tệp",
                "Tệp đã bị xoá hoặc di chuyển, hoặc ứng dụng không có quyền đọc tệp.",
            )
        }
    }

    private fun notOfficeDetail(format: String?): String {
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
}
