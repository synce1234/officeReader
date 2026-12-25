package com.officeviewer.ui

import com.officeviewer.OfficeReadException
import com.officeviewer.OfficeReadException.Reason
import java.io.FileNotFoundException

/** Text for an error from [com.officeviewer.OfficeReader], as shown by [OfficeViewer]. */
object OfficeErrorText {

    /** A short [title] and a sentence or two of [detail] saying what to do. */
    data class Text(val title: String, val detail: String)

    /** Describes [error] in the device's language: Vietnamese, or else English. */
    fun describe(error: Throwable): Text = describe(error, OfficeStrings.forLocale())

    /** Describes [error] in the words of [strings]. */
    fun describe(error: Throwable, strings: OfficeStrings): Text {
        val reason = when (error) {
            is OfficeReadException -> error.reason
            is FileNotFoundException, is SecurityException -> Reason.CANNOT_OPEN
            is OutOfMemoryError -> Reason.TOO_LARGE
            else -> null
        }
        return strings.error(reason, (error as? OfficeReadException)?.actualFormat)
    }
}
