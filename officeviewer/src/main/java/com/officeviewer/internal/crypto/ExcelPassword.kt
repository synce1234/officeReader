package com.officeviewer.internal.crypto

import com.officeviewer.OfficeReadException
import com.officeviewer.OfficeReadException.Reason

/** Excel encrypts some files, such as workbooks with a protected structure, with this and opens them without asking. */
private const val DEFAULT_PASSWORD = "VelvetSweatshop"

/** Runs [open] with [password] or, when there is none, with Excel's own; says that one is needed if that fails. */
internal fun <T> withExcelPassword(password: String?, open: (String) -> T): T {
    if (!password.isNullOrEmpty()) return open(password)
    try {
        return open(DEFAULT_PASSWORD)
    } catch (e: OfficeReadException) {
        if (e.reason != Reason.WRONG_PASSWORD) throw e
        throw OfficeReadException("The file is password protected", reason = Reason.PASSWORD_PROTECTED)
    }
}
