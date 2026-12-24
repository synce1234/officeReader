package com.officeviewer.internal.edit

import android.content.Context
import android.net.Uri
import android.os.Build
import android.provider.DocumentsContract
import android.provider.OpenableColumns
import android.system.Os
import android.system.OsConstants
import java.io.File
import java.io.InputStream
import java.security.MessageDigest

/** When a file was last changed and how long it is, as far as whoever keeps it says. */
internal data class FileStamp(val modified: Long?, val size: Long?) {
    companion object {
        fun of(file: File): FileStamp? = if (file.exists()) FileStamp(file.lastModified().takeIf { it > 0 }, file.length()) else null

        /** Null when nothing is known of [uri], such as when it is gone. */
        fun of(context: Context, uri: Uri): FileStamp? {
            if (uri.scheme == "file") return uri.path?.let { of(File(it)) }
            if (uri.authority in ON_DEVICE) real(context, uri)?.let { return it }
            val wanted = arrayOf(DocumentsContract.Document.COLUMN_LAST_MODIFIED, OpenableColumns.SIZE)
            // A provider that is not one of documents may refuse columns it does not have.
            return query(context, uri, wanted) ?: query(context, uri, null)
        }

        /**
         * Android's own providers of files on the device. What they say of a file can be out of date
         * after another app wrote to it by its path; the file itself is at hand to ask.
         */
        private val ON_DEVICE = setOf(
            "com.android.externalstorage.documents",
            "com.android.providers.downloads.documents",
            "com.android.providers.media.documents",
            "media",
        )

        private fun real(context: Context, uri: Uri): FileStamp? = try {
            context.contentResolver.openFileDescriptor(uri, "r")?.use { fd ->
                val s = Os.fstat(fd.fileDescriptor)
                val modified = if (Build.VERSION.SDK_INT >= 27) s.st_mtim.tv_sec * 1000 + s.st_mtim.tv_nsec / 1_000_000 else s.st_mtime * 1000
                if (OsConstants.S_ISREG(s.st_mode)) FileStamp(modified.takeIf { it > 0 }, s.st_size) else null
            }
        } catch (_: Exception) {
            null
        }

        private fun query(context: Context, uri: Uri, columns: Array<String>?): FileStamp? = try {
            context.contentResolver.query(uri, columns, null, null, null)?.use { c ->
                if (!c.moveToFirst()) return@use null
                fun number(name: String): Long? = c.getColumnIndex(name).takeIf { it >= 0 && !c.isNull(it) }?.let { c.getLong(it) }
                val modified = number(DocumentsContract.Document.COLUMN_LAST_MODIFIED) ?: number("date_modified")?.let { it * 1000 }
                FileStamp(modified?.takeIf { it > 0 }, number(OpenableColumns.SIZE)?.takeIf { it > 0 })
            }
        } catch (_: Exception) {
            null
        }
    }
}

/** What a file held when it was last read or written here. */
internal class FileVersion(val stamp: FileStamp?, val digest: ByteArray?) {
    /**
     * Whether the file, now with stamp [now], was changed by someone else. A new date alone does not say
     * so, as a cloud drive may set one when it is done uploading, and some say no date or nothing at all:
     * then [content] is compared. A file that is gone, or cannot be read and does not look changed, is not.
     */
    fun isReplaced(now: FileStamp?, content: () -> InputStream?): Boolean {
        val moved = stamp?.modified != null && now?.modified != null && stamp.modified != now.modified
        val resized = stamp?.size != null && now?.size != null && stamp.size != now.size
        if (stamp?.modified != null && now?.modified != null && !moved && !resized) return false
        val present = if (digest == null) null else try {
            content()?.let { digest(it) }
        } catch (_: Exception) {
            null
        }
        return if (present == null) moved || resized else !present.contentEquals(digest)
    }

    companion object {
        /** SHA-256 of what is left of [input], which is closed. */
        fun digest(input: InputStream): ByteArray = input.use {
            val sha = MessageDigest.getInstance("SHA-256")
            val buffer = ByteArray(64 * 1024)
            while (true) {
                val n = it.read(buffer)
                if (n < 0) break
                sha.update(buffer, 0, n)
            }
            sha.digest()
        }
    }
}

/** For one save over a file: [version] is what is expected there, and after the save what was written. */
internal class SaveGuard(var version: FileVersion?, val overwrite: Boolean)
