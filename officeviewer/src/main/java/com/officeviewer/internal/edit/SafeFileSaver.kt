package com.officeviewer.internal.edit

import android.content.Context
import android.net.Uri
import android.provider.DocumentsContract
import com.officeviewer.ui.SaveResult
import java.io.File
import java.io.FileInputStream
import java.io.FileOutputStream
import java.io.IOException
import java.io.InputStream

/**
 * Stages every save to a temporary file before touching the destination so a write failure never
 * corrupts the user's file, and commits to Android SAF `content://` Uris with truncation ("wt").
 */
internal object SafeFileSaver {

    /** With [guard], returns [SaveResult.Conflict] instead of writing over what someone else put there. */
    fun saveToFile(target: File, cacheDir: File, guard: SaveGuard? = null, writer: (File) -> Unit): SaveResult {
        if (target.exists() && !target.canWrite()) return SaveResult.NeedsSaveAs
        val parent = target.parentFile
        if (parent != null && !parent.exists() && !parent.mkdirs()) {
            return SaveResult.Failed(IOException("Cannot create directory: $parent"))
        }
        val stageDir = if (parent != null && parent.canWrite()) parent else cacheDir
        return stageAndCommit(stageDir, writer, guard, { FileStamp.of(target) }, { target.inputStream() }) { staged ->
            if (staged.parentFile == target.parentFile && staged.renameTo(target)) {
                return@stageAndCommit SaveResult.Saved
            }
            // Cross-filesystem or platform rename restriction: truncate and copy safely.
            FileOutputStream(target, false).use { out ->
                staged.inputStream().use { input -> input.copyTo(out) }
                out.fd.sync()
            }
            SaveResult.Saved
        }
    }

    fun saveToUri(context: Context, uri: Uri, guard: SaveGuard? = null, writer: (File) -> Unit): SaveResult {
        if (uri.scheme == "file") {
            val path = uri.path ?: return SaveResult.Failed(IOException("Invalid file URI: $uri"))
            return saveToFile(File(path), context.cacheDir, guard, writer)
        }
        if (isExplicitlyReadOnly(context, uri)) return SaveResult.NeedsSaveAs
        val stamp = { FileStamp.of(context, uri) }
        return stageAndCommit(context.cacheDir, writer, guard, stamp, { context.contentResolver.openInputStream(uri) }) { staged ->
            commitToContentUri(context, uri, staged)
        }
    }

    fun canWriteUri(context: Context, uri: Uri): Boolean {
        if (uri.scheme == "file") return uri.path?.let { File(it).canWrite() } ?: false
        return !isExplicitlyReadOnly(context, uri)
    }

    private fun stageAndCommit(
        stageDir: File,
        writer: (File) -> Unit,
        guard: SaveGuard?,
        stamp: () -> FileStamp?,
        content: () -> InputStream?,
        commit: (File) -> SaveResult,
    ): SaveResult {
        stageDir.mkdirs()
        val staged = try {
            File.createTempFile("office_stage_", ".tmp", stageDir)
        } catch (e: Throwable) {
            return SaveResult.Failed(e)
        }
        return try {
            writer(staged)
            // Looked at last, so that as little as possible can happen between this and writing.
            if (guard?.overwrite == false && guard.version?.isReplaced(stamp(), content) == true) return SaveResult.Conflict
            val digest = if (guard != null) FileVersion.digest(staged.inputStream()) else null
            val result = commit(staged)
            if (guard != null && result == SaveResult.Saved) guard.version = FileVersion(stamp(), digest)
            result
        } catch (e: SecurityException) {
            SaveResult.NeedsSaveAs
        } catch (e: Throwable) {
            SaveResult.Failed(e)
        } finally {
            if (staged.exists()) staged.delete()
        }
    }

    private fun commitToContentUri(context: Context, uri: Uri, staged: File): SaveResult {
        val resolver = context.contentResolver
        // Android 10+ (API 29+) requires "wt" so shortening a file does not leave trailing garbage bytes.
        val wtError: Throwable? = try {
            val out = resolver.openOutputStream(uri, "wt")
            if (out != null) {
                out.use { stream ->
                    FileInputStream(staged).use { input -> input.copyTo(stream) }
                    stream.flush()
                }
                return SaveResult.Saved
            }
            null
        } catch (e: SecurityException) {
            return SaveResult.NeedsSaveAs
        } catch (e: UnsupportedOperationException) {
            return SaveResult.NeedsSaveAs
        } catch (e: IllegalArgumentException) {
            // Some third-party DocumentProviders reject "wt"; fall back to "w" + explicit truncate(0).
            e
        } catch (e: IOException) {
            e
        }

        return try {
            val pfd = resolver.openFileDescriptor(uri, "w") ?: return SaveResult.NeedsSaveAs
            pfd.use { fd ->
                FileOutputStream(fd.fileDescriptor).use { out ->
                    out.channel.truncate(0L)
                    FileInputStream(staged).use { input -> input.copyTo(out) }
                    out.flush()
                    out.channel.force(true)
                }
            }
            SaveResult.Saved
        } catch (e: SecurityException) {
            SaveResult.NeedsSaveAs
        } catch (e: UnsupportedOperationException) {
            SaveResult.NeedsSaveAs
        } catch (e: Throwable) {
            SaveResult.Failed(wtError ?: e)
        }
    }

    private fun isExplicitlyReadOnly(context: Context, uri: Uri): Boolean {
        val isDoc = try {
            DocumentsContract.isDocumentUri(context, uri)
        } catch (_: Throwable) {
            false
        }
        if (!isDoc) return false
        return try {
            context.contentResolver.query(
                uri,
                arrayOf(DocumentsContract.Document.COLUMN_FLAGS),
                null,
                null,
                null,
            )?.use { c ->
                if (c.moveToFirst() && !c.isNull(0)) {
                    (c.getInt(0) and DocumentsContract.Document.FLAG_SUPPORTS_WRITE) == 0
                } else {
                    false
                }
            } ?: false
        } catch (_: Throwable) {
            false
        }
    }
}
