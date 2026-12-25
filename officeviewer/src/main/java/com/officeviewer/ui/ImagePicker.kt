package com.officeviewer.ui

import android.content.Context
import android.graphics.Bitmap
import android.graphics.BitmapFactory
import android.graphics.Matrix
import android.media.ExifInterface
import android.net.Uri
import android.widget.Toast
import androidx.activity.compose.LocalActivityResultRegistryOwner
import androidx.activity.compose.rememberLauncherForActivityResult
import androidx.activity.result.PickVisualMediaRequest
import androidx.activity.result.contract.ActivityResultContracts
import androidx.compose.runtime.Composable
import androidx.compose.runtime.rememberCoroutineScope
import androidx.compose.ui.platform.LocalContext
import com.officeviewer.internal.edit.NewImage
import kotlinx.coroutines.Dispatchers
import kotlinx.coroutines.launch
import kotlinx.coroutines.withContext
import java.io.ByteArrayOutputStream

/**
 * Lets the user choose a picture on the device, which needs no permission; [onImage] gets it ready to be
 * put in a document. Null where the viewer is not in an activity that can start another one for a result.
 */
@Composable
internal fun rememberImagePicker(onImage: (NewImage) -> Unit): (() -> Unit)? {
    if (LocalActivityResultRegistryOwner.current == null) return null
    val context = LocalContext.current
    val scope = rememberCoroutineScope()
    val unreadable = officeStrings().imageUnreadable
    val launcher = rememberLauncherForActivityResult(ActivityResultContracts.PickVisualMedia()) { uri ->
        if (uri == null) return@rememberLauncherForActivityResult
        scope.launch {
            val image = withContext(Dispatchers.IO) { readImage(context.applicationContext, uri) }
            if (image != null) onImage(image) else Toast.makeText(context, unreadable, Toast.LENGTH_SHORT).show()
        }
    }
    return { launcher.launch(PickVisualMediaRequest(ActivityResultContracts.PickVisualMedia.ImageOnly)) }
}

private const val MAX_BYTES = 64 * 1024 * 1024
private const val MAX_SIDE = 4096

private fun readImage(context: Context, uri: Uri): NewImage? = try {
    context.contentResolver.openInputStream(uri)?.use { input ->
        val out = ByteArrayOutputStream()
        val buffer = ByteArray(64 * 1024)
        while (true) {
            val n = input.read(buffer)
            if (n < 0) break
            out.write(buffer, 0, n)
            if (out.size() > MAX_BYTES) return null
        }
        prepareImage(out.toByteArray())
    }
} catch (_: Exception) {
    null
} catch (_: OutOfMemoryError) {
    null
}

/**
 * The picture in [bytes] as documents take it: a PNG or JPEG is kept as it is, while a WebP, HEIC or other
 * kind, which older versions of Office do not show, and a photo the camera only marked as turned, are written anew.
 */
internal fun prepareImage(bytes: ByteArray): NewImage? {
    val turn = orientation(bytes)
    if (turn == null) NewImage.of(bytes)?.let { return it }
    val bounds = BitmapFactory.Options().apply { inJustDecodeBounds = true }
    BitmapFactory.decodeByteArray(bytes, 0, bytes.size, bounds)
    if (bounds.outWidth <= 0 || bounds.outHeight <= 0) return null
    var sample = 1
    while (maxOf(bounds.outWidth, bounds.outHeight) / sample > MAX_SIDE) sample *= 2
    val decoded = BitmapFactory.decodeByteArray(bytes, 0, bytes.size, BitmapFactory.Options().apply { inSampleSize = sample }) ?: return null
    val upright = if (turn == null) decoded else Bitmap.createBitmap(decoded, 0, 0, decoded.width, decoded.height, turn, true)
    val out = ByteArrayOutputStream()
    val done = if (upright.hasAlpha()) upright.compress(Bitmap.CompressFormat.PNG, 100, out) else upright.compress(Bitmap.CompressFormat.JPEG, 92, out)
    return if (done) NewImage.of(out.toByteArray()) else null
}

/** How to turn the picture upright, or null when it is. */
private fun orientation(bytes: ByteArray): Matrix? {
    val value = runCatching {
        ExifInterface(bytes.inputStream()).getAttributeInt(ExifInterface.TAG_ORIENTATION, ExifInterface.ORIENTATION_NORMAL)
    }.getOrDefault(ExifInterface.ORIENTATION_NORMAL)
    val m = Matrix()
    when (value) {
        ExifInterface.ORIENTATION_FLIP_HORIZONTAL -> m.setScale(-1f, 1f)
        ExifInterface.ORIENTATION_ROTATE_180 -> m.setRotate(180f)
        ExifInterface.ORIENTATION_FLIP_VERTICAL -> m.setScale(1f, -1f)
        ExifInterface.ORIENTATION_TRANSPOSE -> {
            m.setRotate(90f)
            m.postScale(-1f, 1f)
        }
        ExifInterface.ORIENTATION_ROTATE_90 -> m.setRotate(90f)
        ExifInterface.ORIENTATION_TRANSVERSE -> {
            m.setRotate(-90f)
            m.postScale(-1f, 1f)
        }
        ExifInterface.ORIENTATION_ROTATE_270 -> m.setRotate(-90f)
        else -> return null
    }
    return m
}
