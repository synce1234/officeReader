package com.officeviewer.sample

import android.app.Activity
import android.content.Context
import android.content.Intent
import android.net.Uri
import android.os.Bundle
import android.provider.OpenableColumns
import androidx.activity.ComponentActivity
import androidx.activity.compose.BackHandler
import androidx.activity.compose.rememberLauncherForActivityResult
import androidx.activity.compose.setContent
import androidx.activity.enableEdgeToEdge
import androidx.activity.result.contract.ActivityResultContract
import androidx.activity.result.contract.ActivityResultContracts
import androidx.compose.foundation.clickable
import androidx.compose.foundation.layout.Arrangement
import androidx.compose.foundation.layout.Column
import androidx.compose.foundation.layout.Row
import androidx.compose.foundation.layout.fillMaxSize
import androidx.compose.foundation.layout.fillMaxWidth
import androidx.compose.foundation.layout.padding
import androidx.compose.foundation.lazy.LazyColumn
import androidx.compose.foundation.lazy.items
import androidx.compose.material3.AlertDialog
import androidx.compose.material3.Button
import androidx.compose.material3.ExperimentalMaterial3Api
import androidx.compose.material3.HorizontalDivider
import androidx.compose.material3.IconButton
import androidx.compose.material3.MaterialTheme
import androidx.compose.material3.OutlinedButton
import androidx.compose.material3.Scaffold
import androidx.compose.material3.SnackbarHost
import androidx.compose.material3.SnackbarHostState
import androidx.compose.material3.Text
import androidx.compose.material3.TextButton
import androidx.compose.material3.TopAppBar
import androidx.compose.runtime.Composable
import androidx.compose.runtime.getValue
import androidx.compose.runtime.mutableStateOf
import androidx.compose.runtime.remember
import androidx.compose.runtime.rememberCoroutineScope
import androidx.compose.runtime.setValue
import androidx.compose.ui.Modifier
import androidx.compose.ui.platform.LocalContext
import androidx.compose.ui.semantics.contentDescription
import androidx.compose.ui.semantics.semantics
import androidx.compose.ui.text.style.TextOverflow
import androidx.compose.ui.unit.dp
import com.officeviewer.model.OfficeFormat
import com.officeviewer.ui.OfficeEditState
import com.officeviewer.ui.OfficeFindState
import com.officeviewer.ui.OfficePasswordDialog
import com.officeviewer.ui.OfficeViewer
import com.officeviewer.ui.SaveResult
import kotlinx.coroutines.launch
import java.io.File

private val MIME_TYPES = arrayOf(
    "application/msword",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    "application/vnd.ms-excel",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "application/vnd.ms-powerpoint",
    "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    "text/csv",
    "text/comma-separated-values",
    "text/tab-separated-values",
)

private class CreateDocumentWithMime : ActivityResultContract<Pair<String, String>, Uri?>() {
    override fun createIntent(context: Context, input: Pair<String, String>): Intent =
        Intent(Intent.ACTION_CREATE_DOCUMENT)
            .addCategory(Intent.CATEGORY_OPENABLE)
            .setType(input.first)
            .putExtra(Intent.EXTRA_TITLE, input.second)

    override fun parseResult(resultCode: Int, intent: Intent?): Uri? =
        if (resultCode == Activity.RESULT_OK) intent?.data else null
}

/** A document to show: a picked or shared [uri], a bundled sample [file], or a [new] empty one. */
private class Opened(val name: String, val uri: Uri? = null, val file: File? = null, val new: OfficeFormat? = null)

/** A save that found the file changed by someone else; [then] is what was to follow it. */
private class Conflict(val then: (() -> Unit)?)

class MainActivity : ComponentActivity() {
    private var opened by mutableStateOf<Opened?>(null)

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        enableEdgeToEdge()
        if (savedInstanceState == null) handleIntent(intent)
        setContent {
            MaterialTheme {
                App(
                    opened = opened,
                    samples = remember { assets.list("samples")?.sorted().orEmpty() },
                    onOpenUri = { opened = Opened(displayName(it), uri = it) },
                    onOpenSample = { opened = Opened(it, file = copySample(it)) },
                    onNew = { opened = Opened("Tài liệu mới.${it.name.lowercase()}", new = it) },
                    onClose = { opened = null },
                )
            }
        }
    }

    override fun onNewIntent(intent: Intent) {
        super.onNewIntent(intent)
        handleIntent(intent)
    }

    private fun handleIntent(intent: Intent?) {
        val uri = intent?.takeIf { it.action == Intent.ACTION_VIEW }?.data ?: return
        opened = Opened(displayName(uri), uri = uri)
    }

    private fun displayName(uri: Uri): String {
        runCatching {
            contentResolver.query(uri, arrayOf(OpenableColumns.DISPLAY_NAME), null, null, null)?.use { c ->
                if (c.moveToFirst()) return c.getString(0)
            }
        }
        return uri.lastPathSegment ?: "Tài liệu"
    }

    private fun copySample(name: String): File {
        val out = File(cacheDir, "samples/$name")
        out.parentFile?.mkdirs()
        assets.open("samples/$name").use { input -> out.outputStream().use { input.copyTo(it) } }
        return out
    }
}

@OptIn(ExperimentalMaterial3Api::class)
@Composable
private fun App(
    opened: Opened?,
    samples: List<String>,
    onOpenUri: (Uri) -> Unit,
    onOpenSample: (String) -> Unit,
    onNew: (OfficeFormat) -> Unit,
    onClose: () -> Unit,
) {
    val context = LocalContext.current
    val scope = rememberCoroutineScope()
    val snackbar = remember { SnackbarHostState() }
    val picker = rememberLauncherForActivityResult(ActivityResultContracts.OpenDocument()) { uri ->
        if (uri != null) onOpenUri(uri)
    }
    // A new find and edit session for each opened document.
    val find = remember(opened) { OfficeFindState() }
    val edit = remember(opened) { OfficeEditState(enabled = false, commentAuthor = "Người dùng") }
    var pendingLeave by remember(opened) { mutableStateOf<(() -> Unit)?>(null) }
    var askPassword by remember(opened) { mutableStateOf(false) }
    var afterSaveAs by remember(opened) { mutableStateOf<(() -> Unit)?>(null) }
    var conflict by remember(opened) { mutableStateOf<Conflict?>(null) }

    val saveAsLauncher = rememberLauncherForActivityResult(CreateDocumentWithMime()) { uri ->
        val next = afterSaveAs
        afterSaveAs = null
        if (uri == null) return@rememberLauncherForActivityResult
        scope.launch {
            when (val r = edit.saveAs(context, uri)) {
                SaveResult.Saved -> {
                    snackbar.showSnackbar("Đã lưu bản sao")
                    next?.invoke()
                }
                SaveResult.NeedsSaveAs, SaveResult.Conflict -> snackbar.showSnackbar("Không thể ghi vào vị trí đã chọn")
                is SaveResult.Failed -> snackbar.showSnackbar("Lỗi lưu: ${r.error.message ?: "không rõ"}")
            }
        }
    }

    fun launchSaveAs(name: String, then: (() -> Unit)?) {
        afterSaveAs = then
        saveAsLauncher.launch((edit.suggestedMimeType ?: "text/csv") to name)
    }

    fun launchSave(then: (() -> Unit)? = null, overwrite: Boolean = false) {
        scope.launch {
            when (val r = edit.save(context, overwrite)) {
                SaveResult.Saved -> {
                    snackbar.showSnackbar("Đã lưu")
                    then?.invoke()
                }
                SaveResult.NeedsSaveAs -> launchSaveAs(edit.suggestedFileName ?: opened?.name ?: "document.csv", then)
                SaveResult.Conflict -> conflict = Conflict(then)
                is SaveResult.Failed -> snackbar.showSnackbar("Lỗi lưu: ${r.error.message ?: "không rõ"}")
            }
        }
    }

    fun guardLeave(action: () -> Unit) {
        if (edit.isDirty) pendingLeave = action else action()
    }

    BackHandler(enabled = opened != null) {
        when {
            find.isOpen -> find.close()
            edit.enabled -> edit.enabled = false
            else -> guardLeave(onClose)
        }
    }

    if (askPassword) OfficePasswordDialog(edit, onDismiss = { askPassword = false })

    conflict?.let { c ->
        AlertDialog(
            onDismissRequest = { conflict = null },
            title = { Text("Tệp đã bị thay đổi ở nơi khác") },
            text = { Text("Ứng dụng hoặc thiết bị khác đã sửa tệp này sau khi bạn mở. Ghi đè sẽ làm mất những thay đổi đó.") },
            confirmButton = {
                TextButton(onClick = {
                    conflict = null
                    val name = edit.suggestedFileName ?: opened?.name ?: "document.csv"
                    val dot = name.lastIndexOf('.').takeIf { it > 0 } ?: name.length
                    launchSaveAs(name.substring(0, dot) + " (bản sao)" + name.substring(dot), c.then)
                }) { Text("Lưu thành bản sao") }
            },
            dismissButton = {
                Row {
                    TextButton(onClick = { conflict = null }) { Text("Huỷ") }
                    TextButton(onClick = {
                        conflict = null
                        launchSave(c.then, overwrite = true)
                    }) { Text("Ghi đè") }
                }
            },
        )
    }

    if (pendingLeave != null) {
        val action = pendingLeave!!
        AlertDialog(
            onDismissRequest = { pendingLeave = null },
            title = { Text("Có thay đổi chưa lưu") },
            text = { Text("Bạn muốn lưu thay đổi trước khi rời khỏi tệp này không?") },
            confirmButton = {
                TextButton(onClick = {
                    pendingLeave = null
                    launchSave(then = action)
                }) { Text("Lưu") }
            },
            dismissButton = {
                Row {
                    TextButton(onClick = { pendingLeave = null }) { Text("Huỷ") }
                    TextButton(onClick = {
                        pendingLeave = null
                        action()
                    }) { Text("Bỏ thay đổi") }
                }
            },
        )
    }

    Scaffold(
        snackbarHost = { SnackbarHost(snackbar) },
        topBar = {
            TopAppBar(
                title = {
                    val label = opened?.let { (if (edit.isDirty) "• " else "") + (edit.suggestedFileName ?: it.name) } ?: "Office Viewer"
                    Text(label, maxLines = 1, overflow = TextOverflow.Ellipsis)
                },
                navigationIcon = {
                    if (opened != null) TextButton(onClick = { guardLeave(onClose) }) { Text("◀") }
                },
                actions = {
                    if (opened != null && edit.isEditable && edit.enabled) {
                        IconButton(onClick = { edit.undo() }, enabled = edit.canUndo) { Text("↶") }
                        IconButton(onClick = { edit.redo() }, enabled = edit.canRedo) { Text("↷") }
                        if (edit.canSetPassword) {
                            IconButton(onClick = { askPassword = true }) {
                                Text(if (edit.hasPassword) "🔒" else "🔓", Modifier.semantics { contentDescription = "Mật khẩu" })
                            }
                        }
                        TextButton(onClick = { launchSave() }, enabled = !edit.isSaving && (edit.isDirty || !edit.hasFile)) { Text("Lưu") }
                        TextButton(onClick = { edit.enabled = false }) { Text("Xong") }
                    } else {
                        if (opened != null && (edit.isEditable || edit.needsConversion)) {
                            TextButton(onClick = {
                                find.close()
                                edit.enabled = true
                            }) { Text("Sửa") }
                        }
                        if (opened != null) TextButton(onClick = { if (find.isOpen) find.close() else find.open() }) { Text("Tìm") }
                        TextButton(onClick = { guardLeave { picker.launch(MIME_TYPES) } }) { Text("Mở tệp") }
                    }
                },
            )
        },
    ) { padding ->
        val modifier = Modifier
            .padding(padding)
            .fillMaxSize()
        when {
            opened?.uri != null -> OfficeViewer(opened.uri, modifier, findState = find, editState = edit)
            opened?.file != null -> OfficeViewer(opened.file, modifier, findState = find, editState = edit)
            opened?.new != null -> OfficeViewer(opened.new, edit, modifier, fileName = opened.name, findState = find)
            else -> Home(samples, modifier, onPick = { picker.launch(MIME_TYPES) }, onOpenSample = onOpenSample, onNew = onNew)
        }
    }
}

@Composable
private fun Home(
    samples: List<String>,
    modifier: Modifier,
    onPick: () -> Unit,
    onOpenSample: (String) -> Unit,
    onNew: (OfficeFormat) -> Unit,
) {
    Column(modifier) {
        Button(onClick = onPick, modifier = Modifier.padding(16.dp).fillMaxWidth()) {
            Text("Chọn tệp Word, Excel hoặc PowerPoint")
        }
        Text("Tạo tệp mới", style = MaterialTheme.typography.titleSmall, modifier = Modifier.padding(horizontal = 16.dp))
        Row(Modifier.padding(horizontal = 16.dp, vertical = 8.dp), horizontalArrangement = Arrangement.spacedBy(8.dp)) {
            for ((label, format) in listOf("Word" to OfficeFormat.DOCX, "Excel" to OfficeFormat.XLSX, "PowerPoint" to OfficeFormat.PPTX)) {
                OutlinedButton(onClick = { onNew(format) }) { Text(label) }
            }
        }
        if (samples.isNotEmpty()) {
            Text(
                "Tệp mẫu",
                style = MaterialTheme.typography.titleSmall,
                modifier = Modifier.padding(horizontal = 16.dp, vertical = 8.dp),
            )
            LazyColumn {
                items(samples) { name ->
                    Row(
                        Modifier
                            .fillMaxWidth()
                            .clickable { onOpenSample(name) }
                            .padding(horizontal = 16.dp, vertical = 14.dp),
                    ) { Text(name) }
                    HorizontalDivider()
                }
            }
        }
    }
}
