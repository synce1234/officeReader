package com.officeviewer.sample

import android.content.Intent
import android.net.Uri
import android.os.Bundle
import android.provider.OpenableColumns
import androidx.activity.ComponentActivity
import androidx.activity.compose.BackHandler
import androidx.activity.compose.rememberLauncherForActivityResult
import androidx.activity.compose.setContent
import androidx.activity.enableEdgeToEdge
import androidx.activity.result.contract.ActivityResultContracts
import androidx.compose.foundation.clickable
import androidx.compose.foundation.layout.Column
import androidx.compose.foundation.layout.Row
import androidx.compose.foundation.layout.fillMaxSize
import androidx.compose.foundation.layout.fillMaxWidth
import androidx.compose.foundation.layout.padding
import androidx.compose.foundation.lazy.LazyColumn
import androidx.compose.foundation.lazy.items
import androidx.compose.material3.Button
import androidx.compose.material3.ExperimentalMaterial3Api
import androidx.compose.material3.HorizontalDivider
import androidx.compose.material3.MaterialTheme
import androidx.compose.material3.Scaffold
import androidx.compose.material3.Text
import androidx.compose.material3.TextButton
import androidx.compose.material3.TopAppBar
import androidx.compose.runtime.Composable
import androidx.compose.runtime.getValue
import androidx.compose.runtime.mutableStateOf
import androidx.compose.runtime.remember
import androidx.compose.runtime.setValue
import androidx.compose.ui.Modifier
import androidx.compose.ui.text.style.TextOverflow
import androidx.compose.ui.unit.dp
import com.officeviewer.ui.OfficeFindState
import com.officeviewer.ui.OfficeViewer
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

/** A document to show: a picked or shared [uri], or a bundled sample [file]. */
private data class Opened(val name: String, val uri: Uri? = null, val file: File? = null)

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
    onClose: () -> Unit,
) {
    val picker = rememberLauncherForActivityResult(ActivityResultContracts.OpenDocument()) { uri ->
        if (uri != null) onOpenUri(uri)
    }
    // A new find for each document; the back button closes the find bar first.
    val find = remember(opened) { OfficeFindState() }
    BackHandler(enabled = opened != null) { if (find.isOpen) find.close() else onClose() }
    Scaffold(
        topBar = {
            TopAppBar(
                title = { Text(opened?.name ?: "Office Viewer", maxLines = 1, overflow = TextOverflow.Ellipsis) },
                navigationIcon = {
                    if (opened != null) TextButton(onClick = onClose) { Text("◀") }
                },
                actions = {
                    if (opened != null) TextButton(onClick = { if (find.isOpen) find.close() else find.open() }) { Text("Tìm") }
                    TextButton(onClick = { picker.launch(MIME_TYPES) }) { Text("Mở tệp") }
                },
            )
        },
    ) { padding ->
        val modifier = Modifier
            .padding(padding)
            .fillMaxSize()
        when {
            opened?.uri != null -> OfficeViewer(opened.uri, modifier, findState = find)
            opened?.file != null -> OfficeViewer(opened.file, modifier, findState = find)
            else -> Home(samples, modifier, onPick = { picker.launch(MIME_TYPES) }, onOpenSample = onOpenSample)
        }
    }
}

@Composable
private fun Home(samples: List<String>, modifier: Modifier, onPick: () -> Unit, onOpenSample: (String) -> Unit) {
    Column(modifier) {
        Button(onClick = onPick, modifier = Modifier.padding(16.dp).fillMaxWidth()) {
            Text("Chọn tệp Word, Excel hoặc PowerPoint")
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
