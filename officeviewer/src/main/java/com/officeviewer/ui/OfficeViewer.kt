package com.officeviewer.ui

import android.net.Uri
import androidx.compose.foundation.background
import androidx.compose.foundation.layout.Arrangement
import androidx.compose.foundation.layout.Box
import androidx.compose.foundation.layout.Column
import androidx.compose.foundation.layout.fillMaxSize
import androidx.compose.foundation.layout.padding
import androidx.compose.material3.CircularProgressIndicator
import androidx.compose.material3.Text
import androidx.compose.runtime.Composable
import androidx.compose.runtime.getValue
import androidx.compose.runtime.produceState
import androidx.compose.ui.Alignment
import androidx.compose.ui.Modifier
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.platform.LocalContext
import androidx.compose.ui.text.style.TextAlign
import androidx.compose.ui.unit.dp
import androidx.compose.ui.unit.sp
import com.officeviewer.OfficeReader
import com.officeviewer.model.OfficeDocument
import com.officeviewer.model.Presentation
import com.officeviewer.model.Workbook
import com.officeviewer.model.WordDocument
import com.officeviewer.ui.sheet.WorkbookView
import com.officeviewer.ui.slide.PresentationView
import com.officeviewer.ui.word.WordView
import kotlinx.coroutines.CancellationException
import kotlinx.coroutines.Dispatchers
import kotlinx.coroutines.withContext
import java.io.File

/** What [OfficeViewer] shows while it reads a file. */
sealed interface OfficeLoadState {
    data object Loading : OfficeLoadState
    data class Loaded(val document: OfficeDocument) : OfficeLoadState
    data class Failed(val error: Throwable) : OfficeLoadState
}

/** Reads the Office file at [uri] in the background and shows it. */
@Composable
fun OfficeViewer(
    uri: Uri,
    modifier: Modifier = Modifier,
    loading: @Composable () -> Unit = { DefaultLoading() },
    error: @Composable (Throwable) -> Unit = { DefaultError(it) },
) {
    val context = LocalContext.current.applicationContext
    val state by produceState<OfficeLoadState>(OfficeLoadState.Loading, uri) {
        value = load { OfficeReader.read(context, uri) }
    }
    OfficeViewerContent(state, modifier, loading, error)
}

/** Reads the Office file [file] in the background and shows it. */
@Composable
fun OfficeViewer(
    file: File,
    modifier: Modifier = Modifier,
    loading: @Composable () -> Unit = { DefaultLoading() },
    error: @Composable (Throwable) -> Unit = { DefaultError(it) },
) {
    val state by produceState<OfficeLoadState>(OfficeLoadState.Loading, file) {
        value = load { OfficeReader.read(file) }
    }
    OfficeViewerContent(state, modifier, loading, error)
}

private suspend fun load(read: () -> OfficeDocument): OfficeLoadState = withContext(Dispatchers.IO) {
    try {
        OfficeLoadState.Loaded(read())
    } catch (e: CancellationException) {
        throw e
    } catch (e: Throwable) {
        OfficeLoadState.Failed(e)
    }
}

@Composable
private fun OfficeViewerContent(
    state: OfficeLoadState,
    modifier: Modifier,
    loading: @Composable () -> Unit,
    error: @Composable (Throwable) -> Unit,
) {
    when (state) {
        OfficeLoadState.Loading -> Box(modifier, contentAlignment = Alignment.Center) { loading() }
        is OfficeLoadState.Failed -> Box(modifier, contentAlignment = Alignment.Center) { error(state.error) }
        is OfficeLoadState.Loaded -> OfficeDocumentView(state.document, modifier)
    }
}

/** Shows a document that was already read with [OfficeReader]. */
@Composable
fun OfficeDocumentView(document: OfficeDocument, modifier: Modifier = Modifier) {
    when (document) {
        is WordDocument -> WordView(document, modifier)
        is Workbook -> WorkbookView(document, modifier)
        is Presentation -> PresentationView(document, modifier)
    }
}

@Composable
private fun DefaultLoading() {
    CircularProgressIndicator()
}

@Composable
private fun DefaultError(e: Throwable) {
    Column(
        Modifier
            .fillMaxSize()
            .background(Color(0xFFF5F5F5))
            .padding(24.dp),
        verticalArrangement = Arrangement.Center,
        horizontalAlignment = Alignment.CenterHorizontally,
    ) {
        val text = OfficeErrorText.describe(e)
        Text(text.title, fontSize = 18.sp, color = Color(0xFF202020), textAlign = TextAlign.Center)
        Text(
            text.detail,
            fontSize = 14.sp,
            color = Color(0xFF606060),
            textAlign = TextAlign.Center,
            modifier = Modifier.padding(top = 8.dp),
        )
    }
}
