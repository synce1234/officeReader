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
import androidx.compose.foundation.layout.fillMaxWidth
import androidx.compose.foundation.layout.widthIn
import androidx.compose.foundation.text.KeyboardActions
import androidx.compose.foundation.text.KeyboardOptions
import androidx.compose.material3.Button
import androidx.compose.material3.OutlinedTextField
import androidx.compose.material3.TextButton
import androidx.compose.runtime.LaunchedEffect
import androidx.compose.runtime.mutableStateOf
import androidx.compose.runtime.remember
import androidx.compose.runtime.setValue
import androidx.compose.ui.focus.FocusRequester
import androidx.compose.ui.focus.focusRequester
import androidx.compose.ui.text.input.ImeAction
import androidx.compose.ui.text.input.KeyboardType
import androidx.compose.ui.text.input.PasswordVisualTransformation
import androidx.compose.ui.text.input.VisualTransformation
import com.officeviewer.OfficeReadException
import com.officeviewer.OfficeReadException.Reason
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

/**
 * What a password prompt gets: [wrongPassword] is true after a password that did not work;
 * call [submit] with the password the user typed to read the file again.
 */
class PasswordRequest(val wrongPassword: Boolean, val submit: (String) -> Unit)

/**
 * Reads the Office file at [uri] in the background and shows it. A password-protected file
 * shows [passwordPrompt]; the password is kept in memory only while this viewer is shown.
 */
@Composable
fun OfficeViewer(
    uri: Uri,
    modifier: Modifier = Modifier,
    loading: @Composable () -> Unit = { DefaultLoading() },
    error: @Composable (Throwable) -> Unit = { DefaultError(it) },
    passwordPrompt: @Composable (PasswordRequest) -> Unit = { DefaultPasswordPrompt(it) },
) {
    val context = LocalContext.current.applicationContext
    var attempt by remember(uri) { mutableStateOf(PasswordAttempt()) }
    val state by produceState<OfficeLoadState>(OfficeLoadState.Loading, uri, attempt) {
        value = OfficeLoadState.Loading
        value = load { OfficeReader.read(context, uri, attempt.password) }
    }
    OfficeViewerContent(state, modifier, loading, error, passwordPrompt) { attempt = attempt.next(it) }
}

/** Reads the Office file [file] in the background and shows it. See the Uri overload. */
@Composable
fun OfficeViewer(
    file: File,
    modifier: Modifier = Modifier,
    loading: @Composable () -> Unit = { DefaultLoading() },
    error: @Composable (Throwable) -> Unit = { DefaultError(it) },
    passwordPrompt: @Composable (PasswordRequest) -> Unit = { DefaultPasswordPrompt(it) },
) {
    var attempt by remember(file) { mutableStateOf(PasswordAttempt()) }
    val state by produceState<OfficeLoadState>(OfficeLoadState.Loading, file, attempt) {
        value = OfficeLoadState.Loading
        value = load { OfficeReader.read(file, attempt.password) }
    }
    OfficeViewerContent(state, modifier, loading, error, passwordPrompt) { attempt = attempt.next(it) }
}

/** A password to try; [count] makes retrying the same password read the file again. */
private class PasswordAttempt(val password: String? = null, val count: Int = 0) {
    fun next(password: String) = PasswordAttempt(password, count + 1)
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
    passwordPrompt: @Composable (PasswordRequest) -> Unit,
    onPassword: (String) -> Unit,
) {
    when (state) {
        OfficeLoadState.Loading -> Box(modifier, contentAlignment = Alignment.Center) { loading() }
        is OfficeLoadState.Failed -> Box(modifier, contentAlignment = Alignment.Center) {
            when ((state.error as? OfficeReadException)?.reason) {
                Reason.PASSWORD_PROTECTED -> passwordPrompt(PasswordRequest(false, onPassword))
                Reason.WRONG_PASSWORD -> passwordPrompt(PasswordRequest(true, onPassword))
                else -> error(state.error)
            }
        }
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

@Composable
private fun DefaultPasswordPrompt(request: PasswordRequest) {
    var text by remember { mutableStateOf("") }
    var visible by remember { mutableStateOf(false) }
    val focus = remember { FocusRequester() }
    fun submit() {
        if (text.isNotEmpty()) request.submit(text)
    }
    Column(
        Modifier
            .fillMaxSize()
            .background(Color(0xFFF5F5F5))
            .padding(24.dp),
        verticalArrangement = Arrangement.Center,
        horizontalAlignment = Alignment.CenterHorizontally,
    ) {
        Text("Tệp có mật khẩu", fontSize = 18.sp, color = Color(0xFF202020))
        Text(
            "Nhập mật khẩu để mở tệp.",
            fontSize = 14.sp,
            color = Color(0xFF606060),
            textAlign = TextAlign.Center,
            modifier = Modifier.padding(top = 8.dp),
        )
        OutlinedTextField(
            value = text,
            onValueChange = { text = it },
            singleLine = true,
            label = { Text("Mật khẩu") },
            isError = request.wrongPassword,
            supportingText = if (request.wrongPassword) {
                { Text("Sai mật khẩu. Hãy thử lại.") }
            } else {
                null
            },
            visualTransformation = if (visible) VisualTransformation.None else PasswordVisualTransformation(),
            keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Password, imeAction = ImeAction.Done),
            keyboardActions = KeyboardActions(onDone = { submit() }),
            trailingIcon = {
                TextButton(onClick = { visible = !visible }) { Text(if (visible) "Ẩn" else "Hiện") }
            },
            modifier = Modifier
                .padding(top = 16.dp)
                .widthIn(max = 360.dp)
                .fillMaxWidth()
                .focusRequester(focus),
        )
        Button(onClick = { submit() }, enabled = text.isNotEmpty(), modifier = Modifier.padding(top = 12.dp)) {
            Text("Mở")
        }
    }
    LaunchedEffect(Unit) { focus.requestFocus() }
}
