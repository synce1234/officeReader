package com.officeviewer.ui

import androidx.compose.runtime.CompositionLocalProvider
import androidx.compose.runtime.staticCompositionLocalOf
import androidx.compose.ui.platform.LocalUriHandler
import android.content.Context
import android.net.Uri
import androidx.compose.foundation.background
import androidx.compose.foundation.layout.Arrangement
import androidx.compose.foundation.layout.Box
import androidx.compose.foundation.layout.Column
import androidx.compose.foundation.layout.Row
import androidx.compose.foundation.layout.fillMaxSize
import androidx.compose.foundation.layout.padding
import androidx.compose.foundation.rememberScrollState
import androidx.compose.foundation.selection.selectable
import androidx.compose.foundation.verticalScroll
import androidx.compose.material3.AlertDialog
import androidx.compose.material3.CircularProgressIndicator
import androidx.compose.material3.MaterialTheme
import androidx.compose.ui.window.DialogProperties
import androidx.compose.material3.LinearProgressIndicator
import androidx.compose.foundation.layout.height
import androidx.compose.foundation.layout.width
import com.officeviewer.ReadProgress
import kotlinx.coroutines.ensureActive
import kotlinx.coroutines.job
import androidx.compose.material3.Text
import androidx.compose.runtime.Composable
import androidx.compose.runtime.getValue
import androidx.compose.runtime.produceState
import androidx.compose.ui.Alignment
import androidx.compose.ui.Modifier
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.platform.LocalContext
import androidx.compose.ui.semantics.Role
import androidx.compose.ui.text.style.TextAlign
import androidx.compose.ui.unit.dp
import androidx.compose.ui.unit.sp
import androidx.compose.foundation.layout.fillMaxWidth
import androidx.compose.foundation.layout.widthIn
import androidx.compose.foundation.text.KeyboardActions
import androidx.compose.foundation.text.KeyboardOptions
import androidx.compose.material3.Button
import androidx.compose.material3.OutlinedTextField
import androidx.compose.material3.RadioButton
import androidx.compose.material3.TextButton
import androidx.compose.runtime.DisposableEffect
import androidx.compose.runtime.LaunchedEffect
import com.officeviewer.internal.edit.SafeFileSaver
import androidx.compose.runtime.mutableStateOf
import androidx.compose.runtime.remember
import androidx.compose.runtime.setValue
import androidx.compose.ui.focus.FocusRequester
import androidx.compose.ui.focus.focusRequester
import androidx.compose.ui.text.input.ImeAction
import androidx.compose.ui.text.input.KeyboardType
import androidx.compose.ui.text.input.PasswordVisualTransformation
import androidx.compose.ui.text.input.VisualTransformation
import com.officeviewer.OfficeMacros
import com.officeviewer.OfficeReadException
import com.officeviewer.OfficeReadException.Reason
import com.officeviewer.OfficeReader
import com.officeviewer.OfficeReader.extension
import com.officeviewer.model.OfficeDocument
import com.officeviewer.model.OfficeFormat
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
    /** Reading; [progress] is the share read so far, from 0 to 1, or null while not known. */
    data class Loading(val progress: Float? = null) : OfficeLoadState

    /** The first part of a large document, shown while the rest is read. */
    data class Preview(val document: OfficeDocument, val progress: Float) : OfficeLoadState
    data class Loaded(val document: OfficeDocument) : OfficeLoadState
    data class Failed(val error: Throwable) : OfficeLoadState
}

/**
 * What a password prompt gets: [wrongPassword] is true after a password that did not work;
 * call [submit] with the password the user typed to read the file again.
 */
class PasswordRequest(val wrongPassword: Boolean, val submit: (String) -> Unit)

/**
 * What the prompt to edit an old file gets: the file, in format [from], is left as it is and a copy
 * in format [to] is edited. Call [confirm] to go on ([isConverting] is true while the copy is made;
 * [error] says why it could not be), or [cancel] to stay reading, also while converting.
 */
class ConvertRequest(
    val from: OfficeFormat,
    val to: OfficeFormat,
    /** The file was opened with a password, which the copy keeps. */
    val hasPassword: Boolean,
    val isConverting: Boolean,
    val error: Throwable?,
    val confirm: () -> Unit,
    val cancel: () -> Unit,
    /** The macros in the file, which the copy leaves out; null when there are none. */
    val macros: OfficeMacros? = null,
    /** Goes on as [confirm] does, but keeps the macros: the copy is then a .docm, .xlsm or .pptm. They are never run. */
    val confirmWithMacros: () -> Unit = confirm,
)

/**
 * Reads the Office file at [uri] in the background and shows it. While reading, [loading] gets
 * the share read so far (null while not known). A large workbook shows its first rows as soon as
 * they are read, with a thin progress bar on top until the rest is read. A password-protected file
 * shows [passwordPrompt]; the password is kept in memory only while this viewer is shown.
 * With [findState], [findBar] is shown above the document while the state is open, and the
 * matches of its query are highlighted.
 * A tapped hyperlink goes to its place in the document, or its address goes to [onLinkClick]
 * (by default it opens in the browser or the app that handles it).
 * A presentation shows each slide's speaker notes under it unless [showSlideNotes] is false.
 * With [editState], the document can be edited. [convertPrompt] is shown when editing is turned on
 * for a DOC, XLS or PPT file, which is edited as a copy in today's format.
 */
@Composable
fun OfficeViewer(
    uri: Uri,
    modifier: Modifier = Modifier,
    loading: @Composable (progress: Float?) -> Unit = { DefaultLoading(it) },
    error: @Composable (Throwable) -> Unit = { DefaultError(it) },
    passwordPrompt: @Composable (PasswordRequest) -> Unit = { DefaultPasswordPrompt(it) },
    findState: OfficeFindState? = null,
    findBar: @Composable (OfficeFindState) -> Unit = { OfficeFindBar(it) },
    onLinkClick: ((url: String) -> Unit)? = null,
    showSlideNotes: Boolean = true,
    editState: OfficeEditState? = null,
    convertPrompt: @Composable (ConvertRequest) -> Unit = { DefaultConvertPrompt(it) },
) {
    val context = LocalContext.current.applicationContext
    val source = remember(uri) { UriSource(context, uri) }
    SourceViewer(source, modifier, loading, error, passwordPrompt, findState, findBar, onLinkClick, showSlideNotes, editState, convertPrompt)
}

/** Reads the Office file [file] in the background and shows it. See the Uri overload. */
@Composable
fun OfficeViewer(
    file: File,
    modifier: Modifier = Modifier,
    loading: @Composable (progress: Float?) -> Unit = { DefaultLoading(it) },
    error: @Composable (Throwable) -> Unit = { DefaultError(it) },
    passwordPrompt: @Composable (PasswordRequest) -> Unit = { DefaultPasswordPrompt(it) },
    findState: OfficeFindState? = null,
    findBar: @Composable (OfficeFindState) -> Unit = { OfficeFindBar(it) },
    onLinkClick: ((url: String) -> Unit)? = null,
    showSlideNotes: Boolean = true,
    editState: OfficeEditState? = null,
    convertPrompt: @Composable (ConvertRequest) -> Unit = { DefaultConvertPrompt(it) },
) {
    val context = LocalContext.current.applicationContext
    val source = remember(file) { FileSource(context, file) }
    SourceViewer(source, modifier, loading, error, passwordPrompt, findState, findBar, onLinkClick, showSlideNotes, editState, convertPrompt)
}

/**
 * Creates an empty document of [newDocument] (DOCX, XLSX or PPTX) and shows it with editing turned
 * on. It is in no file until it is saved: [OfficeEditState.save] returns [SaveResult.NeedsSaveAs]
 * the first time, for a system save dialog that suggests [fileName]. See the Uri overload.
 */
@Composable
fun OfficeViewer(
    newDocument: OfficeFormat,
    editState: OfficeEditState,
    modifier: Modifier = Modifier,
    fileName: String = rememberNewFileName(newDocument),
    loading: @Composable (progress: Float?) -> Unit = { DefaultLoading(it) },
    error: @Composable (Throwable) -> Unit = { DefaultError(it) },
    findState: OfficeFindState? = null,
    findBar: @Composable (OfficeFindState) -> Unit = { OfficeFindBar(it) },
    onLinkClick: ((url: String) -> Unit)? = null,
    showSlideNotes: Boolean = true,
) {
    val context = LocalContext.current.applicationContext
    val source = remember(newDocument, fileName) { NewSource(context, newDocument, fileName) }
    SourceViewer(source, modifier, loading, error, {}, findState, findBar, onLinkClick, showSlideNotes, editState) {}
}

/** Kept when the language changes, since a new name would start a new document. */
@Composable
private fun rememberNewFileName(format: OfficeFormat): String {
    val name = officeStrings().newDocumentName
    return remember(format) { "$name.${format.name.lowercase()}" }
}

/** Where a viewer's document comes from. Reading is blocking. */
private abstract class DocumentSource(protected val context: Context) {
    /** What saving writes back to; both null for a document in no file. */
    open val file: File? get() = null
    open val uri: Uri? get() = null
    val workDir: File get() = File(context.cacheDir, "office_edit")

    abstract fun read(password: String?, progress: ReadProgress): OfficeDocument
    abstract fun readEditable(password: String?, progress: ReadProgress): OfficeReader.OpenedDocument
    abstract fun canWrite(): Boolean

    /** Opens a copy of an old file in today's format. */
    abstract fun convert(password: String?, keepMacros: Boolean): OfficeReader.OpenedDocument
}

private class UriSource(context: Context, override val uri: Uri) : DocumentSource(context) {
    override fun read(password: String?, progress: ReadProgress) = OfficeReader.read(context, uri, password, progress)
    override fun readEditable(password: String?, progress: ReadProgress) = OfficeReader.readEditable(context, uri, password, progress)
    override fun canWrite() = SafeFileSaver.canWriteUri(context, uri)
    override fun convert(password: String?, keepMacros: Boolean) = OfficeReader.convertEditable(context, uri, password, keepMacros)
}

private class FileSource(context: Context, override val file: File) : DocumentSource(context) {
    override fun read(password: String?, progress: ReadProgress) = OfficeReader.read(file, password, progress)
    override fun readEditable(password: String?, progress: ReadProgress) = OfficeReader.readEditable(file, password, progress, workDir)
    override fun canWrite() = file.canWrite()
    override fun convert(password: String?, keepMacros: Boolean) = OfficeReader.convertEditable(file, password, workDir, keepMacros = keepMacros)
}

private class NewSource(context: Context, val format: OfficeFormat, val name: String) : DocumentSource(context) {
    override fun read(password: String?, progress: ReadProgress) = throw UnsupportedOperationException()
    override fun readEditable(password: String?, progress: ReadProgress) = OfficeReader.blankEditable(format, workDir, name)
    override fun canWrite() = false
    override fun convert(password: String?, keepMacros: Boolean) = throw UnsupportedOperationException()
}

@Composable
private fun SourceViewer(
    source: DocumentSource,
    modifier: Modifier,
    loading: @Composable (Float?) -> Unit,
    error: @Composable (Throwable) -> Unit,
    passwordPrompt: @Composable (PasswordRequest) -> Unit,
    findState: OfficeFindState?,
    findBar: @Composable (OfficeFindState) -> Unit,
    onLinkClick: ((String) -> Unit)?,
    showSlideNotes: Boolean,
    editState: OfficeEditState?,
    convertPrompt: @Composable (ConvertRequest) -> Unit,
) {
    var attempt by remember(source) { mutableStateOf(PasswordAttempt()) }
    var macros by remember(source) { mutableStateOf<OfficeMacros?>(null) }
    val state by produceState<OfficeLoadState>(OfficeLoadState.Loading(), source, attempt, editState) {
        value = OfficeLoadState.Loading()
        if (editState == null) {
            value = load({ value = it }) { source.read(attempt.password, it) }
        } else {
            editState.detach()
            val result = loadEditable({ value = it }) { progress -> source.readEditable(attempt.password, progress) to source.canWrite() }
            macros = result.opened?.macros
            if (result.opened != null) {
                editState.attach(
                    newSession = result.opened.session,
                    file = source.file,
                    uri = source.uri,
                    fileName = result.opened.fileName,
                    overwriteAllowed = result.writable,
                    appCacheDir = source.workDir.parentFile,
                    legacy = result.opened.session == null && result.opened.document.format.isLegacy,
                    password = result.opened.password,
                    version = result.opened.version,
                )
                if (source is NewSource) editState.enabled = true
            }
            value = result.loadState
        }
    }
    DisposableEffect(source, editState) {
        onDispose { editState?.detach() }
    }
    OfficeViewerContent(state, modifier, loading, error, passwordPrompt, findState, findBar, onLinkClick, showSlideNotes, editState) { attempt = attempt.next(it) }

    val old = (state as? OfficeLoadState.Loaded)?.document?.format
    if (editState != null && old != null && editState.needsConversion && editState.enabled) {
        Conversion(source, attempt.password, old, macros, editState, convertPrompt)
    }
}

/** Asks to edit a copy of an old file, then makes it and hands it to [editState]. Leaving stops it. */
@Composable
private fun Conversion(
    source: DocumentSource,
    password: String?,
    format: OfficeFormat,
    macros: OfficeMacros?,
    editState: OfficeEditState,
    prompt: @Composable (ConvertRequest) -> Unit,
) {
    var confirmed by remember { mutableStateOf(false) }
    var keepMacros by remember { mutableStateOf(false) }
    var failure by remember { mutableStateOf<Throwable?>(null) }
    LaunchedEffect(confirmed) {
        if (!confirmed) return@LaunchedEffect
        val result = loadEditable({}) { source.convert(password, keepMacros) to false }
        val opened = result.opened
        if (opened?.session != null) {
            editState.attach(opened.session, null, null, opened.fileName, false, source.workDir.parentFile, password = opened.password)
        } else {
            failure = (result.loadState as? OfficeLoadState.Failed)?.error ?: IllegalStateException("The copy cannot be edited")
            confirmed = false
        }
    }
    fun start(withMacros: Boolean) {
        failure = null
        keepMacros = withMacros
        confirmed = true
    }
    prompt(
        ConvertRequest(
            from = format,
            to = format.modern,
            hasPassword = password != null,
            isConverting = confirmed,
            error = failure,
            confirm = { start(withMacros = false) },
            cancel = { editState.enabled = false },
            macros = macros,
            confirmWithMacros = { start(withMacros = true) },
        ),
    )
}

private val OfficeFormat.modern: OfficeFormat
    get() = when (this) {
        OfficeFormat.DOC -> OfficeFormat.DOCX
        OfficeFormat.XLS -> OfficeFormat.XLSX
        OfficeFormat.PPT -> OfficeFormat.PPTX
        else -> this
    }

private val OfficeFormat.isLegacy: Boolean get() = modern != this

private class EditableLoadResult(
    val loadState: OfficeLoadState,
    val opened: OfficeReader.OpenedDocument? = null,
    val writable: Boolean = false,
)

private suspend fun loadEditable(
    show: (OfficeLoadState) -> Unit,
    read: (ReadProgress) -> Pair<OfficeReader.OpenedDocument, Boolean>,
): EditableLoadResult = withContext(Dispatchers.IO) {
    val job = coroutineContext.job
    var preview: OfficeDocument? = null
    val progress = object : ReadProgress {
        override fun onProgress(fraction: Float) {
            job.ensureActive()
            show(preview?.let { OfficeLoadState.Preview(it, fraction) } ?: OfficeLoadState.Loading(fraction))
        }

        override fun onPreview(document: OfficeDocument) {
            job.ensureActive()
            preview = document
            show(OfficeLoadState.Preview(document, 0f))
        }
    }
    try {
        val (opened, writable) = read(progress)
        try {
            job.ensureActive()
        } catch (e: CancellationException) {
            opened.session?.close()
            throw e
        }
        EditableLoadResult(OfficeLoadState.Loaded(opened.document), opened, writable)
    } catch (e: CancellationException) {
        throw e
    } catch (e: Throwable) {
        EditableLoadResult(OfficeLoadState.Failed(e))
    }
}

/** A password to try; [count] makes retrying the same password read the file again. */
private class PasswordAttempt(val password: String? = null, val count: Int = 0) {
    fun next(password: String) = PasswordAttempt(password, count + 1)
}

/**
 * Reads on the IO dispatcher, passing progress and a preview to [show] on the way. Once the
 * viewer stops waiting (another file, or it left the screen), the next progress call stops the read.
 */
private suspend fun load(
    show: (OfficeLoadState) -> Unit,
    read: (ReadProgress) -> OfficeDocument,
): OfficeLoadState = withContext(Dispatchers.IO) {
    val job = coroutineContext.job
    var preview: OfficeDocument? = null
    val progress = object : ReadProgress {
        override fun onProgress(fraction: Float) {
            job.ensureActive()
            show(preview?.let { OfficeLoadState.Preview(it, fraction) } ?: OfficeLoadState.Loading(fraction))
        }

        override fun onPreview(document: OfficeDocument) {
            job.ensureActive()
            preview = document
            show(OfficeLoadState.Preview(document, 0f))
        }
    }
    try {
        OfficeLoadState.Loaded(read(progress))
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
    loading: @Composable (Float?) -> Unit,
    error: @Composable (Throwable) -> Unit,
    passwordPrompt: @Composable (PasswordRequest) -> Unit,
    findState: OfficeFindState?,
    findBar: @Composable (OfficeFindState) -> Unit,
    onLinkClick: ((String) -> Unit)?,
    showSlideNotes: Boolean,
    editState: OfficeEditState?,
    onPassword: (String) -> Unit,
) {
    // A preview and the full document are shown from the same place, so the view keeps its
    // scroll position and zoom when the full document replaces the preview.
    val loadedDoc = when (state) {
        is OfficeLoadState.Preview -> state.document
        is OfficeLoadState.Loaded -> state.document
        else -> null
    }
    val document = if (state is OfficeLoadState.Loaded) editState?.document ?: loadedDoc else loadedDoc
    if (document != null) {
        Column(modifier) {
            if (findState?.isOpen == true) findBar(findState)
            Box(Modifier.weight(1f).fillMaxWidth()) {
                OfficeDocumentView(document, Modifier.fillMaxSize(), findState, onLinkClick, showSlideNotes, editState)
                if (state is OfficeLoadState.Preview) {
                    LinearProgressIndicator(
                        progress = { state.progress },
                        modifier = Modifier.fillMaxWidth().height(3.dp).align(Alignment.TopCenter),
                        color = Color(0xFF107C41),
                        trackColor = Color(0x33107C41),
                        drawStopIndicator = {},
                    )
                }
            }
        }
        return
    }
    when (state) {
        is OfficeLoadState.Loading -> Box(modifier, contentAlignment = Alignment.Center) { loading(state.progress) }
        is OfficeLoadState.Failed -> Box(modifier, contentAlignment = Alignment.Center) {
            when ((state.error as? OfficeReadException)?.reason) {
                Reason.PASSWORD_PROTECTED -> passwordPrompt(PasswordRequest(false, onPassword))
                Reason.WRONG_PASSWORD -> passwordPrompt(PasswordRequest(true, onPassword))
                else -> error(state.error)
            }
        }
        else -> Unit
    }
}

/**
 * Shows a document that was already read with [OfficeReader]. With [findState], matches of its
 * query are highlighted while it is open; show a find bar for it, such as [OfficeFindBar].
 *
 * Tapping a hyperlink to a place in the document (a bookmark, a cell, a slide) goes there. A link
 * to a web page or other address calls [onLinkClick] with it; without one, the address opens in
 * the app that handles it, such as the browser.
 *
 * With [showSlideNotes], a presentation shows each slide's speaker notes under it, and find searches them.
 */
@Composable
fun OfficeDocumentView(
    document: OfficeDocument,
    modifier: Modifier = Modifier,
    findState: OfficeFindState? = null,
    onLinkClick: ((url: String) -> Unit)? = null,
    showSlideNotes: Boolean = true,
    editState: OfficeEditState? = null,
) {
    val uriHandler = LocalUriHandler.current
    val open: (String) -> Unit = onLinkClick ?: { url ->
        // Addresses no app can open, such as a path to another file, do nothing.
        try {
            uriHandler.openUri(url)
        } catch (_: Exception) {
        }
    }
    CompositionLocalProvider(LocalOpenLink provides open) {
        when (document) {
            is WordDocument -> WordView(document, modifier, findState, editState)
            is Workbook -> WorkbookView(document, modifier, findState, editState)
            is Presentation -> PresentationView(document, modifier, findState, showSlideNotes, editState)
        }
    }
}

/** Opens a hyperlink's address outside the document. */
internal val LocalOpenLink = staticCompositionLocalOf<(String) -> Unit> { {} }

@Composable
private fun DefaultLoading(progress: Float?) {
    if (progress == null) {
        CircularProgressIndicator()
        return
    }
    Column(horizontalAlignment = Alignment.CenterHorizontally) {
        Text(officeStrings().openingFile, fontSize = 14.sp, color = Color(0xFF606060))
        LinearProgressIndicator(
            progress = { progress },
            modifier = Modifier.padding(top = 12.dp).width(220.dp),
        )
        Text(
            "${(progress * 100).toInt()}%",
            fontSize = 13.sp,
            color = Color(0xFF808080),
            modifier = Modifier.padding(top = 8.dp),
        )
    }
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
        val text = OfficeErrorText.describe(e, officeStrings())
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
private fun DefaultConvertPrompt(request: ConvertRequest) {
    val strings = officeStrings()
    val from = ".${request.from.name.lowercase()}"
    var keepMacros by remember { mutableStateOf(false) }
    val plain = ".${request.to.extension(macros = false)}"
    val withMacros = ".${request.to.extension(macros = true)}"
    val to = if (keepMacros) withMacros else plain
    AlertDialog(
        // A tap outside does not stop a conversion; the back key and the button do.
        onDismissRequest = request.cancel,
        properties = DialogProperties(dismissOnClickOutside = !request.isConverting),
        title = { Text(strings.convertTitle(to)) },
        text = {
            Column(Modifier.verticalScroll(rememberScrollState())) {
                Text(strings.convertMessage(from, to))
                val losses = strings.convertLosses(request.from)
                if (losses.isNotEmpty()) Text(losses, modifier = Modifier.padding(top = 8.dp))
                request.macros?.let { macros ->
                    Text(strings.convertHasMacros, modifier = Modifier.padding(top = 8.dp))
                    MacroChoice(strings.convertWithoutMacros(plain), !keepMacros, !request.isConverting) { keepMacros = false }
                    MacroChoice(strings.convertWithMacros(withMacros), keepMacros, !request.isConverting) { keepMacros = true }
                    if (keepMacros) {
                        Text(strings.convertMacroWarning)
                        if (macros.signed) Text(strings.convertDropsSignature, modifier = Modifier.padding(top = 8.dp))
                    }
                }
                if (request.hasPassword) Text(strings.convertKeepsPassword, modifier = Modifier.padding(top = 8.dp))
                if (request.isConverting) LinearProgressIndicator(Modifier.padding(top = 16.dp).fillMaxWidth())
                request.error?.let {
                    Text(
                        strings.convertFailed(OfficeErrorText.describe(it, strings).detail),
                        color = MaterialTheme.colorScheme.error,
                        modifier = Modifier.padding(top = 8.dp),
                    )
                }
            }
        },
        confirmButton = {
            TextButton(onClick = if (keepMacros) request.confirmWithMacros else request.confirm, enabled = !request.isConverting) {
                Text(if (request.isConverting) strings.converting else strings.convert)
            }
        },
        dismissButton = { TextButton(onClick = request.cancel) { Text(strings.cancel) } },
    )
}

@Composable
private fun MacroChoice(text: String, selected: Boolean, enabled: Boolean, onSelect: () -> Unit) {
    Row(
        Modifier.fillMaxWidth().selectable(selected, enabled = enabled, role = Role.RadioButton, onClick = onSelect).padding(vertical = 8.dp),
        verticalAlignment = Alignment.CenterVertically,
    ) {
        RadioButton(selected, onClick = null, enabled = enabled)
        Text(text, Modifier.padding(start = 8.dp))
    }
}

@Composable
private fun DefaultPasswordPrompt(request: PasswordRequest) {
    var text by remember { mutableStateOf("") }
    var visible by remember { mutableStateOf(false) }
    val focus = remember { FocusRequester() }
    val strings = officeStrings()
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
        Text(strings.passwordTitle, fontSize = 18.sp, color = Color(0xFF202020))
        Text(
            strings.passwordHint,
            fontSize = 14.sp,
            color = Color(0xFF606060),
            textAlign = TextAlign.Center,
            modifier = Modifier.padding(top = 8.dp),
        )
        OutlinedTextField(
            value = text,
            onValueChange = { text = it },
            singleLine = true,
            label = { Text(strings.password) },
            isError = request.wrongPassword,
            supportingText = if (request.wrongPassword) {
                { Text(strings.passwordWrong) }
            } else {
                null
            },
            visualTransformation = if (visible) VisualTransformation.None else PasswordVisualTransformation(),
            keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Password, imeAction = ImeAction.Done),
            keyboardActions = KeyboardActions(onDone = { submit() }),
            trailingIcon = {
                TextButton(onClick = { visible = !visible }) { Text(if (visible) strings.passwordHide else strings.passwordShow) }
            },
            modifier = Modifier
                .padding(top = 16.dp)
                .widthIn(max = 360.dp)
                .fillMaxWidth()
                .focusRequester(focus),
        )
        Button(onClick = { submit() }, enabled = text.isNotEmpty(), modifier = Modifier.padding(top = 12.dp)) {
            Text(strings.passwordOpen)
        }
    }
    LaunchedEffect(Unit) { focus.requestFocus() }
}
