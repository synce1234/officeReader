package com.officeviewer.ui

import androidx.compose.foundation.background
import androidx.compose.foundation.layout.Column
import androidx.compose.foundation.layout.Row
import androidx.compose.foundation.layout.fillMaxWidth
import androidx.compose.foundation.layout.padding
import androidx.compose.foundation.layout.widthIn
import androidx.compose.foundation.text.KeyboardActions
import androidx.compose.foundation.text.KeyboardOptions
import androidx.compose.material3.HorizontalDivider
import androidx.compose.material3.Text
import androidx.compose.material3.TextButton
import androidx.compose.material3.TextField
import androidx.compose.material3.TextFieldDefaults
import androidx.compose.runtime.Composable
import androidx.compose.runtime.LaunchedEffect
import androidx.compose.runtime.Stable
import androidx.compose.runtime.getValue
import androidx.compose.runtime.mutableIntStateOf
import androidx.compose.runtime.mutableStateOf
import androidx.compose.runtime.remember
import androidx.compose.runtime.setValue
import androidx.compose.ui.Alignment
import androidx.compose.ui.Modifier
import androidx.compose.ui.focus.FocusRequester
import androidx.compose.ui.focus.focusRequester
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.text.input.ImeAction
import androidx.compose.ui.unit.dp
import androidx.compose.ui.unit.sp
import com.officeviewer.internal.TextSearch
import kotlinx.coroutines.Dispatchers
import kotlinx.coroutines.delay
import kotlinx.coroutines.withContext

/**
 * Finding text in the document an [OfficeViewer] shows. Open it with [open] (for example from a
 * search button), type into [query], and move between matches with [next] and [previous]. Matches
 * ignore upper and lower case and accents. Word, Excel and PowerPoint documents can be searched.
 */
@Stable
class OfficeFindState {
    /** Whether the find bar is shown. Matches are highlighted only while it is. */
    var isOpen by mutableStateOf(false)
        private set

    /** The text to find. */
    var query by mutableStateOf("")

    /** How many matches the shown document has; null while counting or with nothing to find. */
    var matchCount: Int? by mutableStateOf(null)
        internal set

    /** The match shown, from 0; -1 when there is none. */
    var current by mutableIntStateOf(-1)
        internal set

    fun open() {
        isOpen = true
    }

    /** Hides the find bar and the highlights; the query is kept for the next [open]. */
    fun close() {
        isOpen = false
    }

    fun next() {
        val n = matchCount ?: return
        if (n > 0) current = (current + 1).mod(n)
    }

    fun previous() {
        val n = matchCount ?: return
        if (n > 0) current = (current - 1).mod(n)
    }

    /** Set by the view once it has counted the matches of the current query. */
    internal fun setResults(count: Int?, first: Int) {
        matchCount = count
        current = if (count == null || count == 0) -1 else first.coerceIn(0, count - 1)
    }
}

/**
 * The matches of [find]'s query in what [key] names, found with [search] (given the folded
 * query, see [TextSearch.query]) once the query stops changing. Reports the count to [find] and
 * starts at the match [first] picks. Nothing is searched while [key] is null or the bar is closed.
 */
@Composable
internal fun <M> rememberFindMatches(
    find: OfficeFindState?,
    key: Any?,
    first: (List<M>) -> Int,
    search: (String) -> List<M>,
): List<M> {
    var matches by remember(key) { mutableStateOf<List<M>>(emptyList()) }
    val query = find?.takeIf { it.isOpen }?.query
    LaunchedEffect(key, query) {
        if (key == null) return@LaunchedEffect
        val folded = query?.let { TextSearch.query(it) }
        if (find == null || folded == null) {
            matches = emptyList()
            find?.setResults(null, -1)
            return@LaunchedEffect
        }
        find.setResults(null, -1)
        delay(150)
        val found = withContext(Dispatchers.Default) { search(folded) }
        matches = found
        find.setResults(found.size, first(found).coerceAtLeast(0))
    }
    return matches
}

/** An [OfficeFindState] kept across recompositions. */
@Composable
fun rememberOfficeFindState(): OfficeFindState = remember { OfficeFindState() }

/**
 * The default find bar: a text field, the match number ("3/12"), buttons for the previous and
 * next match, and a close button.
 */
@Composable
fun OfficeFindBar(state: OfficeFindState, modifier: Modifier = Modifier) {
    val focus = remember { FocusRequester() }
    val green = Color(0xFF107C41)
    val strings = officeStrings()
    Column(modifier.fillMaxWidth().background(Color.White)) {
        Row(verticalAlignment = Alignment.CenterVertically) {
            TextField(
                value = state.query,
                onValueChange = { state.query = it },
                singleLine = true,
                placeholder = { Text(strings.findHint) },
                keyboardOptions = KeyboardOptions(imeAction = ImeAction.Search),
                keyboardActions = KeyboardActions(onSearch = { state.next() }),
                colors = TextFieldDefaults.colors(
                    focusedContainerColor = Color.White,
                    unfocusedContainerColor = Color.White,
                    focusedIndicatorColor = green,
                    cursorColor = green,
                ),
                modifier = Modifier.weight(1f).focusRequester(focus),
            )
            Text(
                text = findStatus(state, strings),
                fontSize = 13.sp,
                color = Color(0xFF606060),
                maxLines = 1,
                modifier = Modifier.padding(horizontal = 8.dp).widthIn(max = 140.dp),
            )
            val canMove = (state.matchCount ?: 0) > 0
            TextButton(onClick = { state.previous() }, enabled = canMove) { Text("▲") }
            TextButton(onClick = { state.next() }, enabled = canMove) { Text("▼") }
            TextButton(onClick = { state.close() }) { Text("✕") }
        }
        HorizontalDivider()
    }
    LaunchedEffect(Unit) { focus.requestFocus() }
}

private fun findStatus(state: OfficeFindState, strings: OfficeStrings): String {
    if (state.query.isBlank()) return ""
    val n = state.matchCount ?: return "…"
    return if (n == 0) strings.findNothing else "${state.current + 1}/$n"
}
