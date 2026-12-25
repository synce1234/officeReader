package com.officeviewer.ui

import androidx.compose.foundation.layout.Column
import androidx.compose.foundation.layout.fillMaxWidth
import androidx.compose.foundation.layout.padding
import androidx.compose.foundation.rememberScrollState
import androidx.compose.foundation.text.KeyboardOptions
import androidx.compose.foundation.verticalScroll
import androidx.compose.material3.AlertDialog
import androidx.compose.material3.OutlinedTextField
import androidx.compose.material3.Text
import androidx.compose.material3.TextButton
import androidx.compose.runtime.Composable
import androidx.compose.runtime.getValue
import androidx.compose.runtime.mutableStateOf
import androidx.compose.runtime.remember
import androidx.compose.runtime.setValue
import androidx.compose.ui.Modifier
import androidx.compose.ui.text.input.ImeAction
import androidx.compose.ui.text.input.KeyboardType
import androidx.compose.ui.text.input.PasswordVisualTransformation
import androidx.compose.ui.text.input.VisualTransformation
import androidx.compose.ui.unit.dp

/**
 * Sets, changes or removes the password [editState] saves the document with. Show it while
 * [OfficeEditState.canSetPassword]; the file itself changes at the next save.
 */
@Composable
fun OfficePasswordDialog(editState: OfficeEditState, onDismiss: () -> Unit) {
    var first by remember { mutableStateOf("") }
    var second by remember { mutableStateOf("") }
    var visible by remember { mutableStateOf(false) }
    val strings = officeStrings()
    val had = editState.hasPassword
    val differs = second.isNotEmpty() && !first.startsWith(second)
    val look = if (visible) VisualTransformation.None else PasswordVisualTransformation()
    AlertDialog(
        onDismissRequest = onDismiss,
        title = { Text(if (had) strings.passwordChangeTitle else strings.passwordSetTitle) },
        text = {
            Column(Modifier.verticalScroll(rememberScrollState())) {
                Text(strings.passwordNotice)
                OutlinedTextField(
                    value = first,
                    onValueChange = { first = it.take(OfficeEditState.MAX_PASSWORD_LENGTH) },
                    label = { Text(strings.passwordNew) },
                    singleLine = true,
                    visualTransformation = look,
                    keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Password, imeAction = ImeAction.Next),
                    trailingIcon = { TextButton(onClick = { visible = !visible }) { Text(if (visible) strings.passwordHide else strings.passwordShow) } },
                    modifier = Modifier.padding(top = 12.dp).fillMaxWidth(),
                )
                OutlinedTextField(
                    value = second,
                    onValueChange = { second = it.take(OfficeEditState.MAX_PASSWORD_LENGTH) },
                    label = { Text(strings.passwordRepeat) },
                    singleLine = true,
                    isError = differs,
                    supportingText = if (differs) ({ Text(strings.passwordsDiffer) }) else null,
                    visualTransformation = look,
                    keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Password, imeAction = ImeAction.Done),
                    modifier = Modifier.padding(top = 8.dp).fillMaxWidth(),
                )
                if (had) {
                    TextButton(onClick = {
                        editState.setPassword(null)
                        onDismiss()
                    }) { Text(strings.passwordRemove) }
                }
            }
        },
        confirmButton = {
            TextButton(
                enabled = first.isNotEmpty() && first == second,
                onClick = {
                    editState.setPassword(first)
                    onDismiss()
                },
            ) { Text(if (had) strings.passwordChange else strings.passwordSet) }
        },
        dismissButton = { TextButton(onClick = onDismiss) { Text(strings.cancel) } },
    )
}
