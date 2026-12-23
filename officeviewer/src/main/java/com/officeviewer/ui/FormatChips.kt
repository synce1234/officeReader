package com.officeviewer.ui

import androidx.compose.foundation.background
import androidx.compose.foundation.border
import androidx.compose.foundation.clickable
import androidx.compose.foundation.layout.Arrangement
import androidx.compose.foundation.layout.Box
import androidx.compose.foundation.layout.Row
import androidx.compose.foundation.layout.padding
import androidx.compose.foundation.layout.size
import androidx.compose.foundation.shape.CircleShape
import androidx.compose.foundation.shape.RoundedCornerShape
import androidx.compose.material3.Text
import androidx.compose.runtime.Composable
import androidx.compose.ui.Alignment
import androidx.compose.ui.Modifier
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.text.font.FontStyle
import androidx.compose.ui.text.font.FontWeight
import androidx.compose.ui.text.style.TextDecoration
import androidx.compose.ui.unit.dp
import androidx.compose.ui.unit.sp

/** Text colours offered while editing, ARGB. */
internal val TEXT_COLOR_SWATCHES = intArrayOf(
    0xFF000000.toInt(),
    0xFF5F6368.toInt(),
    0xFFD93025.toInt(),
    0xFF107C41.toInt(),
    0xFF1A73E8.toInt(),
    0xFFE37400.toInt(),
    0xFF7B1FA2.toInt(),
    0xFFFFFFFF.toInt(),
)

/** A small button that shows whether a kind of formatting is on. */
@Composable
internal fun FormatChip(
    label: String,
    active: Boolean,
    bold: Boolean = false,
    italic: Boolean = false,
    underline: Boolean = false,
    accent: Color = Color(0xFF107C41),
    onClick: () -> Unit,
) {
    val bg = if (active) accent else Color(0xFFE8ECEF)
    val fg = if (active) Color.White else Color(0xFF202124)
    Box(
        modifier = Modifier
            .background(bg, RoundedCornerShape(6.dp))
            .clickable(onClick = onClick)
            .padding(horizontal = 10.dp, vertical = 5.dp),
        contentAlignment = Alignment.Center,
    ) {
        Text(
            text = label,
            color = fg,
            fontSize = 12.sp,
            fontWeight = if (bold || active) FontWeight.Bold else FontWeight.Medium,
            fontStyle = if (italic) FontStyle.Italic else FontStyle.Normal,
            textDecoration = if (underline) TextDecoration.Underline else TextDecoration.None,
            maxLines = 1,
        )
    }
}

/** A small button with the colour now in use, that opens a choice of colours. */
@Composable
internal fun ColorChip(
    label: String,
    swatch: Int?,
    active: Boolean,
    onClick: () -> Unit,
) {
    val bg = if (active) Color(0xFFD2E3FC) else Color(0xFFE8ECEF)
    Row(
        modifier = Modifier
            .background(bg, RoundedCornerShape(6.dp))
            .clickable(onClick = onClick)
            .padding(horizontal = 8.dp, vertical = 5.dp),
        verticalAlignment = Alignment.CenterVertically,
        horizontalArrangement = Arrangement.spacedBy(5.dp),
    ) {
        Box(
            modifier = Modifier
                .size(12.dp)
                .background(swatch?.let { Color(it) } ?: Color.Transparent, CircleShape)
                .border(1.dp, Color(0xFF5F6368), CircleShape),
        )
        Text(label, color = Color(0xFF202124), fontSize = 12.sp, fontWeight = FontWeight.Medium, maxLines = 1)
    }
}
