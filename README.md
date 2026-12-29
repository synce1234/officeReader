# OfficeViewer

An Android library for **viewing, editing and creating Microsoft Office files** with Jetpack Compose.

It parses the files and draws them itself, aiming to look the way Word, Excel and PowerPoint show them on a computer. Everything runs on the device: no server, no WebView, no Apache POI.

[Tiếng Việt (full documentation)](README.vi.md)

| Format | View | Edit | Create |
|---|:-:|:-:|:-:|
| DOCX, XLSX, PPTX | ✓ | ✓ | ✓ |
| DOC, XLS, PPT | ✓ | as a converted copy | – |
| CSV, TSV | ✓ | ✓ | – |

## Features

### Viewing

- **Word:** real pages with headers, footers and page numbers; tables, lists, images, footnotes, endnotes, comments and tracked changes.
- **Excel:** multiple sheets, merged cells, number formats, frozen panes, conditional formatting and comments. Large sheets show their first rows while the rest loads.
- **PowerPoint:** themes, masters and layouts, shapes, tables, gradients, rotation and speaker notes.
- **Charts and graphics:** column, bar, line, area, pie, pie-of-pie, bar-of-pie, doughnut, scatter, radar, bubble, surface, waterfall, funnel, histogram, Pareto, treemap, sunburst and box-and-whisker charts, with trendlines, their equations and R², and error bars; SmartArt; EMF and WMF pictures.
- **Find:** highlights every match and ignores case and accents, so "tieng viet" finds "Tiếng Việt".
- **Links, text selection, copying and pinch to zoom.**
- **Password-protected files:** Office 2007 and later (AES), and older DOC, XLS and PPT files (RC4, and XOR for DOC and XLS).

### Editing

- **Word:** edit text on the page or in a phone-friendly flow view; formatting, headings, lists, table rows and columns, images and comments.
- **Track changes:** record insertions, deletions, formatting changes, and added or deleted table rows and columns in DOCX with author and date, then accept or reject them one by one or all at once.
- **Excel:** edit cells, styles, rows, columns, merged areas, comments and images. Formulas that depend on an edited cell are recalculated right away, and dynamic arrays (`FILTER`, `SORT`, `UNIQUE`…) spill as in Excel.
- **PowerPoint:** edit text and notes, move and resize items, add images, and reorder, duplicate or delete slides.
- **Undo and redo** for document edits.
- **Safe saving:** files are written to a temporary copy first. If another app or device changed the file in the meantime, the library reports a conflict instead of overwriting it.
- **Passwords:** set, change or remove the password of DOCX, XLSX and PPTX files (AES-256).

## Getting started

Requirements: Android 7.0 (API 24) or later, and Jetpack Compose.

The library is not published to a Maven repository. Copy the `officeviewer` module into your project (with `THIRD_PARTY_NOTICES.md` and `licenses/`, which cover a file in it), add the entries it uses from `gradle/libs.versions.toml` to your version catalog, then include it:

```kotlin
// settings.gradle.kts
include(":officeviewer")

// app/build.gradle.kts
dependencies {
    implementation(project(":officeviewer"))
}
```

### Show a file

```kotlin
OfficeViewer(uri = uri, modifier = Modifier.fillMaxSize())
```

There is also an overload that takes a `File`. The loading, error, password and find interfaces can each be replaced with your own composables.

### Edit and save

```kotlin
val edit = rememberOfficeEditState(enabled = true, commentAuthor = "Alex")
OfficeViewer(uri = uri, editState = edit)

// In a coroutine:
when (val result = edit.save(context)) {
    SaveResult.Saved -> { /* done */ }
    SaveResult.NeedsSaveAs -> { /* let the user pick a file, then edit.saveAs(context, newUri) */ }
    SaveResult.Conflict -> { /* changed elsewhere: edit.save(context, overwrite = true) or saveAs */ }
    is SaveResult.Failed -> { /* result.error */ }
}
```

### Track changes

```kotlin
edit.trackChanges = true
edit.resolveChanges(edit.changes, accept = true)   // false rejects them
```

### Create a document

```kotlin
OfficeViewer(newDocument = OfficeFormat.DOCX, editState = edit)
```

### Read or convert without a UI

Call these on a background thread:

```kotlin
val document = OfficeReader.read(file)
OfficeWriter.convert(oldDocFile, newDocxFile, password = null)

// Macros are left out unless you ask for them. They are copied, never run.
if (OfficeWriter.macros(oldDocFile) != null) {
    OfficeWriter.convert(oldDocFile, newDocmFile, keepMacros = true)
}
```

### Language

The built-in interface is in Vietnamese on Vietnamese devices and in English everywhere else. To change a text or add a language, extend `OfficeStrings` (English) or `VietnameseOfficeStrings`:

```kotlin
object MyStrings : OfficeStrings() {
    override val findHint get() = "Search this contract"
}

CompositionLocalProvider(LocalOfficeStrings provides MyStrings) {
    OfficeViewer(uri = uri)
}
```

## Sample app

The `sample` module opens files from the device, includes example documents and shows editing and saving. With a device or emulator connected:

```bash
./gradlew :sample:installDebug
```

## Tests

```bash
./gradlew :officeviewer:testDebugUnitTest
```

## Limitations

- Map charts are not drawn. In DOC and PPT files, charts made with Microsoft Graph or Excel are drawn from their data; other charts, and damaged ones, show the picture saved with them.
- Floating pictures, charts and SmartArt in DOC files are shown where they are placed; in DOC and DOCX files text runs around them, beside their frame, along their outline, or above and below. A table that fits beside one stands there, otherwise it starts below. Text boxes and drawn shapes in DOC and DOCX files are shown where they are placed, with groups, rotation and arrows, also those kept as VML; their text can be found, selected and, in DOCX files, edited like any other, which changes both versions Word keeps of a box. Word has no comments in text boxes; text of WordArt kept as VML, of boxes in headers and footers, and of boxes whose two versions differ is only shown. Text of linked boxes runs from one to the next; in DOC files, and copies converted from them, it is divided where the file says. WordArt, watermarks included, fills its frame with the font, fill and outline the file says; how it is bent is close to Word, not exact, text of the button and ring kinds stays straight, and shadows, glows, reflections and 3-D effects are not drawn. Outlined, hollow and gradient text is shown as such on pages, a picture or pattern as the fill of old WordArt is not. Shapes are drawn as the Office Open XML standard defines them, and those with a path of their own as their file says; a shape whose path is damaged shows only its text. In DOC and PPT files bent, curved and circular arrows and curved ribbons that were adjusted are drawn in their usual form. Pictures are rotated, flipped and cropped as the file says, but always to a rectangle: one cropped to another shape shows its corners. A floating object in a table cell is placed by the cell, or by the page when a file of Word 2010 or earlier says so. A converted copy keeps pictures, charts, SmartArt, shapes and text boxes (as shapes of Word 2010 and later, their text editable in Word) floating, with the way text wraps around them.
- Track changes covers text, paragraph breaks, inserted images, character formatting, headings, lists, and added or deleted table rows and columns. Word itself does not record a deleted column, so check such files in Word before relying on it there. Changes to page setup already in a file are kept but not shown.
- Converting a DOC, XLS or PPT file with macros asks whether to leave them out (the default) or keep them in a DOCM, XLSM or PPTM copy. Macros are copied unchanged and never run; their digital signature is removed. Buttons and other controls on the page, Excel 4 macro sheets, and Word toolbars and keyboard shortcuts are not carried over. Copies with macros have not been tried in Microsoft Office itself.
- SmartArt in DOC, XLS and PPT files is shown and converted as SmartArt when Office saved its shapes along with the picture; otherwise the picture is used. Charts in DOC and PPT files that are drawn from their data stay charts, with a workbook to edit it in; the others become the picture saved with them. Charts in XLS files stay charts linked to their cells; a chart sheet becomes a worksheet that holds the chart.
- 3-D charts other than surfaces are drawn flat. Trendlines are not drawn on stacked or 3-D charts, nor error bars on 3-D charts, and a trendline that its data does not allow, such as an exponential one through negative values, is left out.
- Some Excel functions, such as `BETA.DIST`, `IMSUM` and `GETPIVOTDATA`, are not recalculated, nor is `VDB` with a start in the middle of a period. A cell that uses one keeps the value from the file, as does one that takes more than 500,000 calls of a `LAMBDA` or gives more than 200,000 values. Calls more than 5,000 deep give `#NUM!`.
- In Excel files, saving a very large file takes more memory after rows or columns were inserted or deleted than after cells were edited.

The [Vietnamese documentation](README.vi.md) has the full list.

## License

[MIT](LICENSE). The definitions of preset shapes come from Apache POI under the Apache License 2.0; see [third-party notices](THIRD_PARTY_NOTICES.md).
