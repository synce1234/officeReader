package com.officeviewer.ui.word

import com.officeviewer.model.WordBlock
import com.officeviewer.model.WordDrawing
import com.officeviewer.model.WordInline
import com.officeviewer.model.WordLink
import com.officeviewer.model.WordParagraph
import com.officeviewer.model.WordTable
import com.officeviewer.model.WordTableCell
import com.officeviewer.model.WordTableRow

/*
 * Whether parts of two versions of a document look and act the same. After an edit the document is read
 * anew, so what did not change is equal but not the same object. Pictures, charts and diagrams are
 * compared as objects: an edit session gives the same ones each time.
 */

internal fun WordBlock.sameAs(o: WordBlock): Boolean = this === o || when (this) {
    is WordParagraph -> o is WordParagraph && sameAs(o)
    is WordTable -> o is WordTable && alignment == o.alignment && indentPt == o.indentPt && gridColumnsPt == o.gridColumnsPt &&
        sameLists(rows, o.rows) { a, b -> a.sameAs(b) }
}

internal fun sameBlocks(a: List<WordBlock>, b: List<WordBlock>): Boolean = sameLists(a, b) { x, y -> x.sameAs(y) }

internal fun WordParagraph.sameAs(o: WordParagraph): Boolean = this === o ||
    (source == o.source && listLabel == o.listLabel && props == o.props && listLabelRun == o.listLabelRun &&
        bookmarks == o.bookmarks && sameLists(inlines, o.inlines) { a, b -> a.sameAs(b) })

/** A hash that is the same for paragraphs that are [sameAs] each other. */
internal fun WordParagraph.contentHash(): Int {
    var h = (source ?: -1) * 31 + listLabel.hashCode()
    for (i in inlines) h = h * 31 + if (i is WordInline.Text) i.text.hashCode() else i.javaClass.hashCode()
    return h
}

private fun WordTableRow.sameAs(o: WordTableRow) =
    heightPt == o.heightPt && exactHeight == o.exactHeight && sameLists(cells, o.cells) { a, b -> a.sameAs(b) }

private fun WordTableCell.sameAs(o: WordTableCell) = gridSpan == o.gridSpan && vMerge == o.vMerge && shading == o.shading &&
    borders == o.borders && vAlign == o.vAlign && marginLeftPt == o.marginLeftPt && marginRightPt == o.marginRightPt &&
    changes == o.changes &&
    sameBlocks(blocks, o.blocks)

private fun WordInline.sameAs(o: WordInline): Boolean = this === o || when (this) {
    is WordInline.Text -> o is WordInline.Text && text == o.text && props == o.props
    is WordInline.Field -> o is WordInline.Field && type == o.type && props == o.props
    is WordInline.NoteRef -> o is WordInline.NoteRef && text == o.text && props == o.props && footnote == o.footnote
    is WordInline.Image -> o is WordInline.Image && image === o.image && widthPt == o.widthPt && heightPt == o.heightPt && look == o.look
    is WordInline.ChartObject -> o is WordInline.ChartObject && chart === o.chart && widthPt == o.widthPt && heightPt == o.heightPt
    is WordInline.DiagramObject -> o is WordInline.DiagramObject && diagram === o.diagram && widthPt == o.widthPt && heightPt == o.heightPt
    is WordInline.Floating -> o is WordInline.Floating && image === o.image && chart === o.chart && diagram === o.diagram &&
        widthPt == o.widthPt && heightPt == o.heightPt && xPt == o.xPt && yPt == o.yPt &&
        hRelative == o.hRelative && vRelative == o.vRelative && hAlign == o.hAlign && vAlign == o.vAlign && behindText == o.behindText && wrap == o.wrap &&
        order == o.order && look == o.look && inCell == o.inCell && (if (drawing == null || o.drawing == null) drawing === o.drawing else drawing.sameAs(o.drawing))
    is WordInline.DrawingObject -> o is WordInline.DrawingObject && widthPt == o.widthPt && heightPt == o.heightPt && drawing.sameAs(o.drawing)
}

private fun WordDrawing.sameAs(o: WordDrawing): Boolean = this === o ||
    sameLists(layers, o.layers) { a, b -> a.shapes === b.shapes && a.xPt == b.xPt && a.yPt == b.yPt && a.box == b.box && sameBlocks(a.blocks, b.blocks) && sameLinks(a.link, b.link) }

private fun sameLinks(a: WordLink?, b: WordLink?): Boolean = a === b ||
    (a != null && b != null && a.index == b.index && a.chain.boxes == b.chain.boxes && sameBlocks(a.chain.blocks, b.chain.blocks))

private inline fun <T> sameLists(a: List<T>, b: List<T>, same: (T, T) -> Boolean): Boolean {
    if (a.size != b.size) return false
    for (i in a.indices) if (!same(a[i], b[i])) return false
    return true
}
