package com.officeviewer.model

import kotlin.math.abs
import kotlin.math.cos
import kotlin.math.sin

/**
 * How a picture in a Word document is shown: what is cut off each side, in parts of the whole picture, and how it is then
 * turned, in degrees clockwise about its middle, and mirrored before that. The sizes of pictures are those before turning.
 */
data class PictureLook(
    val cropLeft: Float = 0f,
    val cropTop: Float = 0f,
    val cropRight: Float = 0f,
    val cropBottom: Float = 0f,
    val rotation: Float = 0f,
    val flipH: Boolean = false,
    val flipV: Boolean = false,
    /** How much further than the picture before turning its room in the text goes, in points; negative where not that far. */
    val roomLeftPt: Float = 0f,
    val roomTopPt: Float = 0f,
    val roomRightPt: Float = 0f,
    val roomBottomPt: Float = 0f,
) {
    /** The width of the room for a picture [widthPt] wide. */
    internal fun roomWidth(widthPt: Float) = widthPt + roomLeftPt + roomRightPt

    internal fun roomHeight(heightPt: Float) = heightPt + roomTopPt + roomBottomPt

    /** This with the room Word gives a picture of [widthPt] by [heightPt]: one more or less on its side has that of one lying there. */
    internal fun withRoom(widthPt: Float, heightPt: Float): PictureLook {
        if (!isOnItsSide(rotation)) return this
        val d = (heightPt - widthPt) / 2
        return copy(roomLeftPt = d, roomTopPt = -d, roomRightPt = d, roomBottomPt = -d)
    }

    /** This with room for all of a picture of [widthPt] by [heightPt], its corners too. */
    internal fun withAllRoom(widthPt: Float, heightPt: Float): PictureLook {
        val a = Math.toRadians(rotation.toDouble())
        val x = ((widthPt * abs(cos(a)) + heightPt * abs(sin(a))).toFloat() - widthPt) / 2
        val y = ((widthPt * abs(sin(a)) + heightPt * abs(cos(a))).toFloat() - heightPt) / 2
        return copy(roomLeftPt = x, roomTopPt = y, roomRightPt = x, roomBottomPt = y)
    }

    /** [wrap], whose outline is that of a picture of [widthPt] by [heightPt] before it is turned, for the room of the turned one. */
    internal fun turn(wrap: TextWrap?, widthPt: Float, heightPt: Float): TextWrap? {
        val outline = wrap?.outline ?: return wrap
        val w = roomWidth(widthPt)
        val h = roomHeight(heightPt)
        if (rotation == 0f || w <= 0f || h <= 0f) return wrap
        val a = Math.toRadians(rotation.toDouble())
        return wrap.copy(
            outline = outline.map { p ->
                val x = (p.x - 0.5f) * widthPt
                val y = (p.y - 0.5f) * heightPt
                WrapPoint(
                    ((x * cos(a) - y * sin(a)).toFloat() + widthPt / 2 + roomLeftPt) / w,
                    ((x * sin(a) + y * cos(a)).toFloat() + heightPt / 2 + roomTopPt) / h,
                )
            },
        )
    }

    companion object {
        /** All of the picture as it is. */
        val PLAIN = PictureLook()

        internal fun isOnItsSide(rotation: Float) = ((rotation % 180 + 180) % 180) in 45f..135f

        internal fun of(e: PictureElement) = PictureLook(e.cropLeft, e.cropTop, e.cropRight, e.cropBottom, e.xf.rotation, e.xf.flipH, e.xf.flipV)
    }
}
