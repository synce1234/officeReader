package com.officeviewer.internal

import java.math.BigDecimal
import java.math.RoundingMode
import kotlin.math.abs
import kotlin.math.floor
import kotlin.math.log10
import kotlin.math.pow
import kotlin.math.roundToLong

/** Formats cell values with Excel number format codes. */
internal object NumberFormatter {

    class Result(val text: String, val color: Int?)

    fun builtin(id: Int): String? = BUILTIN[id]

    private val BUILTIN = mapOf(
        0 to "General", 1 to "0", 2 to "0.00", 3 to "#,##0", 4 to "#,##0.00",
        5 to "\$#,##0_);(\$#,##0)", 6 to "\$#,##0_);[Red](\$#,##0)",
        7 to "\$#,##0.00_);(\$#,##0.00)", 8 to "\$#,##0.00_);[Red](\$#,##0.00)",
        9 to "0%", 10 to "0.00%", 11 to "0.00E+00", 12 to "# ?/?", 13 to "# ??/??",
        14 to "m/d/yyyy", 15 to "d-mmm-yy", 16 to "d-mmm", 17 to "mmm-yy", 18 to "h:mm AM/PM",
        19 to "h:mm:ss AM/PM", 20 to "h:mm", 21 to "h:mm:ss", 22 to "m/d/yyyy h:mm",
        37 to "#,##0 ;(#,##0)", 38 to "#,##0 ;[Red](#,##0)", 39 to "#,##0.00;(#,##0.00)",
        40 to "#,##0.00;[Red](#,##0.00)",
        41 to "_(* #,##0_);_(* (#,##0);_(* \"-\"_);_(@_)",
        42 to "_(\"\$\"* #,##0_);_(\"\$\"* (#,##0);_(\"\$\"* \"-\"_);_(@_)",
        43 to "_(* #,##0.00_);_(* (#,##0.00);_(* \"-\"??_);_(@_)",
        44 to "_(\"\$\"* #,##0.00_);_(\"\$\"* (#,##0.00);_(\"\$\"* \"-\"??_);_(@_)",
        45 to "mm:ss", 46 to "[h]:mm:ss", 47 to "mm:ss.0", 48 to "##0.0E+0", 49 to "@",
    )

    private val COLORS = mapOf(
        "black" to 0xFF000000.toInt(), "white" to 0xFFFFFFFF.toInt(), "red" to 0xFFFF0000.toInt(),
        "green" to 0xFF00FF00.toInt(), "blue" to 0xFF0000FF.toInt(), "yellow" to 0xFFFFFF00.toInt(),
        "magenta" to 0xFFFF00FF.toInt(), "cyan" to 0xFF00FFFF.toInt(),
    )

    /** Applies the text section (4th, or a lone section containing @) to a string value. */
    fun formatText(text: String, fmt: String?): String {
        if (fmt == null) return text
        val sections = splitSections(fmt)
        val sec = when {
            sections.size >= 4 -> sections[3]
            sections.size == 1 && sections[0].contains('@') -> sections[0]
            else -> return text
        }
        return renderLiteral(stripBrackets(sec).first, text)
    }

    fun format(value: Double, fmt0: String?, date1904: Boolean = false): Result {
        val fmt = fmt0?.takeIf { it.isNotBlank() } ?: "General"
        if (value.isNaN() || value.isInfinite()) return Result("#NUM!", null)
        val sections = splitSections(fmt)

        // Pick the section: explicit conditions, else positive;negative;zero.
        val section: String
        var v = value
        var addMinus = false
        val conds = sections.map { parseCondition(it) }
        if (conds.any { it != null }) {
            val idx = sections.indices.firstOrNull { i -> conds[i]?.let { test(it, value) } ?: false }
                ?: sections.indices.firstOrNull { conds[it] == null } ?: 0
            section = sections[idx]
            if (value < 0 && conds[idx] == null) addMinus = true
            v = abs(value)
        } else {
            when {
                value < 0 && sections.size >= 2 -> { section = sections[1]; v = -value }
                value == 0.0 && sections.size >= 3 -> section = sections[2]
                else -> {
                    section = sections[0]
                    if (value < 0) { addMinus = true; v = -value }
                }
            }
        }
        val (body, color, elapsed) = stripBrackets(section)
        val text = when {
            body.trim().equals("General", true) -> general(v)
            isDate(body) || elapsed -> formatDate(v, body, date1904)
            else -> formatNumber(v, body)
        }
        val minus = addMinus && text.any { it in '1'..'9' }
        return Result(if (minus) "-$text" else text, color)
    }

    fun isDateFormat(fmt: String?): Boolean {
        fmt ?: return false
        val first = splitSections(fmt).firstOrNull() ?: return false
        val (body, _, elapsed) = stripBrackets(first)
        return elapsed || isDate(body)
    }

    // ------------------------------------------------------------------ parsing helpers

    private fun splitSections(fmt: String): List<String> {
        val out = ArrayList<String>()
        val sb = StringBuilder()
        var inQuote = false
        var inBracket = false
        var i = 0
        while (i < fmt.length) {
            val c = fmt[i]
            when {
                c == '"' -> { inQuote = !inQuote; sb.append(c) }
                inQuote -> sb.append(c)
                c == '\\' && i + 1 < fmt.length -> { sb.append(c).append(fmt[i + 1]); i++ }
                c == '[' -> { inBracket = true; sb.append(c) }
                c == ']' -> { inBracket = false; sb.append(c) }
                c == ';' && !inBracket -> { out.add(sb.toString()); sb.clear() }
                else -> sb.append(c)
            }
            i++
        }
        out.add(sb.toString())
        return out
    }

    private class Cond(val op: String, val v: Double)

    private fun parseCondition(sec: String): Cond? {
        val m = Regex("\\[(<=|>=|<>|<|>|=)(-?[0-9.]+)]").find(sec) ?: return null
        return Cond(m.groupValues[1], m.groupValues[2].toDoubleOrNull() ?: return null)
    }

    private fun test(c: Cond, v: Double) = when (c.op) {
        "<" -> v < c.v
        "<=" -> v <= c.v
        ">" -> v > c.v
        ">=" -> v >= c.v
        "=" -> v == c.v
        "<>" -> v != c.v
        else -> false
    }

    /** Removes [..] parts; returns the body, the color, and whether an elapsed-time bracket was present. */
    private fun stripBrackets(sec: String): Triple<String, Int?, Boolean> {
        val sb = StringBuilder()
        var color: Int? = null
        var elapsed = false
        var i = 0
        var inQuote = false
        while (i < sec.length) {
            val c = sec[i]
            if (c == '"') inQuote = !inQuote
            if (!inQuote && c == '[') {
                val end = sec.indexOf(']', i)
                if (end < 0) break
                val inner = sec.substring(i + 1, end)
                val low = inner.lowercase()
                when {
                    COLORS.containsKey(low) -> color = COLORS[low]
                    low.startsWith("color") -> low.removePrefix("color").toIntOrNull()?.let { color = Colors.indexed(it + 7) }
                    low.matches(Regex("h+|m+|s+")) -> { elapsed = true; sb.append('[').append(inner).append(']') }
                    inner.startsWith("$") -> {
                        val sym = inner.substring(1).substringBefore('-')
                        if (sym.isNotEmpty()) sb.append('"').append(sym).append('"')
                    }
                }
                i = end + 1
                continue
            }
            sb.append(c)
            i++
        }
        return Triple(sb.toString(), color, elapsed)
    }

    private fun isDate(body: String): Boolean {
        var inQuote = false
        var i = 0
        while (i < body.length) {
            val c = body[i]
            when {
                c == '"' -> inQuote = !inQuote
                inQuote -> {}
                c == '\\' || c == '_' || c == '*' -> i++
                c.lowercaseChar() in "ydhsm" -> return true
                c == '0' || c == '#' || c == '?' -> return false
            }
            i++
        }
        return false
    }

    // ------------------------------------------------------------------ general

    fun general(v: Double): String {
        if (v == 0.0) return "0"
        val a = abs(v)
        if (a >= 1e11 || a < 1e-9) {
            var exp = floor(log10(a)).toInt()
            var mant = BigDecimal(v / 10.0.pow(exp)).setScale(5, RoundingMode.HALF_UP)
            if (mant.abs() >= BigDecimal.TEN) {
                exp += 1
                mant = BigDecimal(v / 10.0.pow(exp)).setScale(5, RoundingMode.HALF_UP)
            }
            val m = mant.stripTrailingZeros().toPlainString()
            return m + "E" + (if (exp < 0) "-" else "+") + abs(exp).toString().padStart(2, '0')
        }
        val intDigits = if (a >= 1) floor(log10(a)).toInt() + 1 else 1
        val scale = (10 - intDigits).coerceAtLeast(0)
        return BigDecimal(v).setScale(scale, RoundingMode.HALF_UP).stripTrailingZeros().toPlainString()
    }

    // ------------------------------------------------------------------ numbers

    private fun renderLiteral(body: String, text: String): String {
        val sb = StringBuilder()
        var i = 0
        while (i < body.length) {
            when (val c = body[i]) {
                '"' -> {
                    val end = body.indexOf('"', i + 1).let { if (it < 0) body.length else it }
                    sb.append(body, i + 1, end)
                    i = end
                }
                '\\' -> { if (i + 1 < body.length) sb.append(body[i + 1]); i++ }
                '_' -> { sb.append(' '); i++ }
                '*' -> i++
                '@' -> sb.append(text)
                else -> sb.append(c)
            }
            i++
        }
        return sb.toString()
    }

    private fun formatNumber(value: Double, body: String): String {
        var v = value
        val pattern = StringBuilder()
        val prefix = StringBuilder()
        val suffix = StringBuilder()
        var seenNumber = false
        var inNumber = false
        var percent = 0
        fun lit(s: CharSequence) {
            inNumber = false
            if (seenNumber) suffix.append(s) else prefix.append(s)
        }
        var i = 0
        while (i < body.length) {
            val c = body[i]
            when {
                c == '"' -> {
                    val end = body.indexOf('"', i + 1).let { if (it < 0) body.length else it }
                    lit(body.substring(i + 1, end))
                    i = end
                }
                c == '\\' -> { if (i + 1 < body.length) lit(body[i + 1].toString()); i++ }
                c == '_' -> { lit(" "); i++ }
                c == '*' -> i++
                c == '%' -> { percent++; lit("%") }
                c in "0#?.," || (c == '/' && inNumber) -> {
                    if (!seenNumber || inNumber) {
                        pattern.append(c)
                        seenNumber = true
                        inNumber = true
                    } else {
                        suffix.append(c)
                    }
                }
                (c == 'E' || c == 'e') && inNumber && i + 1 < body.length && (body[i + 1] == '+' || body[i + 1] == '-') -> {
                    pattern.append(c).append(body[i + 1])
                    i++
                    while (i + 1 < body.length && body[i + 1] in "0#?") { pattern.append(body[i + 1]); i++ }
                }
                c == ' ' && inNumber && !pattern.contains('/') && body.indexOf('/', i) > i -> pattern.append(' ')
                c == '@' -> {}
                else -> lit(c.toString())
            }
            i++
        }
        repeat(percent) { v *= 100 }
        val p = pattern.toString()
        if (p.isEmpty()) return prefix.toString() + suffix
        val num = when {
            p.contains('/') -> fraction(v, p)
            p.contains('E') || p.contains('e') -> scientific(v, p)
            else -> fixed(v, p)
        }
        return prefix.toString() + num + suffix
    }

    private fun fixed(v0: Double, p0: String): String {
        var v = v0
        var p = p0
        while (p.endsWith(",")) { v /= 1000; p = p.dropLast(1) }
        val dot = p.indexOf('.')
        val intPart = if (dot >= 0) p.substring(0, dot) else p
        val decPart = if (dot >= 0) p.substring(dot + 1).replace(",", "") else ""
        val thousands = intPart.contains(',')
        val minInt = intPart.count { it == '0' }
        val decimals = decPart.length
        val minDec = decPart.trimEnd('#', '?').length
        val bd = BigDecimal(v).setScale(decimals, RoundingMode.HALF_UP)
        val plain = bd.abs().toPlainString()
        var ip = plain.substringBefore('.')
        var dp = if (plain.contains('.')) plain.substringAfter('.') else ""
        if (ip == "0" && minInt == 0) ip = ""
        if (ip.length < minInt) ip = ip.padStart(minInt, '0')
        if (thousands && ip.length > 3) {
            val sb = StringBuilder()
            for ((k, ch) in ip.withIndex()) {
                if (k > 0 && (ip.length - k) % 3 == 0) sb.append(',')
                sb.append(ch)
            }
            ip = sb.toString()
        }
        var keep = dp.length
        while (keep > minDec && dp[keep - 1] == '0') keep--
        val pad = decPart.substring(keep.coerceAtMost(decPart.length)).count { it == '?' }
        dp = dp.substring(0, keep) + " ".repeat(pad)
        val intPad = intPart.count { it == '?' } - ip.length
        if (intPad > 0) ip = " ".repeat(intPad) + ip
        val sign = if (bd.signum() < 0) "-" else ""
        return sign + ip + if (dot >= 0 && dp.isNotEmpty()) ".$dp" else if (dot >= 0 && decimals == 0) "." else ""
    }

    private fun scientific(v: Double, p: String): String {
        val eIdx = p.indexOfFirst { it == 'E' || it == 'e' }
        val mantPat = p.substring(0, eIdx)
        val expDigits = p.substring(eIdx + 2).length.coerceAtLeast(1)
        val plusSign = p.getOrNull(eIdx + 1) == '+'
        val intDigits = mantPat.substringBefore('.').count { it in "0#?" }.coerceAtLeast(1)
        fun exp(e: Int) = "E" + (if (e < 0) "-" else if (plusSign) "+" else "") + abs(e).toString().padStart(expDigits, '0')
        if (v == 0.0) return fixed(0.0, mantPat) + exp(0)
        var e = floor(log10(abs(v))).toInt()
        if (intDigits > 1) e = Math.floorDiv(e, intDigits) * intDigits
        var m = fixed(v / 10.0.pow(e), mantPat)
        if (intDigits == 1 && m.trimStart('-').substringBefore('.').length > 1) {
            e += 1
            m = fixed(v / 10.0.pow(e), mantPat)
        }
        return m + exp(e)
    }

    private fun fraction(v: Double, p: String): String {
        val slash = p.indexOf('/')
        val denomPat = p.substring(slash + 1).trim()
        val left = p.substring(0, slash).trim()
        val hasWhole = left.contains(' ')
        val whole = if (hasWhole) floor(v).toLong() else 0L
        val frac = v - whole
        val fixedDen = denomPat.toIntOrNull()
        var bestN = 0L
        var bestD = 1L
        if (fixedDen != null && fixedDen > 0) {
            bestD = fixedDen.toLong()
            bestN = (frac * fixedDen).roundToLong()
        } else {
            val maxD = 10.0.pow(denomPat.length.coerceIn(1, 4)).toLong() - 1
            var bestErr = Double.MAX_VALUE
            for (d in 1..maxD) {
                val n = (frac * d).roundToLong()
                val err = abs(frac - n.toDouble() / d)
                if (err < bestErr - 1e-12) { bestErr = err; bestN = n; bestD = d }
            }
        }
        if (!hasWhole) return "$bestN/$bestD"
        if (bestN == 0L) return whole.toString()
        return (if (whole != 0L) "$whole " else "") + "$bestN/$bestD"
    }

    // ------------------------------------------------------------------ dates

    /** Civil date (year, month, day) from days since 1970-01-01. */
    private fun civil(days: Long): IntArray {
        val z = days + 719468
        val era = Math.floorDiv(z, 146097L)
        val doe = z - era * 146097
        val yoe = (doe - doe / 1460 + doe / 36524 - doe / 146096) / 365
        val y = yoe + era * 400
        val doy = doe - (365 * yoe + yoe / 4 - yoe / 100)
        val mp = (5 * doy + 2) / 153
        val d = (doy - (153 * mp + 2) / 5 + 1).toInt()
        val m = (if (mp < 10) mp + 3 else mp - 9).toInt()
        return intArrayOf((if (m <= 2) y + 1 else y).toInt(), m, d)
    }

    private val MONTHS = arrayOf(
        "January", "February", "March", "April", "May", "June",
        "July", "August", "September", "October", "November", "December",
    )
    private val DAYS = arrayOf("Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday")

    fun formatDate(serial: Double, body: String, date1904: Boolean): String {
        var dayPart = floor(serial).toLong()
        var totalMs = ((serial - dayPart) * 86400000.0).roundToLong()
        if (totalMs >= 86400000L) { dayPart += 1; totalMs -= 86400000L }

        val year: Int
        val month: Int
        val day: Int
        val weekday: Int
        if (!date1904 && dayPart == 60L) {
            // Excel's fictitious 1900-02-29.
            year = 1900; month = 2; day = 29; weekday = 3
        } else {
            val epochDays = when {
                date1904 -> dayPart - 24107L // serial 0 = 1904-01-01
                dayPart < 60 -> dayPart - 25568L // serial 1 = 1900-01-01
                else -> dayPart - 25569L // serial 61 = 1900-03-01
            }
            val ymd = civil(epochDays)
            year = ymd[0]; month = ymd[1]; day = ymd[2]
            weekday = Math.floorMod(epochDays + 4, 7L).toInt()
        }
        val hours = (totalMs / 3600000).toInt()
        val minutes = ((totalMs / 60000) % 60).toInt()
        val secondsMs = totalMs % 60000

        val hasAmPm = body.contains("AM/PM", true) || body.contains("A/P", true)
        val tokens = tokenizeDate(body)
        val sb = StringBuilder()
        for ((ti, t) in tokens.withIndex()) {
            val low = t.lowercase()
            when {
                t.startsWith("\u0000") -> sb.append(t.substring(1))
                low.startsWith("[h") -> sb.append((serial * 24).toLong().toString().padStart(low.length - 2, '0'))
                low.startsWith("[m") -> sb.append((serial * 1440).toLong().toString().padStart(low.length - 2, '0'))
                low.startsWith("[s") -> sb.append((serial * 86400).toLong().toString().padStart(low.length - 2, '0'))
                low.startsWith("y") -> sb.append(if (low.length <= 2) (year % 100).toString().padStart(2, '0') else year.toString())
                low.startsWith("m") && isMinute(tokens, ti) ->
                    sb.append(if (low.length >= 2) minutes.toString().padStart(2, '0') else minutes.toString())
                low.startsWith("m") -> sb.append(
                    when (low.length) {
                        1 -> month.toString()
                        2 -> month.toString().padStart(2, '0')
                        3 -> MONTHS[month - 1].substring(0, 3)
                        5 -> MONTHS[month - 1].substring(0, 1)
                        else -> MONTHS[month - 1]
                    },
                )
                low.startsWith("d") -> sb.append(
                    when (low.length) {
                        1 -> day.toString()
                        2 -> day.toString().padStart(2, '0')
                        3 -> DAYS[weekday].substring(0, 3)
                        else -> DAYS[weekday]
                    },
                )
                low.startsWith("h") -> {
                    val h = if (hasAmPm) (if (hours % 12 == 0) 12 else hours % 12) else hours
                    sb.append(if (low.length >= 2) h.toString().padStart(2, '0') else h.toString())
                }
                low.startsWith("s") -> {
                    val decimals = if (low.contains('.')) low.substringAfter('.').length else 0
                    val secs = secondsMs / 1000
                    sb.append(secs.toString().padStart(if (low.substringBefore('.').length >= 2) 2 else 1, '0'))
                    if (decimals > 0) {
                        sb.append('.').append((secondsMs % 1000).toString().padStart(3, '0').substring(0, decimals.coerceAtMost(3)))
                    }
                }
                low == "am/pm" -> sb.append(if (hours < 12) "AM" else "PM")
                low == "a/p" -> sb.append(if (hours < 12) "A" else "P")
                else -> sb.append(t)
            }
        }
        return sb.toString()
    }

    /** "m" means minutes right after an hour token or right before a seconds token. */
    private fun isMinute(tokens: List<String>, i: Int): Boolean {
        for (j in i - 1 downTo 0) {
            val t = tokens[j].lowercase()
            if (t.startsWith("\u0000")) continue
            if (t.startsWith("h") || t.startsWith("[h")) return true
            break
        }
        for (j in i + 1 until tokens.size) {
            val t = tokens[j].lowercase()
            if (t.startsWith("\u0000")) continue
            if (t.startsWith("s") || t.startsWith("[s")) return true
            break
        }
        return false
    }

    /** Splits a date format into tokens; literals are prefixed with \u0000. */
    private fun tokenizeDate(body: String): List<String> {
        val out = ArrayList<String>()
        var i = 0
        while (i < body.length) {
            val c = body[i]
            val low = c.lowercaseChar()
            when {
                c == '"' -> {
                    val end = body.indexOf('"', i + 1).let { if (it < 0) body.length else it }
                    out.add("\u0000" + body.substring(i + 1, end))
                    i = end + 1
                }
                c == '\\' -> { if (i + 1 < body.length) out.add("\u0000" + body[i + 1]); i += 2 }
                c == '_' -> { out.add("\u0000 "); i += 2 }
                c == '*' -> i += 2
                c == '[' -> {
                    val end = body.indexOf(']', i).let { if (it < 0) body.length - 1 else it }
                    out.add(body.substring(i, end + 1))
                    i = end + 1
                }
                body.regionMatches(i, "AM/PM", 0, 5, true) -> { out.add("AM/PM"); i += 5 }
                body.regionMatches(i, "A/P", 0, 3, true) -> { out.add("A/P"); i += 3 }
                low in "ymdhs" -> {
                    var j = i
                    while (j < body.length && body[j].lowercaseChar() == low) j++
                    if (low == 's' && j < body.length && body[j] == '.') {
                        j++
                        while (j < body.length && body[j] == '0') j++
                    }
                    out.add(body.substring(i, j))
                    i = j
                }
                else -> { out.add("\u0000" + c); i++ }
            }
        }
        return out
    }
}
