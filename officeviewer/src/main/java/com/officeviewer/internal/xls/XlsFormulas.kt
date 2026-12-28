package com.officeviewer.internal.xls

import com.officeviewer.internal.ole.LE
import com.officeviewer.internal.xlsx.XlsxSheetPatcher

/**
 * Turns the parsed formulas (reverse Polish tokens) of an Excel 97–2003 workbook back into text, as
 * XLSX stores them. What has no equivalent there (other workbooks, macros that are not kept) gives null.
 */
internal class XlsFormulas(
    /** Text of [cch] characters at [start], the flags byte just before it. */
    private val string: (ByteArray, Int, Int) -> String,
    /** Writes references to all of a column or row as such ("A:A"), not as the cells XLS has. */
    private val wholeLines: Boolean = false,
) {
    class Unsupported : Exception()

    /** A defined name: [sheet] is the index of the sheet it belongs to, -1 for the whole workbook. */
    inner class Name(val text: String?, /** The macro it stands for: a function of the VBA project. */ val macro: String?, val sheet: Int, val hidden: Boolean, private val body: ByteArray, private val start: Int, private val length: Int) {
        private var reading = false

        /** What the name stands for; null when it cannot be written. */
        val formula: String? by lazy {
            reading = true
            if (text == null || length == 0) null else text(body, start, length).also { reading = false }
        }

        fun usable(): Boolean = !reading && formula != null
    }

    private class Book(val own: Boolean, val addIn: Boolean) {
        val names = ArrayList<String>()
    }

    /** The workbook's sheets by their place in the file; null for one that is not written. */
    var sheets: List<String?> = emptyList()

    /** The macros go with the formulas, so these can go on using them. */
    var keepsMacros = false
    val names = ArrayList<Name>()
    private val books = ArrayList<Book>()
    private val sheetRefs = ArrayList<Triple<Int, Int, Int>>()

    /** Takes in a record of the workbook that formulas refer to. */
    fun record(type: Int, d: ByteArray) {
        when (type) {
            0x01AE -> LE.u16(d, 2).let { books.add(Book(own = it == 0x0401, addIn = it == 0x3A01)) }
            0x0023 -> books.lastOrNull()?.names?.add(string(d, LE.u8(d, 6), 8))
            0x0017 -> for (i in 0 until LE.u16(d, 0)) {
                val o = 2 + i * 6
                sheetRefs.add(Triple(LE.u16(d, o), LE.i16(d, o + 2), LE.i16(d, o + 4)))
            }
            0x0018 -> {
                val flags = LE.u16(d, 0)
                val cch = LE.u8(d, 3)
                val chars = string(d, cch, 15)
                val text = when {
                    flags and 0x20 != 0 -> BUILT_IN[chars.firstOrNull()?.code]
                    flags and 0x0E != 0 -> null // a macro
                    else -> chars
                }
                val start = 15 + cch * (if (LE.u8(d, 14) and 1 != 0) 2 else 1)
                names.add(Name(text, chars.takeIf { flags and 0x24 == 0x04 }, LE.u16(d, 8) - 1, flags and 1 != 0, d, start, LE.u16(d, 4)))
            }
        }
    }

    /**
     * The formula of [len] bytes at [start]; constants of arrays follow it. Offsets in it count from
     * the cell ([baseRow], [baseCol]).
     */
    fun text(d: ByteArray, start: Int, len: Int, baseRow: Int = 0, baseCol: Int = 0): String? = try {
        read(d, start, start + len, baseRow, baseCol)
    } catch (_: Unsupported) {
        null
    } catch (_: IndexOutOfBoundsException) {
        null
    }

    private fun read(d: ByteArray, start: Int, end: Int, baseRow: Int, baseCol: Int): String {
        if (end > d.size) throw Unsupported()
        val st = ArrayList<String>()
        var p = start
        var extra = end
        var memory = false
        fun pop(): String = st.removeLastOrNull() ?: throw Unsupported()
        fun bin(op: String) {
            val b = pop()
            val a = pop()
            st.add(a + op + b)
        }
        fun args(n: Int): String = (0 until n).map { pop() }.reversed().joinToString(",")
        fun row(rw: Int, col: Int, offsets: Boolean): String {
            val relative = col and 0x8000 != 0
            val row = if (offsets && relative) baseRow + rw.toShort() else rw
            if (row !in 0..0xFFFF) throw Unsupported()
            return (if (relative) "" else "$") + (row + 1)
        }
        fun column(field: Int, offsets: Boolean): String {
            val relative = field and 0x4000 != 0
            val col = if (offsets && relative) baseCol + (field and 0xFF).toByte() else field and 0x3FFF
            if (col !in 0..0xFF) throw Unsupported()
            return (if (relative) "" else "$") + XlsxSheetPatcher.cellRef(0, col).dropLast(1)
        }
        fun cell(at: Int, offsets: Boolean) = column(LE.u16(d, at + 2), offsets) + row(LE.u16(d, at), LE.u16(d, at + 2), offsets)
        fun area(at: Int, offsets: Boolean): String {
            val r1 = LE.u16(d, at)
            val r2 = LE.u16(d, at + 2)
            val c1 = LE.u16(d, at + 4)
            val c2 = LE.u16(d, at + 6)
            return when {
                wholeLines && !offsets && r1 == 0 && r2 == 0xFFFF -> column(c1, false) + ":" + column(c2, false)
                wholeLines && !offsets && c1 and 0xFF == 0 && c2 and 0xFF == 0xFF -> row(r1, c1, false) + ":" + row(r2, c2, false)
                else -> column(c1, offsets) + row(r1, c1, offsets) + ":" + column(c2, offsets) + row(r2, c2, offsets)
            }
        }
        while (p < end) {
            val t = LE.u8(d, p++)
            // Operands come in three classes that only say how the value is used.
            when (if (t >= 0x20) (t and 0x1F) or 0x20 else t) {
                0x03 -> bin("+")
                0x04 -> bin("-")
                0x05 -> bin("*")
                0x06 -> bin("/")
                0x07 -> bin("^")
                0x08 -> bin("&")
                0x09 -> bin("<")
                0x0A -> bin("<=")
                0x0B -> bin("=")
                0x0C -> bin(">=")
                0x0D -> bin(">")
                0x0E -> bin("<>")
                0x0F -> bin(" ")
                0x10 -> bin(",")
                0x11 -> bin(":")
                0x12 -> st.add("+" + pop())
                0x13 -> st.add("-" + pop())
                0x14 -> st.add(pop() + "%")
                0x15 -> st.add("(" + pop() + ")")
                0x16 -> st.add("")
                0x17 -> {
                    val cch = LE.u8(d, p)
                    st.add(quoted(string(d, cch, p + 2)))
                    p += 2 + cch * (if (LE.u8(d, p + 1) and 1 != 0) 2 else 1)
                }
                0x19 -> {
                    val a = LE.u8(d, p)
                    if (a and 0x04 != 0) p += (LE.u16(d, p + 1) + 1) * 2 // CHOOSE's jump table
                    if (a and 0x10 != 0) st.add("SUM(${pop()})")
                    p += 3
                }
                0x1C -> st.add(errorText(LE.u8(d, p++)))
                0x1D -> st.add(if (LE.u8(d, p++) != 0) "TRUE" else "FALSE")
                0x1E -> {
                    st.add(LE.u16(d, p).toString())
                    p += 2
                }
                0x1F -> {
                    st.add(number(LE.f64(d, p)))
                    p += 8
                }
                0x20 -> {
                    if (memory) throw Unsupported()
                    p += 7
                    val cols = LE.u8(d, extra) + 1
                    val rows = LE.u16(d, extra + 1) + 1
                    extra += 3
                    st.add(
                        (0 until rows).joinToString(";", "{", "}") {
                            (0 until cols).joinToString(",") {
                                if (extra + 9 > d.size && LE.u8(d, extra) != 2) throw Unsupported()
                                val kind = LE.u8(d, extra++)
                                if (kind == 2) {
                                    val cch = LE.u16(d, extra)
                                    val wide = LE.u8(d, extra + 2) and 1 != 0
                                    quoted(string(d, cch, extra + 3)).also { extra += 3 + cch * (if (wide) 2 else 1) }
                                } else {
                                    val at = extra
                                    extra += 8
                                    when (kind) {
                                        1 -> number(LE.f64(d, at))
                                        4 -> if (LE.u8(d, at) != 0) "TRUE" else "FALSE"
                                        16 -> errorText(LE.u8(d, at))
                                        else -> throw Unsupported()
                                    }
                                }
                            }
                        },
                    )
                }
                0x21 -> {
                    val (name, n) = FUNCTIONS[LE.u16(d, p)] ?: throw Unsupported()
                    if (n < 0) throw Unsupported()
                    p += 2
                    st.add("$name(${args(n)})")
                }
                0x22 -> {
                    val n = LE.u8(d, p) and 0x7F
                    val f = LE.u16(d, p + 1) and 0x7FFF
                    p += 3
                    if (f == 255) {
                        val list = args(n - 1)
                        val name = pop()
                        if (keepsMacros && names.any { it.macro == name }) {
                            st.add("$name($list)")
                            continue
                        }
                        val known = name in ADD_IN || name in EXCEL_2007 || name.startsWith(NEWER)
                        if (!known) throw Unsupported()
                        st.add("${name.removePrefix(NEWER).takeIf { it in EXCEL_2007 } ?: name}($list)")
                    } else {
                        st.add("${(FUNCTIONS[f] ?: throw Unsupported()).first}(${args(n)})")
                    }
                }
                0x23 -> {
                    st.add(name(names.getOrNull(LE.u16(d, p) - 1)))
                    p += 4
                }
                0x24, 0x2C -> {
                    st.add(cell(p, offsets = t and 0x0F == 0x0C))
                    p += 4
                }
                0x25, 0x2D -> {
                    st.add(area(p, offsets = t and 0x0F == 0x0D))
                    p += 8
                }
                // Where Excel keeps the result of the reference that follows.
                0x26, 0x27, 0x28 -> {
                    memory = true
                    p += 6
                }
                0x29 -> p += 2
                0x2A -> {
                    st.add(REF_ERROR)
                    p += 4
                }
                0x2B -> {
                    st.add(REF_ERROR)
                    p += 8
                }
                0x39 -> {
                    val (book, first, _) = sheetRefs.getOrNull(LE.u16(d, p)) ?: throw Unsupported()
                    val b = books.getOrNull(book) ?: throw Unsupported()
                    val i = LE.u16(d, p + 2) - 1
                    p += 6
                    st.add(
                        when {
                            b.addIn -> b.names.getOrNull(i)?.uppercase()?.takeIf { it in ADD_IN || it in EXCEL_2007 } ?: throw Unsupported()
                            b.own -> (if (first >= 0) sheet(first, first) else "") + name(names.getOrNull(i))
                            else -> throw Unsupported()
                        },
                    )
                }
                0x3A -> {
                    st.add(sheetOf(LE.u16(d, p)) + cell(p + 2, false))
                    p += 6
                }
                0x3B -> {
                    st.add(sheetOf(LE.u16(d, p)) + area(p + 2, false))
                    p += 10
                }
                0x3C -> {
                    st.add(REF_ERROR)
                    p += 6
                }
                0x3D -> {
                    st.add(REF_ERROR)
                    p += 10
                }
                else -> throw Unsupported()
            }
        }
        return st.singleOrNull() ?: throw Unsupported()
    }

    private fun name(n: Name?): String {
        if (keepsMacros) n?.macro?.let { return it }
        val text = n?.text ?: throw Unsupported()
        if (!text.startsWith(NEWER) && !n.usable()) throw Unsupported()
        return text
    }

    private fun sheetOf(ref: Int): String {
        val (book, first, last) = sheetRefs.getOrNull(ref) ?: throw Unsupported()
        if (books.getOrNull(book)?.own != true) throw Unsupported()
        return sheet(first, last)
    }

    private fun sheet(first: Int, last: Int): String {
        val a = sheets.getOrNull(first) ?: throw Unsupported()
        val b = sheets.getOrNull(last) ?: throw Unsupported()
        return "'" + (if (first == last) a else "$a:$b").replace("'", "''") + "'!"
    }

    companion object {
        private const val REF_ERROR = "#REF!"

        /** What Excel puts before the names of functions newer than the file format. */
        private const val NEWER = "_xlfn."

        private val BUILT_IN = mapOf(6 to "_xlnm.Print_Area", 7 to "_xlnm.Print_Titles")

        fun errorText(code: Int) = when (code) {
            0x00 -> "#NULL!"
            0x07 -> "#DIV/0!"
            0x0F -> "#VALUE!"
            0x17 -> REF_ERROR
            0x1D -> "#NAME?"
            0x24 -> "#NUM!"
            else -> "#N/A"
        }

        private fun quoted(s: String) = "\"" + s.replace("\"", "\"\"") + "\""

        /** [v] as a formula or a cell's value holds it. */
        fun number(v: Double): String {
            if (v.isNaN() || v.isInfinite()) throw Unsupported()
            return if (v == Math.rint(v) && kotlin.math.abs(v) < 1e15) v.toLong().toString() else v.toString()
        }

        private val EXCEL_2007 = setOf("IFERROR", "SUMIFS", "COUNTIFS", "AVERAGEIF", "AVERAGEIFS")

        /** Functions of the Analysis ToolPak, which are built in from Excel 2007 on. */
        private val ADD_IN = (
            "ACCRINT ACCRINTM AMORDEGRC AMORLINC BESSELI BESSELJ BESSELK BESSELY BIN2DEC BIN2HEX BIN2OCT COMPLEX CONVERT COUPDAYBS " +
                "COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD CUMIPMT CUMPRINC DEC2BIN DEC2HEX DEC2OCT DELTA DISC DOLLARDE DOLLARFR " +
                "DURATION EDATE EFFECT EOMONTH ERF ERFC FACTDOUBLE FVSCHEDULE GCD GESTEP HEX2BIN HEX2DEC HEX2OCT IMABS IMAGINARY " +
                "IMARGUMENT IMCONJUGATE IMCOS IMDIV IMEXP IMLN IMLOG10 IMLOG2 IMPOWER IMPRODUCT IMREAL IMSIN IMSQRT IMSUB IMSUM " +
                "INTRATE ISEVEN ISODD LCM MDURATION MROUND MULTINOMIAL NETWORKDAYS NOMINAL OCT2BIN OCT2DEC OCT2HEX ODDFPRICE " +
                "ODDFYIELD ODDLPRICE ODDLYIELD PRICE PRICEDISC PRICEMAT QUOTIENT RANDBETWEEN RECEIVED SERIESSUM SQRTPI TBILLEQ " +
                "TBILLPRICE TBILLYIELD WEEKNUM WORKDAY XIRR XNPV YEARFRAC YIELD YIELDDISC YIELDMAT"
            ).split(' ').toSet()

        /** Built-in functions by their number, with how many arguments one takes when that never varies, else -1. */
        private val FUNCTIONS: Map<Int, Pair<String, Int>> = (
            "0:COUNT:-1 1:IF:-1 2:ISNA:1 3:ISERROR:1 4:SUM:-1 5:AVERAGE:-1 6:MIN:-1 7:MAX:-1 8:ROW:-1 9:COLUMN:-1 10:NA:0 11:NPV:-1 " +
                "12:STDEV:-1 13:DOLLAR:-1 14:FIXED:-1 15:SIN:1 16:COS:1 17:TAN:1 18:ATAN:1 19:PI:0 20:SQRT:1 21:EXP:1 22:LN:1 " +
                "23:LOG10:1 24:ABS:1 25:INT:1 26:SIGN:1 27:ROUND:2 28:LOOKUP:-1 29:INDEX:-1 30:REPT:2 31:MID:3 32:LEN:1 33:VALUE:1 " +
                "34:TRUE:0 35:FALSE:0 36:AND:-1 37:OR:-1 38:NOT:1 39:MOD:2 40:DCOUNT:3 41:DSUM:3 42:DAVERAGE:3 43:DMIN:3 44:DMAX:3 " +
                "45:DSTDEV:3 46:VAR:-1 47:DVAR:3 48:TEXT:2 49:LINEST:-1 50:TREND:-1 51:LOGEST:-1 52:GROWTH:-1 56:PV:-1 57:FV:-1 " +
                "58:NPER:-1 59:PMT:-1 60:RATE:-1 61:MIRR:3 62:IRR:-1 63:RAND:0 64:MATCH:-1 65:DATE:3 66:TIME:3 67:DAY:1 68:MONTH:1 " +
                "69:YEAR:1 70:WEEKDAY:-1 71:HOUR:1 72:MINUTE:1 73:SECOND:1 74:NOW:0 75:AREAS:1 76:ROWS:1 77:COLUMNS:1 78:OFFSET:-1 " +
                "82:SEARCH:-1 83:TRANSPOSE:1 86:TYPE:1 97:ATAN2:2 98:ASIN:1 99:ACOS:1 100:CHOOSE:-1 101:HLOOKUP:-1 102:VLOOKUP:-1 " +
                "105:ISREF:1 109:LOG:-1 111:CHAR:1 112:LOWER:1 113:UPPER:1 114:PROPER:1 115:LEFT:-1 116:RIGHT:-1 117:EXACT:2 118:TRIM:1 " +
                "119:REPLACE:4 120:SUBSTITUTE:-1 121:CODE:1 124:FIND:-1 125:CELL:-1 126:ISERR:1 127:ISTEXT:1 128:ISNUMBER:1 " +
                "129:ISBLANK:1 130:T:1 131:N:1 140:DATEVALUE:1 141:TIMEVALUE:1 142:SLN:3 143:SYD:4 144:DDB:-1 148:INDIRECT:-1 " +
                "162:CLEAN:1 163:MDETERM:1 164:MINVERSE:1 165:MMULT:2 167:IPMT:-1 168:PPMT:-1 169:COUNTA:-1 183:PRODUCT:-1 184:FACT:1 " +
                "189:DPRODUCT:3 190:ISNONTEXT:1 193:STDEVP:-1 194:VARP:-1 195:DSTDEVP:3 196:DVARP:3 197:TRUNC:-1 198:ISLOGICAL:1 " +
                "199:DCOUNTA:3 204:USDOLLAR:-1 205:FINDB:-1 206:SEARCHB:-1 207:REPLACEB:4 208:LEFTB:-1 209:RIGHTB:-1 210:MIDB:3 " +
                "211:LENB:1 212:ROUNDUP:2 213:ROUNDDOWN:2 214:ASC:1 215:DBCS:1 216:RANK:-1 219:ADDRESS:-1 220:DAYS360:-1 221:TODAY:0 " +
                "222:VDB:-1 227:MEDIAN:-1 228:SUMPRODUCT:-1 229:SINH:1 230:COSH:1 231:TANH:1 232:ASINH:1 233:ACOSH:1 234:ATANH:1 " +
                "235:DGET:3 244:INFO:1 247:DB:-1 252:FREQUENCY:2 261:ERROR.TYPE:1 269:AVEDEV:-1 270:BETADIST:-1 271:GAMMALN:1 " +
                "272:BETAINV:-1 273:BINOMDIST:4 274:CHIDIST:2 275:CHIINV:2 276:COMBIN:2 277:CONFIDENCE:3 278:CRITBINOM:3 279:EVEN:1 " +
                "280:EXPONDIST:3 281:FDIST:3 282:FINV:3 283:FISHER:1 284:FISHERINV:1 285:FLOOR:2 286:GAMMADIST:4 287:GAMMAINV:3 " +
                "288:CEILING:2 289:HYPGEOMDIST:4 290:LOGNORMDIST:3 291:LOGINV:3 292:NEGBINOMDIST:3 293:NORMDIST:4 294:NORMSDIST:1 " +
                "295:NORMINV:3 296:NORMSINV:1 297:STANDARDIZE:3 298:ODD:1 299:PERMUT:2 300:POISSON:3 301:TDIST:3 302:WEIBULL:4 " +
                "303:SUMXMY2:2 304:SUMX2MY2:2 305:SUMX2PY2:2 306:CHITEST:2 307:CORREL:2 308:COVAR:2 309:FORECAST:3 310:FTEST:2 " +
                "311:INTERCEPT:2 312:PEARSON:2 313:RSQ:2 314:STEYX:2 315:SLOPE:2 316:TTEST:4 317:PROB:-1 318:DEVSQ:-1 319:GEOMEAN:-1 " +
                "320:HARMEAN:-1 321:SUMSQ:-1 322:KURT:-1 323:SKEW:-1 324:ZTEST:-1 325:LARGE:2 326:SMALL:2 327:QUARTILE:2 " +
                "328:PERCENTILE:2 329:PERCENTRANK:-1 330:MODE:-1 331:TRIMMEAN:2 332:TINV:2 336:CONCATENATE:-1 337:POWER:2 342:RADIANS:1 " +
                "343:DEGREES:1 344:SUBTOTAL:-1 345:SUMIF:-1 346:COUNTIF:2 347:COUNTBLANK:1 350:ISPMT:4 351:DATEDIF:3 354:ROMAN:-1 " +
                "358:GETPIVOTDATA:-1 359:HYPERLINK:-1 360:PHONETIC:1 361:AVERAGEA:-1 362:MAXA:-1 363:MINA:-1 364:STDEVPA:-1 " +
                "365:VARPA:-1 366:STDEVA:-1 367:VARA:-1"
            ).split(' ').associate { f ->
            val (n, name, args) = f.split(':')
            n.toInt() to (name to args.toInt())
        }
    }
}
