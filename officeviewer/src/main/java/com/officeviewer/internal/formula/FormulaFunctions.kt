package com.officeviewer.internal.formula

import com.officeviewer.internal.NumberFormatter
import com.officeviewer.internal.SheetBuilder
import com.officeviewer.internal.formula.FormulaError.CALC
import com.officeviewer.internal.formula.FormulaError.DIV0
import com.officeviewer.internal.formula.FormulaError.NA
import com.officeviewer.internal.formula.FormulaError.NUM
import com.officeviewer.internal.formula.FormulaError.REF
import com.officeviewer.internal.formula.FormulaError.VALUE
import java.math.BigDecimal
import java.math.MathContext
import java.math.RoundingMode
import kotlin.math.abs
import kotlin.math.acosh
import kotlin.math.asinh
import kotlin.math.atanh
import kotlin.math.ceil
import kotlin.math.floor
import kotlin.math.max
import kotlin.math.min
import kotlin.math.pow
import kotlin.math.sqrt
import kotlin.math.truncate
import kotlin.random.Random

/** Excel's functions, as far as they are supported. */
internal object FormulaFunctions {
    private const val MANY = 255

    /** Functions of single values, which take arrays cell by cell. */
    private val SINGLE = mapOf(
        "ABS" to 1..1, "INT" to 1..1, "SIGN" to 1..1, "SQRT" to 1..1, "EXP" to 1..1, "LN" to 1..1, "LOG" to 1..2, "LOG10" to 1..1,
        "POWER" to 2..2, "MOD" to 2..2, "QUOTIENT" to 2..2, "ROUND" to 2..2, "ROUNDUP" to 2..2, "ROUNDDOWN" to 2..2, "TRUNC" to 1..2,
        "CEILING" to 2..2, "FLOOR" to 2..2, "MROUND" to 2..2, "EVEN" to 1..1, "ODD" to 1..1, "FACT" to 1..1, "PI" to 0..0,
        "SIN" to 1..1, "COS" to 1..1, "TAN" to 1..1, "ASIN" to 1..1, "ACOS" to 1..1, "ATAN" to 1..1, "RADIANS" to 1..1, "DEGREES" to 1..1,
        "RAND" to 0..0, "RANDBETWEEN" to 2..2,
        "LEN" to 1..1, "TRIM" to 1..1, "LOWER" to 1..1, "UPPER" to 1..1, "PROPER" to 1..1, "LEFT" to 1..2, "RIGHT" to 1..2, "MID" to 3..3,
        "SEARCH" to 2..3, "FIND" to 2..3, "SUBSTITUTE" to 3..4, "REPLACE" to 4..4, "REPT" to 2..2, "EXACT" to 2..2, "TEXT" to 2..2,
        "VALUE" to 1..1, "CHAR" to 1..1, "CODE" to 1..1, "CLEAN" to 1..1, "T" to 1..1, "N" to 1..1,
        "TODAY" to 0..0, "NOW" to 0..0, "DATE" to 3..3, "TIME" to 3..3, "YEAR" to 1..1, "MONTH" to 1..1, "DAY" to 1..1,
        "HOUR" to 1..1, "MINUTE" to 1..1, "SECOND" to 1..1, "WEEKDAY" to 1..2, "EDATE" to 2..2, "EOMONTH" to 2..2, "DAYS" to 2..2, "DATEDIF" to 3..3,
        "ISEVEN" to 1..1, "ISODD" to 1..1, "NOT" to 1..1, "TRUE" to 0..0, "FALSE" to 0..0, "NA" to 0..0,
        "PMT" to 3..5, "PV" to 3..5, "FV" to 3..5, "NPER" to 3..5, "RATE" to 3..6, "IPMT" to 4..6, "PPMT" to 4..6, "CUMIPMT" to 6..6, "CUMPRINC" to 6..6,
        "SLN" to 3..3, "SYD" to 4..4, "DB" to 4..5, "DDB" to 4..5, "EFFECT" to 2..2, "NOMINAL" to 2..2,
        "DAYS360" to 2..3, "YEARFRAC" to 2..3, "VDB" to 5..7, "PRICE" to 6..7, "YIELD" to 6..7, "DURATION" to 5..6, "MDURATION" to 5..6,
        "DISC" to 4..5, "TBILLPRICE" to 3..3, "TBILLYIELD" to 3..3, "ACCRINT" to 6..8, "PDURATION" to 3..3, "RRI" to 3..3,
        "NUMBERVALUE" to 1..3, "FIXED" to 1..3, "DOLLAR" to 1..2, "UNICHAR" to 1..1, "UNICODE" to 1..1,
        "DATEVALUE" to 1..1, "TIMEVALUE" to 1..1, "WEEKNUM" to 1..2, "ISOWEEKNUM" to 1..1,
        "NORMDIST" to 4..4, "NORM.DIST" to 4..4, "NORMINV" to 3..3, "NORM.INV" to 3..3, "NORMSDIST" to 1..1, "NORM.S.DIST" to 2..2,
        "NORMSINV" to 1..1, "NORM.S.INV" to 1..1, "STANDARDIZE" to 3..3, "TDIST" to 3..3, "T.DIST" to 3..3, "T.DIST.2T" to 2..2, "T.DIST.RT" to 2..2,
        "TINV" to 2..2, "T.INV" to 2..2, "T.INV.2T" to 2..2, "CHIDIST" to 2..2, "CHISQ.DIST" to 3..3, "CHISQ.DIST.RT" to 2..2, "CHIINV" to 2..2,
        "CHISQ.INV" to 2..2, "CHISQ.INV.RT" to 2..2, "FDIST" to 3..3, "F.DIST" to 4..4, "F.DIST.RT" to 3..3, "FINV" to 3..3, "F.INV" to 3..3,
        "F.INV.RT" to 3..3, "BINOMDIST" to 4..4, "BINOM.DIST" to 4..4, "CRITBINOM" to 3..3, "BINOM.INV" to 3..3, "POISSON" to 3..3,
        "POISSON.DIST" to 3..3, "EXPONDIST" to 3..3, "EXPON.DIST" to 3..3, "CONFIDENCE" to 3..3, "CONFIDENCE.NORM" to 3..3, "CONFIDENCE.T" to 3..3,
        "GAMMA" to 1..1, "GAMMALN" to 1..1, "GAMMALN.PRECISE" to 1..1, "ERF" to 1..2, "ERF.PRECISE" to 1..1, "ERFC" to 1..1, "ERFC.PRECISE" to 1..1,
        "COMBIN" to 2..2, "COMBINA" to 2..2, "PERMUT" to 2..2, "PERMUTATIONA" to 2..2, "FACTDOUBLE" to 1..1, "SQRTPI" to 1..1, "ATAN2" to 2..2,
        "SINH" to 1..1, "COSH" to 1..1, "TANH" to 1..1, "ASINH" to 1..1, "ACOSH" to 1..1, "ATANH" to 1..1, "SECH" to 1..1, "CSCH" to 1..1,
        "COTH" to 1..1, "ACOTH" to 1..1, "SEC" to 1..1, "CSC" to 1..1, "COT" to 1..1, "ACOT" to 1..1, "ROMAN" to 1..2, "ARABIC" to 1..1,
        "BASE" to 2..3, "DECIMAL" to 2..2, "CEILING.MATH" to 1..3, "FLOOR.MATH" to 1..3, "CEILING.PRECISE" to 1..2, "ISO.CEILING" to 1..2,
        "FLOOR.PRECISE" to 1..2, "CONVERT" to 3..3, "BIN2DEC" to 1..1, "BIN2HEX" to 1..2, "BIN2OCT" to 1..2, "DEC2BIN" to 1..2, "DEC2HEX" to 1..2,
        "DEC2OCT" to 1..2, "HEX2BIN" to 1..2, "HEX2DEC" to 1..1, "HEX2OCT" to 1..2, "OCT2BIN" to 1..2, "OCT2DEC" to 1..1, "OCT2HEX" to 1..2,
        "BITAND" to 2..2, "BITOR" to 2..2, "BITXOR" to 2..2, "BITLSHIFT" to 2..2, "BITRSHIFT" to 2..2, "ADDRESS" to 2..5,
    )

    /** Of [SINGLE]'s kind, but told of errors too. */
    private val TESTS = mapOf(
        "ISBLANK" to 1..1, "ISNUMBER" to 1..1, "ISTEXT" to 1..1, "ISNONTEXT" to 1..1, "ISLOGICAL" to 1..1, "ISERROR" to 1..1, "ISERR" to 1..1,
        "ISNA" to 1..1, "IFERROR" to 2..2, "IFNA" to 2..2, "ERROR.TYPE" to 1..1,
    )

    private val OTHERS = mapOf(
        "IF" to 1..3, "IFS" to 2..MANY, "SWITCH" to 3..MANY, "CHOOSE" to 2..MANY, "AND" to 1..MANY, "OR" to 1..MANY, "XOR" to 1..MANY,
        "SUM" to 1..MANY, "PRODUCT" to 1..MANY, "SUMSQ" to 1..MANY, "AVERAGE" to 1..MANY, "MIN" to 1..MANY, "MAX" to 1..MANY,
        "COUNT" to 1..MANY, "COUNTA" to 1..MANY, "COUNTBLANK" to 1..1, "MEDIAN" to 1..MANY,
        "STDEV" to 1..MANY, "STDEV.S" to 1..MANY, "STDEVP" to 1..MANY, "STDEV.P" to 1..MANY, "VAR" to 1..MANY, "VAR.S" to 1..MANY,
        "VARP" to 1..MANY, "VAR.P" to 1..MANY, "LARGE" to 2..2, "SMALL" to 2..2, "RANK" to 2..3, "RANK.EQ" to 2..3, "RANK.AVG" to 2..3,
        "PERCENTILE" to 2..2, "PERCENTILE.INC" to 2..2, "PERCENTILE.EXC" to 2..2, "QUARTILE" to 2..2, "QUARTILE.INC" to 2..2, "QUARTILE.EXC" to 2..2,
        "PERCENTRANK" to 2..3, "PERCENTRANK.INC" to 2..3, "PERCENTRANK.EXC" to 2..3, "MODE" to 1..MANY, "MODE.SNGL" to 1..MANY, "MODE.MULT" to 1..MANY,
        "FREQUENCY" to 2..2, "TRIMMEAN" to 2..2, "AVEDEV" to 1..MANY, "DEVSQ" to 1..MANY, "GEOMEAN" to 1..MANY, "HARMEAN" to 1..MANY,
        "SKEW" to 1..MANY, "SKEW.P" to 1..MANY, "KURT" to 1..MANY, "AVERAGEA" to 1..MANY, "MAXA" to 1..MANY, "MINA" to 1..MANY,
        "STDEVA" to 1..MANY, "STDEVPA" to 1..MANY, "VARA" to 1..MANY, "VARPA" to 1..MANY, "AGGREGATE" to 3..MANY,
        "CORREL" to 2..2, "PEARSON" to 2..2, "RSQ" to 2..2, "COVAR" to 2..2, "COVARIANCE.P" to 2..2, "COVARIANCE.S" to 2..2, "SLOPE" to 2..2,
        "INTERCEPT" to 2..2, "FORECAST" to 3..3, "FORECAST.LINEAR" to 3..3, "TREND" to 1..4, "GROWTH" to 1..4, "LINEST" to 1..4, "LOGEST" to 1..4,
        "TTEST" to 4..4, "T.TEST" to 4..4, "CHITEST" to 2..2, "CHISQ.TEST" to 2..2, "FTEST" to 2..2, "F.TEST" to 2..2, "ZTEST" to 2..3,
        "Z.TEST" to 2..3,
        "SUBTOTAL" to 2..MANY, "SUMPRODUCT" to 1..MANY,
        "COUNTIF" to 2..2, "COUNTIFS" to 2..MANY, "SUMIF" to 2..3, "SUMIFS" to 3..MANY, "AVERAGEIF" to 2..3, "AVERAGEIFS" to 3..MANY,
        "MAXIFS" to 3..MANY, "MINIFS" to 3..MANY,
        "VLOOKUP" to 3..4, "HLOOKUP" to 3..4, "LOOKUP" to 2..3, "XLOOKUP" to 3..6, "INDEX" to 2..3, "MATCH" to 2..3, "XMATCH" to 2..4,
        "OFFSET" to 3..5, "INDIRECT" to 1..2, "ROW" to 0..1, "COLUMN" to 0..1, "ROWS" to 1..1, "COLUMNS" to 1..1,
        "CONCAT" to 1..MANY, "CONCATENATE" to 1..MANY, "TEXTJOIN" to 3..MANY, "NETWORKDAYS" to 2..3, "WORKDAY" to 2..3,
        "NETWORKDAYS.INTL" to 2..4, "WORKDAY.INTL" to 2..4, "TEXTBEFORE" to 2..6, "TEXTAFTER" to 2..6, "TEXTSPLIT" to 2..6,
        "FILTER" to 2..3, "SORT" to 1..4, "SORTBY" to 2..MANY, "UNIQUE" to 1..3, "SEQUENCE" to 1..4, "RANDARRAY" to 0..5, "TRANSPOSE" to 1..1,
        "NPV" to 2..MANY, "IRR" to 1..2, "MIRR" to 3..3, "XNPV" to 3..3, "XIRR" to 2..3,
        "GCD" to 1..MANY, "LCM" to 1..MANY, "MULTINOMIAL" to 1..MANY, "MMULT" to 2..2, "MINVERSE" to 1..1, "MDETERM" to 1..1, "MUNIT" to 1..1,
        "SUMX2MY2" to 2..2, "SUMX2PY2" to 2..2, "SUMXMY2" to 2..2, "DSUM" to 3..3, "DCOUNT" to 3..3, "DCOUNTA" to 3..3, "DGET" to 3..3,
        "DMAX" to 3..3, "DMIN" to 3..3, "DAVERAGE" to 3..3, "DPRODUCT" to 3..3, "DSTDEV" to 3..3, "DSTDEVP" to 3..3, "DVAR" to 3..3, "DVARP" to 3..3,
        "ISFORMULA" to 1..1, "ISREF" to 1..1, "SHEET" to 0..1, "SHEETS" to 0..1, "TYPE" to 1..1, "FORMULATEXT" to 1..1,
    )

    /** Those that call a LAMBDA, their last argument. */
    val CALLING = mapOf("MAP" to 2..MANY, "REDUCE" to 3..3, "SCAN" to 3..3, "BYROW" to 2..2, "BYCOL" to 2..2, "MAKEARRAY" to 3..3)

    /** How many arguments each function takes. */
    val ARGUMENTS: Map<String, IntRange> = SINGLE + TESTS + OTHERS + CALLING + FormulaShapes.ARGUMENTS

    /** Excel's other functions, to tell them from words that are none. */
    val NOT_SUPPORTED: Set<String> = (
        "AREAS CELL INFO HYPERLINK PROB SERIESSUM ASC DBCS PHONETIC BAHTTEXT LENB LEFTB RIGHTB MIDB FINDB SEARCHB GETPIVOTDATA " +
            "CUBEVALUE CUBEMEMBER CUBESET RTD WEBSERVICE FILTERXML ENCODEURL IMAGE DELTA GESTEP COMPLEX IMREAL IMAGINARY STEYX " +
            "GAMMADIST GAMMAINV BETADIST BETAINV HYPGEOMDIST LOGNORMDIST LOGINV NEGBINOMDIST WEIBULL FISHER FISHERINV PHI GAUSS " +
            "BETA.DIST BETA.INV BINOM.DIST.RANGE GAMMA.DIST GAMMA.INV HYPGEOM.DIST LOGNORM.DIST LOGNORM.INV NEGBINOM.DIST " +
            "WEIBULL.DIST FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT IMABS IMARGUMENT IMCONJUGATE " +
            "IMCOS IMCOSH IMCOT IMCSC IMCSCH IMDIV IMEXP IMLN IMLOG10 IMLOG2 IMPOWER IMPRODUCT IMSEC IMSECH IMSIN IMSINH IMSQRT " +
            "IMSUB IMSUM IMTAN BESSELI BESSELJ BESSELK BESSELY ACCRINTM AMORDEGRC AMORLINC COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD " +
            "COUPNUM COUPPCD DOLLARDE DOLLARFR FVSCHEDULE INTRATE ISPMT ODDFPRICE ODDFYIELD ODDLPRICE ODDLYIELD PRICEDISC PRICEMAT " +
            "RECEIVED TBILLEQ YIELDDISC YIELDMAT CUBEKPIMEMBER CUBEMEMBERPROPERTY CUBERANKEDMEMBER CUBESETCOUNT ARRAYTOTEXT " +
            "VALUETOTEXT EUROCONVERT CALL REGISTER.ID"
        ).split(' ').toHashSet()

    /** These are no functions here but a part of how formulas are written. */
    private val WRITTEN = setOf("LET", "LAMBDA", "ISOMITTED")

    /** Whether the word [name] may stand for a function: TRUE and FALSE do not. */
    fun isValue(name: String) = knows(name) && name != "TRUE" && name != "FALSE"

    /** Whether Excel has a function of that name. */
    fun knows(name: String) = name in ARGUMENTS || name in NOT_SUPPORTED || name in WRITTEN

    /** Whether a function works with single values only, and so with each of an array's. */
    fun takesSingles(name: String) = name in SINGLE || name in TESTS

    fun call(name: String, args: List<Formula.Node>, at: FormulaPlace): Any? = FormulaArrays.call(name, args, at)

    /** The function itself, to which [FormulaArrays.call] gives single values where it takes no others. */
    fun plain(name: String, args: List<Formula.Node>, at: FormulaPlace): Any? {
        if (name in SINGLE) {
            return Values.each(args.map { it.eval(at) }, at) { values ->
                values.forEach { Values.checked(it) }
                Single(values, at).call(name)
            }
        }
        return when (name) {
            "IFERROR", "IFNA" -> {
                fun bad(v: Any?) = if (name == "IFNA") v == NA else v is FormulaError
                val x = args[0].eval(at)
                if (at.arrays && x is Grid && (x.rows > 1 || x.cols > 1)) {
                    val some = (0 until x.usedRows).any { r -> (0 until x.usedCols).any { c -> bad(x.get(r, c)) } }
                    if (!some) x else Values.each(listOf(x, args[1].eval(at)), at) { (v, other) -> if (bad(v)) other else v }
                } else {
                    Values.scalar(x, at).let { if (bad(it)) args[1].eval(at) else it }
                }
            }
            in TESTS -> Values.each(listOf(args[0].eval(at)), at) { (v) ->
                if (v is Formula.Function) throw NoValue()
                when (name) {
                    "ISBLANK" -> v == null
                    "ISNUMBER" -> v is Double
                    "ISTEXT" -> v is String
                    "ISNONTEXT" -> v !is String
                    "ISLOGICAL" -> v is Boolean
                    "ISERR" -> v is FormulaError && v != NA
                    "ISNA" -> v == NA
                    "ERROR.TYPE" -> when (v) {
                        // Newer than what Microsoft's page tells of.
                        CALC, FormulaError.SPILL -> throw NoValue()
                        is FormulaError -> v.ordinal + 1.0
                        else -> NA
                    }
                    else -> v is FormulaError
                }
            }
            else -> Other(args, at).call(name)
        }
    }

    // ------------------------------------------------------------------ functions of single values

    private class Single(private val v: List<Any?>, private val at: FormulaPlace) {
        private fun n(i: Int) = Values.number(v[i])
        private fun n(i: Int, default: Double) = if (i < v.size) n(i) else default
        private fun s(i: Int) = Values.text(v[i])
        private fun whole(i: Int) = truncate(n(i))
        private fun whole(i: Int, default: Double) = truncate(n(i, default))
        private fun count(i: Int, default: Double = 1.0): Int = truncate(n(i, default)).also { if (it < 0) throw Fail(VALUE) }.coerceAtMost(40_000.0).toInt()
        private val dates = FormulaDates(at.run.date1904)

        fun call(name: String): Any? = when (name) {
            "ABS" -> abs(n(0))
            "INT" -> floor(n(0))
            "SIGN" -> Math.signum(n(0))
            "SQRT" -> if (n(0) < 0) throw Fail(NUM) else sqrt(n(0))
            "EXP" -> Math.exp(n(0))
            "LN" -> log(n(0))
            "LOG10" -> if (n(0) <= 0) throw Fail(NUM) else Math.log10(n(0))
            "LOG" -> {
                val base = n(1, 10.0)
                if (base == 10.0) (if (n(0) <= 0) throw Fail(NUM) else Math.log10(n(0))) else log(n(0)) / log(base).also { if (it == 0.0) throw Fail(DIV0) }
            }
            "POWER" -> Values.power(n(0), n(1))
            "MOD" -> n(1).let { d -> if (d == 0.0) throw Fail(DIV0) else n(0) - d * floor(n(0) / d) }
            "QUOTIENT" -> if (n(1) == 0.0) throw Fail(DIV0) else truncate(n(0) / n(1))
            "ROUND" -> round(n(0), n(1), RoundingMode.HALF_UP)
            "ROUNDUP" -> round(n(0), n(1), RoundingMode.UP)
            "ROUNDDOWN" -> round(n(0), n(1), RoundingMode.DOWN)
            "TRUNC" -> round(n(0), n(1, 0.0), RoundingMode.DOWN)
            "CEILING", "FLOOR" -> {
                val x = n(0)
                val step = n(1)
                if (x == 0.0) 0.0
                else if (step == 0.0) (if (name == "FLOOR") throw Fail(DIV0) else 0.0)
                else if (x > 0 && step < 0) throw Fail(NUM)
                else steps(x / step).let { if ((name == "CEILING")) ceil(it) else floor(it) } * step
            }
            "MROUND" -> {
                val step = n(1)
                if (step == 0.0 || n(0) == 0.0) 0.0 else if (n(0) * step < 0) throw Fail(NUM) else floor(steps(n(0) / step) + 0.5) * step
            }
            "EVEN" -> Math.signum(n(0)) * ceil(abs(n(0)) / 2) * 2
            "ODD" -> if (n(0) == 0.0) 1.0 else Math.signum(n(0)) * (ceil((abs(n(0)) + 1) / 2) * 2 - 1)
            "FACT" -> if (n(0) < 0 || n(0) >= 171) throw Fail(NUM) else (1..whole(0).toInt()).fold(1.0) { a, b -> a * b }
            "PI" -> Math.PI
            "SIN" -> Math.sin(n(0))
            "COS" -> Math.cos(n(0))
            "TAN" -> Math.tan(n(0))
            "ASIN" -> Math.asin(n(0))
            "ACOS" -> Math.acos(n(0))
            "ATAN" -> Math.atan(n(0))
            "RADIANS" -> n(0) / 180 * Math.PI
            "DEGREES" -> n(0) / Math.PI * 180
            "RAND" -> Random.nextDouble()
            "RANDBETWEEN" -> {
                val lo = ceil(n(0))
                val hi = floor(n(1))
                if (lo > hi) throw Fail(NUM) else lo + floor(Random.nextDouble() * (hi - lo + 1))
            }

            "LEN" -> s(0).length.toDouble()
            "TRIM" -> s(0).trim(' ').replace(SPACES, " ")
            "LOWER" -> s(0).lowercase()
            "UPPER" -> s(0).uppercase()
            "PROPER" -> {
                var inWord = false
                buildString { for (c in s(0)) { append(if (inWord) c.lowercaseChar() else c.uppercaseChar()); inWord = c.isLetter() } }
            }
            "LEFT" -> s(0).take(count(1))
            "RIGHT" -> s(0).takeLast(count(1))
            "MID" -> if (n(1) < 1) throw Fail(VALUE) else s(0).drop(count(1) - 1).take(count(2))
            "SEARCH", "FIND" -> {
                val within = s(1)
                val from = count(2)
                if (from < 1 || from > within.length + 1) throw Fail(VALUE)
                val i = if (name == "FIND") within.indexOf(s(0), from - 1) else Criteria.search(s(0), within, from - 1)
                if (i < 0) throw Fail(VALUE) else i + 1.0
            }
            "SUBSTITUTE" -> substitute()
            "REPLACE" -> {
                val t = s(0)
                val from = (count(1) - 1).also { if (it < 0) throw Fail(VALUE) }.coerceAtMost(t.length)
                t.substring(0, from) + s(3) + t.drop(from + count(2))
            }
            "REPT" -> if (s(0).length.toLong() * count(1) > Formula.MAX_TEXT) throw Fail(VALUE) else s(0).repeat(count(1))
            "EXACT" -> s(0) == s(1)
            "TEXT" -> {
                val x = v[0]
                val number = if (x is String) Values.parse(x) else if (x is Boolean) null else Values.number(x)
                when {
                    s(1).isEmpty() -> ""
                    number == null -> if (x is String) NumberFormatter.formatText(x, s(1)) else s(0)
                    else -> NumberFormatter.format(number, s(1), at.run.date1904).text
                }
            }
            "VALUE" -> if (v[0] is Boolean) throw Fail(VALUE) else n(0)
            "CHAR" -> if (whole(0) !in 1.0..255.0) throw Fail(VALUE) else String(byteArrayOf(whole(0).toInt().toByte()), WINDOWS)
            "CODE" -> if (s(0).isEmpty()) throw Fail(VALUE) else (s(0).take(1).toByteArray(WINDOWS)[0].toInt() and 0xFF).toDouble()
            "CLEAN" -> s(0).filter { it >= ' ' }
            "T" -> v[0] as? String ?: ""
            "N" -> if (v[0] is String) 0.0 else n(0)

            "NUMBERVALUE" -> FormulaStrings.number(s(0), if (v.size > 1) s(1) else ".", if (v.size > 2) s(2) else ",")
            "FIXED" -> fixed(if (v.size > 2 && Values.truth(v[2])) "0" else "#,##0") { it }
            "DOLLAR" -> fixed("#,##0") { "\\$$it" }
            "UNICHAR" -> whole(0).let { c -> if (c < 1 || c > 0x10FFFF) throw Fail(VALUE) else if (c in 55296.0..57343.0) throw Fail(NA) else String(Character.toChars(c.toInt())) }
            "UNICODE" -> if (s(0).isEmpty()) throw Fail(VALUE) else s(0).codePointAt(0).toDouble()

            "DATEVALUE" -> FormulaStrings.dateValue(v[0] as? String ?: throw Fail(VALUE), dates)
            "TIMEVALUE" -> FormulaStrings.timeValue(v[0] as? String ?: throw Fail(VALUE), dates)
            "WEEKNUM" -> dates.week(n(0), whole(1, 1.0).toInt())
            "ISOWEEKNUM" -> dates.week(n(0), 21)
            "TODAY" -> floor(at.run.now)
            "NOW" -> at.run.now
            "DATE" -> dates.serial(whole(0).let { if (it in 0.0..1899.0) it + 1900 else it }, whole(1), whole(2))
            "TIME" -> ((whole(0) * 3600 + whole(1) * 60 + whole(2)) / 86_400).let { if (it < 0) throw Fail(NUM) else it - floor(it) }
            "YEAR" -> dates.civil(n(0))[0].toDouble()
            "MONTH" -> dates.civil(n(0))[1].toDouble()
            "DAY" -> dates.civil(n(0))[2].toDouble()
            "HOUR" -> floor(seconds() / 3600)
            "MINUTE" -> floor(seconds() / 60) % 60
            "SECOND" -> seconds() % 60
            "WEEKDAY" -> {
                val day = dates.weekday(n(0)) // 0 for Sunday
                when (val type = truncate(n(1, 1.0)).toInt()) {
                    1 -> day + 1.0
                    2 -> (day + 6) % 7 + 1.0
                    3 -> (day + 6) % 7 + 0.0
                    in 11..17 -> (day + 17 - type) % 7 + 1.0
                    else -> throw Fail(NUM)
                }
            }
            "EDATE", "EOMONTH" -> {
                val (y, m) = dates.civil(n(0))
                if (name == "EOMONTH") dates.serial(y.toDouble(), m + whole(1) + 1, 0.0) else dates.monthsAfter(n(0), whole(1))
            }
            "DAYS" -> whole(0) - whole(1)
            "DATEDIF" -> dates.between(n(0), n(1), s(2))

            "ISEVEN" -> whole(0) % 2 == 0.0
            "ISODD" -> whole(0) % 2 != 0.0
            "NOT" -> !Values.truth(v[0])
            "TRUE" -> true
            "FALSE" -> false
            "NA" -> NA

            "PMT" -> FormulaFinance.pmt(n(0), n(1), n(2), n(3, 0.0), n(4, 0.0) != 0.0)
            "PV" -> FormulaFinance.pv(n(0), n(1), n(2), n(3, 0.0), n(4, 0.0) != 0.0)
            "FV" -> FormulaFinance.fv(n(0), n(1), n(2), n(3, 0.0), n(4, 0.0) != 0.0)
            "NPER" -> FormulaFinance.nper(n(0), n(1), n(2), n(3, 0.0), n(4, 0.0) != 0.0)
            "RATE" -> FormulaFinance.rate(n(0), n(1), n(2), n(3, 0.0), n(4, 0.0) != 0.0, n(5, 0.1))
            "IPMT" -> FormulaFinance.ipmt(n(0), n(1), n(2), n(3), n(4, 0.0), n(5, 0.0) != 0.0)
            "PPMT" -> FormulaFinance.ppmt(n(0), n(1), n(2), n(3), n(4, 0.0), n(5, 0.0) != 0.0)
            "CUMIPMT", "CUMPRINC" -> FormulaFinance.cumulative(n(0), whole(1), n(2), whole(3), whole(4), n(5), interest = name == "CUMIPMT")
            "SLN" -> if (n(2) == 0.0) throw Fail(DIV0) else (n(0) - n(1)) / n(2)
            "SYD" -> FormulaFinance.syd(n(0), n(1), n(2), n(3))
            "DB" -> FormulaFinance.db(n(0), n(1), n(2), n(3), truncate(n(4, 12.0)))
            "DDB" -> FormulaFinance.ddb(n(0), n(1), n(2), n(3), n(4, 2.0))
            "EFFECT" -> FormulaFinance.effect(n(0), whole(1))
            "NOMINAL" -> FormulaFinance.nominal(n(0), whole(1))
            "DAYS360" -> dates.days360(n(0), n(1), v.size > 2 && Values.truth(v[2])).toDouble()
            "YEARFRAC" -> dates.years(n(0), n(1), truncate(n(2, 0.0)))
            "VDB" -> {
                // Microsoft does not say what a factor that is left empty stands for.
                if (v.size > 5 && v[5] == null) throw NoValue()
                FormulaFinance.vdb(n(0), n(1), n(2), n(3), n(4), n(5, 2.0), v.size > 6 && Values.truth(v[6]))
            }
            "PRICE" -> bond(5).price(n(3), n(4))
            "YIELD" -> bond(5).yieldFor(n(3), n(4))
            "DURATION" -> bond(4).duration(n(3))
            "MDURATION" -> bond(4).modifiedDuration(n(3))
            "DISC" -> FormulaFinance.disc(dates, floor(n(0)), floor(n(1)), n(2), n(3), truncate(n(4, 0.0)))
            "ACCRINT" -> FormulaFinance.accrued(dates, floor(n(0)), floor(n(1)), floor(n(2)), n(3), n(4), whole(5), whole(6, 0.0), v.size < 8 || Values.truth(v[7]))
            "PDURATION" -> if (n(0) <= 0 || n(1) <= 0 || n(2) <= 0) throw Fail(NUM) else (Math.log(n(2)) - Math.log(n(1))) / Math.log1p(n(0))
            "RRI" -> if (n(0) <= 0 || n(1) == 0.0) throw Fail(NUM) else Values.power(n(2) / n(1), 1 / n(0)) - 1
            "TBILLPRICE" -> FormulaFinance.billPrice(dates, floor(n(0)), floor(n(1)), n(2))
            "TBILLYIELD" -> FormulaFinance.billYield(dates, floor(n(0)), floor(n(1)), n(2))
            else -> maths(name) ?: chance(name)
        }

        /** The chances of FormulaChances, by their old names and by the new. */
        private fun chance(name: String): Double = when (name) {
            "NORMDIST", "NORM.DIST" -> {
                val z = standard(n(0), n(1), n(2))
                if (Values.truth(v[3])) FormulaChances.normal(z, false) else FormulaChances.normalDensity(z) / n(2)
            }
            "NORMINV", "NORM.INV" -> if (n(2) <= 0) throw Fail(NUM) else n(1) + n(2) * FormulaChances.normalInverse(n(0))
            "NORMSDIST" -> FormulaChances.normal(n(0), false)
            "NORM.S.DIST" -> if (Values.truth(v[1])) FormulaChances.normal(n(0), false) else FormulaChances.normalDensity(n(0))
            "NORMSINV", "NORM.S.INV" -> FormulaChances.normalInverse(n(0))
            "STANDARDIZE" -> standard(n(0), n(1), n(2))
            "TDIST" -> if (n(0) < 0 || whole(2) !in 1.0..2.0) throw Fail(NUM) else whole(2) * FormulaChances.student(n(0), degrees(1), true)
            "T.DIST" -> if (Values.truth(v[2])) FormulaChances.student(n(0), degrees(1), false) else FormulaChances.studentDensity(n(0), degrees(1))
            "T.DIST.2T" -> if (n(0) < 0) throw Fail(NUM) else 2 * FormulaChances.student(n(0), degrees(1), true)
            "T.DIST.RT" -> FormulaChances.student(n(0), degrees(1), true)
            "TINV", "T.INV.2T" -> if (n(0) <= 0 || n(0) > 1) throw Fail(NUM) else -FormulaChances.studentInverse(n(0) / 2, degrees(1)) + 0.0
            "T.INV" -> FormulaChances.studentInverse(n(0), degrees(1))
            "CHIDIST", "CHISQ.DIST.RT" -> FormulaChances.chi(positive(0), degrees(1), true)
            "CHISQ.DIST" -> if (Values.truth(v[2])) FormulaChances.chi(positive(0), degrees(1), false) else FormulaChances.chiDensity(positive(0), degrees(1))
            "CHIINV", "CHISQ.INV.RT", "CHISQ.INV" -> FormulaChances.chiInverse(n(0), degrees(1), above = name != "CHISQ.INV")
            "FDIST", "F.DIST.RT" -> FormulaChances.fisher(positive(0), degrees(1), degrees(2), true)
            "F.DIST" -> if (Values.truth(v[3])) FormulaChances.fisher(positive(0), degrees(1), degrees(2), false) else FormulaChances.fisherDensity(positive(0), degrees(1), degrees(2))
            "FINV", "F.INV.RT", "F.INV" -> FormulaChances.fisherInverse(n(0), degrees(1), degrees(2), above = name != "F.INV")
            "BINOMDIST", "BINOM.DIST" -> {
                val k = whole(0)
                val of = whole(1)
                if (k < 0 || k > of || n(2) !in 0.0..1.0) throw Fail(NUM)
                if (Values.truth(v[3])) FormulaChances.binomialUpTo(k, of, n(2)) else FormulaChances.binomial(k, of, n(2), 1 - n(2))
            }
            "CRITBINOM", "BINOM.INV" -> if (whole(0) < 0 || n(1) !in 0.0..1.0 || n(2) !in 0.0..1.0) throw Fail(NUM) else FormulaChances.binomialInverse(whole(0), n(1), n(2))
            "POISSON", "POISSON.DIST" -> {
                if (whole(0) < 0 || n(1) < 0) throw Fail(NUM)
                if (Values.truth(v[2])) FormulaChances.poissonUpTo(whole(0), n(1)) else FormulaChances.poisson(whole(0), n(1))
            }
            "EXPONDIST", "EXPON.DIST" -> {
                if (n(0) < 0 || n(1) <= 0) throw Fail(NUM)
                if (Values.truth(v[2])) -Math.expm1(-n(0) * n(1)) else n(1) * Math.exp(-n(0) * n(1))
            }
            "CONFIDENCE", "CONFIDENCE.NORM", "CONFIDENCE.T" -> {
                val size = whole(2)
                if (n(0) <= 0 || n(0) >= 1 || n(1) <= 0 || size < 1) throw Fail(NUM)
                if (name == "CONFIDENCE.T" && size == 1.0) throw Fail(DIV0)
                -(if (name == "CONFIDENCE.T") FormulaChances.studentInverse(n(0) / 2, size - 1) else FormulaChances.normalInverse(n(0) / 2)) * n(1) / sqrt(size)
            }
            "GAMMA" -> FormulaChances.gamma(n(0))
            "GAMMALN", "GAMMALN.PRECISE" -> if (n(0) <= 0) throw Fail(NUM) else FormulaChances.lnGamma(n(0))
            "ERF" -> if (v.size > 1) FormulaChances.errorFunction(n(1), false) - FormulaChances.errorFunction(n(0), false) else FormulaChances.errorFunction(n(0), false)
            "ERF.PRECISE" -> FormulaChances.errorFunction(n(0), false)
            "ERFC", "ERFC.PRECISE" -> FormulaChances.errorFunction(n(0), true)
            else -> throw NoValue()
        }

        /** Angles, counting, and numbers written or measured in other ways; null for functions of other kinds. */
        private fun maths(name: String): Any? = when (name) {
            "COMBIN" -> FormulaMath.combinations(whole(0), whole(1))
            "COMBINA" -> if (whole(0) < 0 || whole(1) < 0) throw Fail(NUM) else if (whole(0) == 0.0) throw NoValue() else FormulaMath.combinations(whole(0) + whole(1) - 1, whole(1))
            "PERMUT" -> FormulaMath.permutations(whole(0), whole(1))
            "PERMUTATIONA" -> if (whole(0) < 0 || whole(1) < 0) throw Fail(NUM) else if (whole(0) == 0.0) throw NoValue() else whole(0).pow(whole(1))
            "FACTDOUBLE" -> if (n(0) < 0 || n(0) > 300) throw Fail(NUM) else (whole(0).toInt() downTo 1 step 2).fold(1.0) { a, b -> a * b }
            "SQRTPI" -> if (n(0) < 0) throw Fail(NUM) else sqrt(n(0) * Math.PI)
            "ATAN2" -> if (n(0) == 0.0 && n(1) == 0.0) throw Fail(DIV0) else Math.atan2(n(1) + 0.0, n(0))
            "SINH" -> Math.sinh(n(0))
            "COSH" -> Math.cosh(n(0))
            "TANH" -> Math.tanh(n(0))
            "ASINH" -> asinh(n(0))
            "ACOSH" -> if (n(0) < 1) throw Fail(NUM) else acosh(n(0))
            "ATANH" -> if (abs(n(0)) >= 1) throw Fail(NUM) else atanh(n(0))
            "ACOTH" -> if (abs(n(0)) <= 1) throw Fail(NUM) else atanh(1 / n(0))
            "ACOT" -> Math.PI / 2 - Math.atan(n(0))
            "SEC" -> 1 / Math.cos(angle())
            "SECH" -> 1 / Math.cosh(angle())
            "CSC" -> 1 / Math.sin(angle(zero = false))
            "CSCH" -> 1 / Math.sinh(angle(zero = false))
            "COT" -> 1 / Math.tan(angle(zero = false))
            "COTH" -> 1 / Math.tanh(angle(zero = false))
            "ROMAN" -> FormulaMath.roman(
                whole(0).coerceIn(-1.0, 4000.0).toInt(),
                if (v.size < 2) 0 else (v[1] as? Boolean)?.let { if (it) 0 else 4 } ?: whole(1).coerceIn(-1.0, 5.0).toInt(),
            )
            "ARABIC" -> FormulaMath.arabic(v[0] as? String ?: if (v[0] == null) throw NoValue() else throw Fail(VALUE))
            "BASE" -> FormulaMath.toBase(whole(0), whole(1), whole(2, 0.0))
            "DECIMAL" -> FormulaMath.fromBase(s(0), whole(1))
            "CEILING.MATH", "FLOOR.MATH", "CEILING.PRECISE", "ISO.CEILING", "FLOOR.PRECISE" -> {
                // One that is left empty cannot be told from a blank cell here.
                if (v.size > 1 && v[1] == null) throw NoValue()
                val x = n(0)
                val step = abs(n(1, 1.0))
                val up = "CEILING" in name != (x < 0 && n(2, 0.0) != 0.0)
                if (step == 0.0) 0.0 else steps(x / step).let { if (up) ceil(it) else floor(it) } * step
            }
            "CONVERT" -> FormulaUnits.convert(n(0), s(1), s(2))
            "BITAND", "BITOR", "BITXOR", "BITLSHIFT", "BITRSHIFT" -> FormulaMath.bits(name, n(0), n(1))
            "BIN2DEC", "BIN2HEX", "BIN2OCT", "DEC2BIN", "DEC2HEX", "DEC2OCT", "HEX2BIN", "HEX2DEC", "HEX2OCT", "OCT2BIN", "OCT2DEC", "OCT2HEX" ->
                FormulaMath.convertBase(name, v[0], if (v.size > 1) n(1) else null)
            "ADDRESS" -> {
                // Nobody gives a blank cell for how to write it.
                val fixed = if (v.size > 2 && v[2] != null) whole(2) else 1.0
                val place = FormulaText.address(whole(0), whole(1), fixed == 1.0 || fixed == 2.0, fixed == 1.0 || fixed == 3.0, v.size < 4 || v[3] == null || Values.truth(v[3]))
                if (fixed !in 1.0..4.0 || place == null) throw Fail(VALUE)
                if (v.size < 5) place else if (s(4).isEmpty()) throw NoValue() else FormulaText.sheetPrefix(s(4)) + place
            }
            else -> null
        }

        private fun angle(zero: Boolean = true) = n(0).also { if (abs(it) >= 134_217_728) throw Fail(NUM) else if (!zero && it == 0.0) throw Fail(DIV0) }

        private fun standard(x: Double, mean: Double, deviation: Double) = if (deviation <= 0) throw Fail(NUM) else (x - mean) / deviation

        private fun positive(i: Int) = n(i).also { if (it < 0) throw Fail(NUM) }

        /** Degrees of freedom. */
        private fun degrees(i: Int) = whole(i).also { if (it < 1 || it > 1e10) throw Fail(NUM) }

        /** The bond that the first arguments tell of, with the payments a year in argument [times] and how days count after it. */
        private fun bond(times: Int) = FormulaFinance.Bond(dates, floor(n(0)), floor(n(1)), n(2), whole(times), truncate(n(times + 1, 0.0)))

        private fun log(x: Double) = if (x <= 0) throw Fail(NUM) else Math.log(x)

        /** Seconds into the day. */
        private fun seconds(): Double {
            if (n(0) < 0) throw Fail(NUM)
            return Math.rint((n(0) - floor(n(0))) * 86_400) % 86_400
        }

        /** A number of steps, whole when it is so but for rounding. */
        private fun steps(x: Double) = Math.rint(x).let { if (abs(x - it) < 1e-9) it else x }

        private fun round(x: Double, digits: Double, mode: RoundingMode): Double {
            if (x == 0.0 || x.isNaN() || x.isInfinite()) return x
            val d = truncate(digits).coerceIn(-400.0, 400.0).toInt()
            return BigDecimal(x).round(MathContext(15)).setScale(d, mode).toDouble()
        }

        /** A number as text with the decimals that the second argument asks for, two unless it is there. */
        private inline fun fixed(whole: String, change: (String) -> String): String {
            val digits = whole(1, 2.0)
            if (digits > 127) throw Fail(VALUE)
            val x = round(n(0), digits, RoundingMode.HALF_UP)
            val code = change(whole + if (digits > 0) "." + "0".repeat(digits.toInt()) else "")
            return NumberFormatter.format(x, if (code.startsWith("\\")) "$code;($code)" else code).text
        }

        private fun substitute(): String {
            val t = s(0)
            val old = s(1)
            if (old.isEmpty()) return t
            if (v.size < 4) {
                val many = generateSequence(t.indexOf(old)) { t.indexOf(old, it + old.length) }.takeWhile { it >= 0 }.count()
                if (t.length + many.toLong() * (s(2).length - old.length) > Formula.MAX_TEXT) throw Fail(VALUE)
                return t.replace(old, s(2))
            }
            val nth = count(3).also { if (it < 1) throw Fail(VALUE) }
            var i = -1
            repeat(nth) {
                i = t.indexOf(old, if (i < 0) 0 else i + old.length)
                if (i < 0) return t
            }
            return t.substring(0, i) + s(2) + t.substring(i + old.length)
        }
    }

    // ------------------------------------------------------------------ functions of ranges, and those that choose

    private class Other(private val args: List<Formula.Node>, private val at: FormulaPlace) {
        private fun raw(i: Int): Any? = chosen(i).also { if (it is Formula.Function) throw NoValue() }

        /** What a function that chooses among its arguments gives, which may be a LAMBDA too. */
        private fun chosen(i: Int): Any? = args[i].eval(at)
        private fun v(i: Int): Any? = Values.checked(Values.scalar(raw(i), at))
        private fun n(i: Int) = Values.number(v(i))
        private fun n(i: Int, default: Double) = if (omitted(i)) default else n(i)
        private fun grid(i: Int): Grid = when (val x = Values.checked(raw(i))) {
            is Grid -> x
            else -> ArrayGrid(1, 1, 1, 1, arrayOf(x))
        }

        /** The same where an error is a value like others. */
        private fun any(i: Int): Grid = raw(i).let { it as? Grid ?: ArrayGrid(1, 1, 1, 1, arrayOf(it)) }

        /** How many rows, columns or values are asked for; null when that is left out. */
        private fun size(i: Int): Double? = if (omitted(i)) null else truncate(Values.number(one(i)))

        /** The numbers of rows or columns that the arguments after the first have, each of which may be several. */
        private fun chosenLines(): List<Double> = (1 until args.size).flatMap { i ->
            grid(i).let { g -> List(g.rows * g.cols) { truncate(Values.number(Values.checked(g.get(it / g.cols, it % g.cols)))) } }
        }

        private fun texts(i: Int): List<String> = arrays { grid(i) }.let { g -> List(g.rows * g.cols) { Values.text(g.get(it / g.cols, it % g.cols)) } }

        /** Whether a choice that is off unless it is given is on. */
        private fun choice(i: Int) = !omitted(i) && Values.truth(v(i))

        /** The days off, 0 for Sunday, by the numbers NETWORKDAYS.INTL has for them or a text such as "0000011" from Monday on. */
        private fun weekend(x: Any?): Set<Int> {
            if (x is String) {
                if (x.length != 7 || x.any { it != '0' && it != '1' }) throw Fail(VALUE)
                return x.indices.filter { x[it] == '1' }.map { (it + 1) % 7 }.toSet()
            }
            return when (val type = truncate(Values.number(x)).toInt()) {
                in 1..7 -> setOf((type + 5) % 7, (type + 6) % 7)
                in 11..17 -> setOf(type - 11)
                else -> throw Fail(NUM)
            }
        }

        /** The days in an argument, where text is read as a date. */
        private fun holidays(i: Int, dates: FormulaDates): List<Double> {
            val out = ArrayList<Double>()
            visit(arrays { grid(i) }) { if (it is String) out.add(FormulaStrings.dateValue(it, dates)) else if (it != null) out.add(floor(Values.number(it))) }
            return out
        }

        private fun cells(i: Int): AreaGrid = Values.checked(raw(i)) as? AreaGrid ?: throw Fail(VALUE)

        /** A single value for a function that would give a reference for each of several. */
        private fun one(i: Int): Any? {
            val x = raw(i)
            if (at.arrays && x is Grid && (x.rows > 1 || x.cols > 1)) throw NoValue()
            return Values.checked(Values.scalar(x, at))
        }

        private fun omitted(i: Int) = i >= args.size || (args[i] as? Formula.Constant)?.let { it.value == null } == true

        /** Works with whole ranges in the arguments, as few functions do. */
        private inline fun <T> arrays(block: () -> T): T {
            val before = at.arrays
            at.arrays = true
            try {
                return block()
            } finally {
                at.arrays = before
            }
        }

        fun call(name: String): Any? = when (name) {
            "IF" -> {
                val test = raw(0)
                if (at.arrays && test is Grid && (test.rows > 1 || test.cols > 1)) {
                    Values.each(listOf(test, if (args.size > 1) raw(1) else true, if (args.size > 2) raw(2) else false), at) { (c, a, b) -> if (Values.truth(c)) a else b }
                } else if (Values.truth(Values.scalar(test, at))) {
                    if (args.size > 1) chosen(1) else true
                } else {
                    if (args.size > 2) chosen(2) else false
                }
            }
            "IFS" -> {
                val hit = (0 until args.size - 1 step 2).firstOrNull { Values.truth(v(it)) }
                if (hit == null) NA else chosen(hit + 1)
            }
            "SWITCH" -> {
                val x = v(0)
                val hit = (1 until args.size - 1 step 2).firstOrNull { i -> v(i).let { (it == null || x == null || it.javaClass == x.javaClass) && Values.compare(x, it) == 0 } }
                if (hit != null) chosen(hit + 1) else if (args.size % 2 == 0) chosen(args.size - 1) else NA
            }
            "CHOOSE" -> n(0).let { if (it < 1 || it >= args.size) VALUE else chosen(it.toInt()) }
            "AND", "OR", "XOR" -> {
                var trues = 0
                var count = 0
                values { x, inRange ->
                    if (x is FormulaError) throw Fail(x)
                    if (!(inRange && (x == null || x is String))) {
                        count++
                        if (Values.truth(x)) trues++
                    }
                }
                if (count == 0) VALUE else when (name) {
                    "AND" -> trues == count
                    "OR" -> trues > 0
                    else -> trues % 2 == 1
                }
            }

            "COUNT", "COUNTA" -> {
                var k = 0
                values { x, inRange -> if (if (name == "COUNTA") x != null || !inRange else x is Double || (!inRange && (x is Boolean || x is String && Values.parse(x) != null))) k++ }
                k.toDouble()
            }
            "COUNTBLANK" -> {
                val g = cells(0)
                var k = 0L
                visit(g) { if (it == null || it == "") k++ }
                (k + g.rows.toLong() * g.cols - g.usedRows.toLong() * g.usedCols).toDouble()
            }
            "SUBTOTAL" -> subtotal()
            "AGGREGATE" -> aggregateFunction()
            "PERCENTILE", "PERCENTILE.INC", "PERCENTILE.EXC", "QUARTILE", "QUARTILE.INC", "QUARTILE.EXC", "TRIMMEAN" -> ranked(name, numbers(0..0), n(1))
            "PERCENTRANK", "PERCENTRANK.INC", "PERCENTRANK.EXC" -> FormulaStats.percentRank(numbers(0..0), n(1), n(2, 3.0), inclusive = name != "PERCENTRANK.EXC")
            "MODE.MULT" -> arrays { FormulaStats.modes(numbers(args.indices)) }.let { list -> FormulaArrays.build(list.size, 1) { r, _ -> list[r] } }
            "FREQUENCY" -> arrays { FormulaStats.frequency(numbers(0..0), each(1)) }
            "AVERAGEA", "MAXA", "MINA", "STDEVA", "STDEVPA", "VARA", "VARPA" -> {
                val found = ArrayList<Double>()
                values { x, inRange -> if (!inRange) found.add(Values.number(x)) else if (x is String) found.add(0.0) else if (x != null) found.add(Values.number(x)) }
                aggregate(name.dropLast(1), found)
            }
            "CORREL", "PEARSON" -> pairs(0, 1).correlation()
            "RSQ" -> pairs(0, 1).correlation().let { it * it }
            "COVAR", "COVARIANCE.P", "COVARIANCE.S" -> pairs(0, 1).covariance(whole = name != "COVARIANCE.S")
            "SLOPE" -> pairs(1, 0).slope()
            "INTERCEPT" -> pairs(1, 0).line(0.0)
            "FORECAST", "FORECAST.LINEAR" -> n(0).let { pairs(2, 1).line(it) }
            "ZTEST", "Z.TEST" -> FormulaChances.zTest(numbers(0..0), n(1), if (args.size > 2) n(2) else null)
            "FTEST", "F.TEST" -> FormulaChances.fTest(arrays { numbers(0..0) }, arrays { numbers(1..1) })
            "TTEST", "T.TEST" -> {
                val tails = truncate(n(2))
                val type = truncate(n(3))
                if (tails !in 1.0..2.0 || type !in 1.0..3.0) throw Fail(NUM)
                if (type == 1.0) FormulaChances.pairedTest(pairs(0, 1).differences, tails) else FormulaChances.tTest(arrays { numbers(0..0) }, arrays { numbers(1..1) }, tails, type)
            }
            "CHITEST", "CHISQ.TEST" -> arrays { grid(0) to grid(1) }.let { (a, b) ->
                if (a.rows != b.rows || a.cols != b.cols) throw Fail(NA)
                FormulaChances.chiTest(each(0), each(1), a.rows, a.cols)
            }
            "TREND", "GROWTH" -> arrays { fit(3, curved = name == "GROWTH").along(if (omitted(2)) null else grid(2)) }
            "LINEST", "LOGEST" -> arrays { fit(2, curved = name == "LOGEST").table(more = choice(3)) }
            "SUMPRODUCT" -> arrays {
                val grids = args.indices.map { grid(it) }
                if (grids.any { it.rows != grids[0].rows || it.cols != grids[0].cols }) throw Fail(VALUE)
                var sum = 0.0
                for (r in 0 until grids.minOf { it.usedRows }) for (c in 0 until grids.minOf { it.usedCols }) {
                    var p = 1.0
                    for (g in grids) p *= Values.checked(g.get(r, c)) as? Double ?: 0.0
                    sum += p
                }
                sum
            }
            "LARGE", "SMALL" -> ranked(name, numbers(0..0), n(1))
            "RANK", "RANK.EQ", "RANK.AVG" -> {
                val x = n(0)
                val list = numbers(1..1)
                val up = args.size > 2 && n(2) != 0.0
                if (x !in list) NA else list.count { if (up) it < x else it > x } + if (name == "RANK.AVG") (list.count { it == x } + 1) / 2.0 else 1.0
            }

            "COUNTIF", "COUNTIFS" -> {
                var k = 0L
                matching(0) { _, _, times -> k += times }
                k.toDouble()
            }
            "SUMIF", "AVERAGEIF" -> summed(if (args.size > 2) like(cells(2), cells(0)) else cells(0), 0, 2, name)
            "SUMIFS", "AVERAGEIFS", "MAXIFS", "MINIFS" -> summed(cells(0), 1, args.size, name)

            "VLOOKUP", "HLOOKUP" -> {
                val down = name == "VLOOKUP"
                val x = v(0)
                val g = grid(1)
                val k = truncate(n(2)).toInt()
                if (k < 1) throw Fail(VALUE)
                if (k > (if (down) g.cols else g.rows)) throw Fail(REF)
                val exact = args.size > 3 && !Values.truth(v(3))
                val line = Line(g, down, 0)
                val i = if (exact) exactly(x, line, wild = true) else upTo(x, line)
                if (i < 0) NA else if (down) g.get(i, k - 1) else g.get(k - 1, i)
            }
            "MATCH" -> {
                val x = v(0)
                val g = arrays { grid(1) }
                if (g.rows > 1 && g.cols > 1) throw Fail(NA)
                val line = Line(g, g.cols == 1, 0)
                val type = if (args.size > 2) n(2) else 1.0
                val i = if (type == 0.0) exactly(x, line, wild = true) else if (type > 0) upTo(x, line) else downTo(x, line)
                if (i < 0) NA else i + 1.0
            }
            "LOOKUP" -> {
                val x = v(0)
                val g = arrays { grid(1) }
                val down = g.rows >= g.cols
                val i = upTo(x, Line(g, down, 0))
                if (i < 0) NA else if (args.size > 2) arrays { grid(2) }.let { r -> if (r.cols == 1) r.get(i, 0) else r.get(0, i) }
                else if (down) g.get(i, g.cols - 1) else g.get(g.rows - 1, i)
            }
            "XLOOKUP" -> xlookup()
            "XMATCH" -> arrays { grid(1) }.let { g -> if (g.rows > 1 && g.cols > 1) VALUE else found(g, 2, 3).let { if (it < 0) NA else it + 1.0 } }
            "INDEX" -> index()
            "OFFSET" -> offset()
            "INDIRECT" -> {
                val text = Values.text(one(0))
                at.run.found(if (args.size < 2 || Values.truth(one(1))) FormulaParser.reference(text, at) else FormulaParser.referenceR1C1(text, at))
            }
            "ROW", "COLUMN" -> {
                val a = if (args.isEmpty()) null else cells(0).area
                if (a != null && !a.single && at.arrays) {
                    if (name == "ROW") (a.r1 - a.r0 + 1).let { n -> ArrayGrid(n, 1, n, 1, Array(n) { a.r0 + it + 1.0 }) }
                    else (a.c1 - a.c0 + 1).let { n -> ArrayGrid(1, n, 1, n, Array(n) { a.c0 + it + 1.0 }) }
                } else if (name == "ROW") (a?.r0 ?: at.row) + 1.0 else (a?.c0 ?: at.col) + 1.0
            }
            "GCD" -> FormulaMath.divisor(wholes())
            "LCM" -> FormulaMath.multiple(wholes())
            "MULTINOMIAL" -> FormulaMath.multinomial(wholes())
            "MDETERM" -> FormulaMath.determinant(matrix(0))
            "MINVERSE" -> FormulaMath.grid(FormulaMath.inverse(matrix(0)))
            "MMULT" -> FormulaMath.grid(FormulaMath.product(matrix(0), matrix(1)))
            "MUNIT" -> truncate(n(0)).let { if (it < 1) throw Fail(VALUE) else if (it > 400) throw NoValue() else FormulaMath.grid(FormulaMath.unit(it.toInt())) }
            "SUMX2MY2", "SUMX2PY2", "SUMXMY2" -> pairs(0, 1).let { p ->
                if (p.x.isEmpty()) throw NoValue()
                when (name) {
                    "SUMX2MY2" -> p.x.indices.sumOf { p.x[it] * p.x[it] - p.y[it] * p.y[it] }
                    "SUMX2PY2" -> p.x.indices.sumOf { p.x[it] * p.x[it] + p.y[it] * p.y[it] }
                    else -> p.differences.sumOf { it * it }
                }
            }
            "DSUM", "DCOUNT", "DCOUNTA", "DGET", "DMAX", "DMIN", "DAVERAGE", "DPRODUCT", "DSTDEV", "DSTDEVP", "DVAR", "DVARP" -> database(name.substring(1))
            "ISREF" -> asIs(0) is AreaGrid
            "TYPE" -> typeOf(arrays { asIs(0) })
            "SHEET", "SHEETS" -> {
                val x = if (args.isEmpty()) null else asIs(0)
                val sheets = at.run.scope.tabs
                when {
                    x is FormulaError -> throw Fail(x)
                    name == "SHEETS" -> if (args.isEmpty()) sheets.size.toDouble() else if (x is AreaGrid) 1.0 else throw Fail(REF)
                    args.isEmpty() || x is AreaGrid -> at.run.scope.tab((x as? AreaGrid)?.area?.sheet ?: at.sheet) + 1.0
                    x is String -> sheets.indexOfFirst { it.equals(x, ignoreCase = true) }.let { if (it < 0) throw Fail(NA) else it + 1.0 }
                    else -> throw NoValue()
                }
            }
            "ISFORMULA", "FORMULATEXT" -> {
                val a = cells(0).area
                // Whether several cells give one value or each its own depends on the version of Excel.
                if (!a.single) throw NoValue()
                val text = at.run.cells.formulaText(a.sheet, a.r0, a.c0)
                if (name == "ISFORMULA") text != null else if (text == null || text.length > 8192) NA else text
            }
            "ROWS" -> grid(0).rows.toDouble()
            "COLUMNS" -> grid(0).cols.toDouble()

            "CONCATENATE" -> args.indices.joinToString("") { Values.text(v(it)) }.also { if (it.length > Formula.MAX_TEXT) throw Fail(VALUE) }
            "CONCAT" -> buildString { values { x, _ -> append(Values.text(x)) } }.also { if (it.length > Formula.MAX_TEXT) throw Fail(VALUE) }
            "TEXTJOIN" -> {
                val by = Values.text(v(0))
                val skip = Values.truth(v(1))
                val parts = ArrayList<String>()
                values(2) { x, _ -> Values.text(x).let { if (!skip || it.isNotEmpty()) parts.add(it) } }
                parts.joinToString(by).also { if (it.length > Formula.MAX_TEXT) throw Fail(VALUE) }
            }
            "TEXTBEFORE", "TEXTAFTER" -> {
                val found = FormulaStrings.beside(Values.text(v(0)), texts(1), truncate(n(2, 1.0)).coerceIn(-40_000.0, 40_000.0).toInt(), choice(3), choice(4), after = name == "TEXTAFTER")
                found ?: if (args.size > 5) raw(5) else NA
            }
            "TEXTSPLIT" -> arrays {
                FormulaStrings.split(Values.text(one(0)), if (omitted(1)) null else texts(1), if (omitted(2)) null else texts(2), choice(4), choice(3), if (omitted(5)) NA else one(5))
            }
            "NETWORKDAYS", "WORKDAY", "NETWORKDAYS.INTL", "WORKDAY.INTL" -> {
                val dates = FormulaDates(at.run.date1904)
                val chosen = name.endsWith(".INTL")
                val week = if (chosen && !omitted(2)) weekend(v(2)) else setOf(0, 6)
                val off = if (args.size > (if (chosen) 3 else 2)) (if (chosen) holidays(3, dates) else numbers(2..2).map { floor(it) }).toHashSet() else emptySet()
                fun works(day: Double) = dates.weekday(day) !in week && day !in off
                val from = floor(n(0))
                val to = truncate(n(1))
                val counts = name.startsWith("NETWORKDAYS")
                if (from < 0 || abs(if (counts) to - from else to) > 200_000) throw Fail(NUM)
                if (!counts && week.size == 7) throw Fail(VALUE)
                if (counts) {
                    var k = 0
                    var d = min(from, to)
                    while (d <= max(from, to)) if (works(d++)) k++
                    if (to < from) -k.toDouble() else k.toDouble()
                } else {
                    var d = from
                    var left = abs(to)
                    while (left > 0) {
                        d += Math.signum(to)
                        if (d < 0) throw Fail(NUM)
                        if (works(d)) left--
                    }
                    d
                }
            }
            "TRANSPOSE" -> FormulaArrays.transpose(arrays { grid(0) })
            "FILTER" -> arrays { FormulaArrays.filter(grid(0), grid(1)) ?: if (args.size > 2) raw(2) else CALC }
            "SORT" -> arrays { FormulaArrays.sort(grid(0), if (omitted(1)) null else grid(1), if (omitted(2)) null else grid(2), !omitted(3) && Values.truth(v(3))) }
            "SORTBY" -> arrays { FormulaArrays.sortBy(grid(0), (1 until args.size step 2).map { grid(it) to if (omitted(it + 1)) 1.0 else v(it + 1) }) }
            "UNIQUE" -> arrays { FormulaArrays.unique(grid(0), !omitted(1) && Values.truth(v(1)), !omitted(2) && Values.truth(v(2))) }
            "VSTACK" -> arrays { FormulaShapes.stack(args.indices.map { any(it) }) }
            "HSTACK" -> arrays { FormulaArrays.transpose(FormulaShapes.stack(args.indices.map { FormulaArrays.transpose(any(it)) })) }
            "TOCOL", "TOROW" -> arrays { FormulaShapes.toCol(any(0), size(1)?.toInt() ?: 0, !omitted(2) && Values.truth(one(2))) }.let { if (name == "TOROW") FormulaArrays.transpose(it) else it }
            "TAKE", "DROP" -> arrays { FormulaShapes.cut(grid(0), size(1), size(2), drop = name == "DROP") }
            "EXPAND" -> arrays { FormulaShapes.expand(grid(0), size(1), size(2), if (omitted(3)) NA else one(3)) }
            "CHOOSEROWS" -> arrays { FormulaShapes.chooseRows(grid(0), chosenLines()) }
            "CHOOSECOLS" -> arrays { FormulaArrays.transpose(FormulaShapes.chooseRows(FormulaArrays.transpose(grid(0)), chosenLines())) }
            "WRAPROWS" -> arrays { FormulaShapes.wrapRows(grid(0), size(1) ?: 0.0, if (omitted(2)) NA else one(2)) }
            "WRAPCOLS" -> arrays { FormulaArrays.transpose(FormulaShapes.wrapRows(grid(0), size(1) ?: 0.0, if (omitted(2)) NA else one(2))) }
            "SEQUENCE" -> arrays { FormulaArrays.sequence(n(0, 1.0), n(1, 1.0), n(2, 1.0), n(3, 1.0)) }
            "RANDARRAY" -> arrays { FormulaArrays.random(n(0, 1.0), n(1, 1.0), n(2, 0.0), n(3, 1.0), !omitted(4) && Values.truth(v(4))) }
            "NPV" -> FormulaFinance.npv(n(0), numbers(1 until args.size))
            "IRR" -> FormulaFinance.irr(numbers(0..0), if (args.size > 1) n(1) else 0.1)
            "MIRR" -> FormulaFinance.mirr(numbers(0..0), n(1), n(2))
            "XNPV" -> FormulaFinance.xnpv(n(0), each(1), each(2).map { truncate(it) })
            "XIRR" -> FormulaFinance.xirr(each(0), each(1).map { truncate(it) }, if (args.size > 2) n(2) else 0.1)
            else -> aggregate(name, numbers(args.indices))
        }

        /** The value of an argument, an error too. */
        private fun asIs(i: Int): Any? = try {
            raw(i)
        } catch (e: Fail) {
            e.error
        }

        private fun matrix(i: Int) = arrays { FormulaMath.matrix(grid(i)) }

        private fun typeOf(x: Any?): Double = when (x) {
            // Not documented for cells next to each other, nor for an array of a single value.
            is Grid -> if (x.rows == 1 && x.cols == 1) (if (x is AreaGrid) typeOf(x.get(0, 0)) else throw NoValue()) else if (x is AreaGrid) throw NoValue() else 64.0
            is String -> 2.0
            is Boolean -> 4.0
            is FormulaError -> 16.0
            else -> 1.0
        }

        /** The whole numbers in all arguments, where texts are errors. */
        private fun wholes(): List<Double> {
            val out = ArrayList<Double>()
            for (i in args.indices) {
                val x = Values.checked(raw(i))
                if (x !is Grid) out.add(truncate(Values.number(x))) else visit(x) {
                    // What a logical value in a cell counts for is not documented.
                    if (it is Boolean) throw NoValue()
                    if (it != null) out.add(truncate(Values.number(it)))
                }
            }
            return out.ifEmpty { throw NoValue() }
        }

        /**
         * What [name] makes of a column of those rows of a list that meet one of the rows of conditions; both have the
         * names of the columns on top.
         */
        private fun database(name: String): Any {
            val list = cells(0)
            val conditions = cells(2)
            fun label(g: Grid, c: Int) = if (g.usedRows == 0) null else g.get(0, c).let { if (it == null || it is FormulaError) null else Values.text(it).lowercase() }
            val labels = (0 until list.usedCols).map { label(list, it) }
            val field = if (omitted(1)) {
                if (name.startsWith("COUNT")) null else throw NoValue()
            } else when (val x = v(1)) {
                is String -> labels.indexOf(x.lowercase()).also { if (it < 0) throw Fail(VALUE) }
                is Double -> truncate(x).let { if (it < 1 || it > list.cols) throw Fail(VALUE) else it.toInt() - 1 }
                else -> throw NoValue()
            }
            if (conditions.rows < 2) throw NoValue()
            val any = ArrayList<List<Pair<Int, (Any?) -> Boolean>>>()
            for (r in 1 until conditions.usedRows) {
                any += (0 until conditions.usedCols).mapNotNull { c ->
                    val x = conditions.get(r, c) ?: return@mapNotNull null
                    // Below another name, or none, is a formula that Excel works out for each row.
                    val column = label(conditions, c)?.let { labels.indexOf(it) } ?: -1
                    if (column < 0) throw NoValue()
                    column to Criteria.ofList(x)
                }
            }
            if (conditions.usedRows < conditions.rows) any += emptyList<Pair<Int, (Any?) -> Boolean>>()
            val records = (1 until list.usedRows).filter { r -> any.any { all -> all.all { (c, meets) -> meets(list.get(r, c)) } } }
            if (field == null) {
                if (list.usedRows < list.rows && any.any { all -> all.all { (_, meets) -> meets(null) } }) throw NoValue()
                return records.size.toDouble()
            }
            val found = records.map { list.get(it, field) }
            if (name != "GET") return total(name, found) { aggregate(name, it) }
            if (found.size != 1) throw Fail(if (found.isEmpty()) VALUE else NUM)
            return found[0] ?: throw NoValue()
        }

        private fun aggregate(name: String, x: List<Double>): Any = when (name) {
            "SUM" -> x.sum()
            "PRODUCT" -> if (x.isEmpty()) 0.0 else x.fold(1.0) { a, b -> a * b }
            "SUMSQ" -> x.sumOf { it * it }
            "AVERAGE" -> if (x.isEmpty()) DIV0 else x.sum() / x.size
            "MIN" -> x.minOrNull() ?: 0.0
            "MAX" -> x.maxOrNull() ?: 0.0
            "MEDIAN" -> if (x.isEmpty()) NUM else x.sorted().let { (it[(it.size - 1) / 2] + it[it.size / 2]) / 2 }
            "MODE", "MODE.SNGL" -> FormulaStats.modes(x)[0]
            "AVEDEV" -> FormulaStats.averageDeviation(x)
            "DEVSQ" -> FormulaStats.squares(x)
            "GEOMEAN" -> FormulaStats.geometricMean(x)
            "HARMEAN" -> FormulaStats.harmonicMean(x)
            "SKEW", "SKEW.P" -> FormulaStats.skew(x, whole = name == "SKEW.P")
            "KURT" -> FormulaStats.kurtosis(x)
            else -> {
                val whole = name.endsWith("P")
                if (x.size < (if (whole) 1 else 2)) DIV0 else {
                    val mean = x.average()
                    val v = x.sumOf { (it - mean) * (it - mean) } / (if (whole) x.size else x.size - 1)
                    if (name.startsWith("VAR")) v else sqrt(v)
                }
            }
        }

        /** Hands over all values in the arguments from [first] on, and whether each is from a range. */
        private inline fun values(first: Int = 0, each: (Any?, Boolean) -> Unit) {
            for (i in first until args.size) {
                val x = raw(i)
                if (x is Grid) visit(x) { each(it, true) } else each(x, false)
            }
        }

        private inline fun visit(g: Grid, each: (Any?) -> Unit) {
            for (r in 0 until g.usedRows) for (c in 0 until g.usedCols) each(g.get(r, c))
        }

        /** The numbers in some arguments: of a range only what is a number, of a value given also what can be taken for one. */
        private fun numbers(which: IntRange): List<Double> {
            val out = ArrayList<Double>()
            for (i in which) {
                val x = raw(i)
                if (x is Grid) visit(x) { if (it is Double) out.add(it) else if (it is FormulaError) throw Fail(it) } else out.add(Values.number(x))
            }
            return out
        }

        /** The pairs of numbers at the same place in two arguments; a place where either has something else is passed over. */
        private fun pairs(i: Int, k: Int): FormulaStats.Pairs {
            val a = arrays { grid(i) }
            val b = arrays { grid(k) }
            if (a.rows.toLong() * a.cols != b.rows.toLong() * b.cols) throw Fail(NA)
            val x = ArrayList<Double>()
            val y = ArrayList<Double>()
            fun add(p: Any?, q: Any?) {
                (p as? FormulaError ?: q as? FormulaError)?.let { throw Fail(it) }
                if (p is Double && q is Double) {
                    x.add(p)
                    y.add(q)
                }
            }
            if (a.rows == b.rows) {
                for (r in 0 until max(a.usedRows, b.usedRows)) for (c in 0 until max(a.usedCols, b.usedCols)) add(a.get(r, c), b.get(r, c))
            } else {
                if (a.rows.toLong() * a.cols > FormulaArrays.MAX_CELLS) throw NoValue()
                for (n in 0 until a.rows * a.cols) add(a.get(n / a.cols, n % a.cols), b.get(n / b.cols, n % b.cols))
            }
            return FormulaStats.Pairs(x, y)
        }

        /** The line through known values, where argument [free] says whether it may have a base of its own. */
        private fun fit(free: Int, curved: Boolean) = FormulaStats.Fit(grid(0), if (omitted(1)) null else grid(1), omitted(free) || Values.truth(v(free)), curved)

        /** Functions of a list and one more number. */
        private fun ranked(name: String, x: List<Double>, k: Double): Double = when (name) {
            "LARGE", "SMALL" -> {
                val list = x.sorted()
                val i = ceil(k)
                if (!(i >= 1 && i <= list.size)) throw Fail(NUM) else list[if (name == "SMALL") i.toInt() - 1 else list.size - i.toInt()]
            }
            "TRIMMEAN" -> FormulaStats.trimMean(x, k)
            "PERCENTILE", "PERCENTILE.INC", "PERCENTILE.EXC" -> FormulaStats.percentile(x, k, inclusive = name != "PERCENTILE.EXC")
            else -> FormulaStats.quartile(x, k, inclusive = name != "QUARTILE.EXC")
        }

        private fun aggregateFunction(): Any {
            val which = truncate(n(0)).toInt() - 1
            val name = AGGREGATES.getOrNull(which) ?: throw Fail(VALUE)
            val option = truncate(n(1, 0.0)).toInt()
            if (option !in 0..7) throw Fail(VALUE)
            // The last six take an array and one more number.
            val list = which >= 13
            if (list && args.size != 4) throw Fail(VALUE)
            val found = ArrayList<Any?>()
            for (i in 2 until if (list) 3 else args.size) {
                val g = arrays { any(i) }
                if (!list && g !is AreaGrid) throw Fail(VALUE)
                if (g is AreaGrid) shownCells(g, hidden = option % 2 == 0, nested = option >= 4, found) else visit(g) { found.add(it) }
            }
            if (option in intArrayOf(2, 3, 6, 7)) found.removeAll { it is FormulaError }
            return total(name, found) { x -> if (list) ranked(name, x, Values.number(arrays { one(3) })) else aggregate(name, x) }
        }

        /** What a function that SUBTOTAL and AGGREGATE stand for makes of the values of some cells. */
        private inline fun total(name: String, found: List<Any?>, work: (List<Double>) -> Any): Any {
            if (name == "COUNTA") return found.count { it != null }.toDouble()
            if (name == "COUNT") return found.count { it is Double }.toDouble()
            (found.firstOrNull { it is FormulaError } as FormulaError?)?.let { throw Fail(it) }
            return work(found.filterIsInstance<Double>())
        }

        /** The number in each cell of an argument, for functions that pair them with those of another. */
        private fun each(i: Int): List<Double> {
            val g = arrays { grid(i) }
            // What Excel makes of a blank cell among them is not documented.
            if (g.usedRows < g.rows || g.usedCols < g.cols) throw NoValue()
            val out = ArrayList<Double>()
            visit(g) { if (it == null) throw NoValue() else if (it is Double) out.add(it) else throw Fail(it as? FormulaError ?: VALUE) }
            return out
        }

        /** Adds the values of [g] to [found]: those of [hidden] rows and of [nested] subtotals only if asked for. */
        private fun shownCells(g: AreaGrid, hidden: Boolean, nested: Boolean, found: ArrayList<Any?>) {
            for (r in 0 until g.usedRows) {
                val row = g.area.r0 + r
                // A row hidden by a filter never counts, but one hidden by hand may, and which it is cannot be told.
                if (at.run.cells.isHidden(g.area.sheet, row)) if (hidden) throw NoValue() else continue
                for (c in 0 until g.usedCols) {
                    if (nested || at.run.cells.formula(g.area.sheet, row, g.area.c0 + c)?.isSubtotal != true) found.add(g.get(r, c))
                }
            }
        }

        private fun subtotal(): Any {
            val code = truncate(n(0)).toInt()
            val name = SUBTOTALS.getOrNull((if (code > 100) code - 100 else code) - 1) ?: throw Fail(VALUE)
            val found = ArrayList<Any?>()
            for (i in 1 until args.size) shownCells(cells(i), hidden = code <= 100, nested = false, found)
            return total(name, found) { aggregate(name, it) }
        }

        /** Finds the cells that meet all pairs of a range and a criterion from argument [first] on, up to [end]; blank ones past those in use come together. */
        private inline fun matching(first: Int, end: Int = args.size, extra: Grid? = null, each: (Int, Int, Long) -> Unit) {
            if ((end - first) % 2 != 0) throw Fail(VALUE)
            val ranges = (first until end step 2).map { cells(it) }
            val tests = (first until end step 2).map { Criteria(Values.scalar(raw(it + 1), at)) }
            if (ranges.any { it.rows != ranges[0].rows || it.cols != ranges[0].cols }) throw Fail(VALUE)
            val all = if (extra == null) ranges else ranges + extra
            val usedRows = min(ranges[0].rows, all.maxOf { it.usedRows })
            val usedCols = min(ranges[0].cols, all.maxOf { it.usedCols })
            for (r in 0 until usedRows) for (c in 0 until usedCols) {
                if (ranges.indices.all { tests[it].meets(ranges[it].get(r, c)) }) each(r, c, 1)
            }
            val rest = ranges[0].rows.toLong() * ranges[0].cols - usedRows.toLong() * usedCols
            if (rest > 0 && tests.all { it.meets(null) }) each(-1, -1, rest)
        }

        private fun summed(from: AreaGrid, first: Int, end: Int, name: String): Any {
            if (name.endsWith("IFS")) cells(first).let { if (it.rows != from.rows || it.cols != from.cols) throw Fail(VALUE) }
            val found = ArrayList<Double>()
            matching(first, end, from) { r, c, _ ->
                if (r >= 0) from.get(r, c).let { if (it is Double) found.add(it) else if (it is FormulaError) throw Fail(it) }
            }
            return aggregate(name.removeSuffix("S").removeSuffix("IF"), found)
        }

        // -------------------------------------------------------------- lookups

        /** A column, going [down], or a row of a grid. */
        private class Line(val g: Grid, val down: Boolean, val k: Int) {
            val used = if (down) g.usedRows else g.usedCols
            fun get(i: Int): Any? = if (down) g.get(i, k) else g.get(k, i)
        }

        private fun same(a: Any?, b: Any?) = a != null && b != null && a.javaClass == b.javaClass

        private fun exactly(x: Any?, line: Line, wild: Boolean): Int {
            val key = key(x ?: 0.0)
            if (wild && x is String && x.any { it == '*' || it == '?' || it == '~' }) {
                val c = Criteria("=$x")
                return (0 until line.used).firstOrNull { i -> line.get(i).let { it is String && c.meets(it) } } ?: -1
            }
            val g = line.g
            if (g !is AreaGrid || !line.down || line.used < 16) return (0 until line.used).firstOrNull { i -> line.get(i)?.let { key(it) } == key } ?: -1
            // Many formulas look things up in the same column.
            val column = g.area.copy(c0 = g.area.c0 + line.k, c1 = g.area.c0 + line.k)
            val map = at.run.lookups.getOrPut(column) {
                HashMap<Any, Int>(line.used * 2).also { m -> for (i in 0 until line.used) line.get(i)?.let { key(it) }?.let { if (it !in m) m[it] = i } }
            }
            return map[key] ?: -1
        }

        private fun key(v: Any): Any = if (v is String) v.lowercase() else if (v == 0.0) 0.0 else v

        /** In values going up, the last that is not above [x]. */
        private fun upTo(x: Any?, line: Line): Int {
            val key = x ?: 0.0
            var found = -1
            for (i in 0 until line.used) {
                val y = line.get(i)
                if (!same(y, key)) continue
                if (Values.compare(y, key) > 0) break
                found = i
            }
            return found
        }

        /** In values going down, the last that is not below [x]. */
        private fun downTo(x: Any?, line: Line): Int {
            val key = x ?: 0.0
            var found = -1
            for (i in 0 until line.used) {
                val y = line.get(i)
                if (!same(y, key)) continue
                if (Values.compare(y, key) < 0) break
                found = i
            }
            return found
        }

        /**
         * Where in the row or column [g] the first argument is, as XLOOKUP and XMATCH look for it; -1 when it is nowhere.
         * How to compare and which way to go are the arguments at [modeAt] and [searchAt].
         */
        private fun found(g: Grid, modeAt: Int, searchAt: Int): Int {
            val x = v(0)
            val line = Line(g, g.cols == 1, 0)
            val mode = truncate(n(modeAt, 0.0)).toInt()
            // 3 is for regular expressions, of which Excel has its own kind.
            if (mode == 3) throw NoValue()
            val search = truncate(n(searchAt, 1.0)).toInt()
            if (mode !in -1..2 || abs(search) !in 1..2) throw Fail(VALUE)
            val back = search < 0
            var i = if (mode != 2 && !back) exactly(x, line, wild = false) else {
                val c = if (mode == 2 && x is String) Criteria("=$x") else null
                val order = if (back) (line.used - 1 downTo 0) else (0 until line.used)
                order.firstOrNull { k -> line.get(k).let { y -> if (c != null) y is String && c.meets(y) else same(y, x ?: 0.0) && Values.compare(y, x) == 0 } } ?: -1
            }
            if (i < 0 && (mode == 1 || mode == -1)) {
                // The nearest value on one side, in any order.
                for (k in 0 until line.used) {
                    val y = line.get(k)
                    if (!same(y, x ?: 0.0) || Values.compare(y, x) * mode < 0) continue
                    if (i < 0 || Values.compare(y, line.get(i)) * mode < 0) i = k
                }
            }
            return i
        }

        private fun xlookup(): Any? {
            val g = arrays { grid(1) }
            if (g.rows > 1 && g.cols > 1) throw Fail(VALUE)
            val down = g.cols == 1
            val i = found(g, 4, 5)
            if (i < 0) return if (args.size > 3) raw(3) else NA
            val r = arrays { grid(2) }
            if ((if (down) r.rows else r.cols) != (if (down) g.rows else g.cols)) throw Fail(VALUE)
            if (down && r.cols == 1) return r.get(i, 0)
            if (!down && r.rows == 1) return r.get(0, i)
            if (r !is AreaGrid) throw NoValue()
            return if (down) r.part(i, 0, i, r.cols - 1) else r.part(0, i, r.rows - 1, i)
        }

        private fun offset(): Any {
            val from = cells(0).area
            fun whole(i: Int): Long = truncate(Values.number(one(i))).coerceIn(-1e9, 1e9).toLong()
            /** First and last of the rows or columns: [size] of them, counted backwards when it is below zero. */
            fun line(start: Long, size: Long, count: Int): Pair<Int, Int> {
                if (size == 0L) throw Fail(REF)
                val a = if (size > 0) start else start + size + 1
                val b = if (size > 0) start + size - 1 else start
                if (a < 0 || b >= count) throw Fail(REF)
                return a.toInt() to b.toInt()
            }
            val (r0, r1) = line(from.r0 + whole(1), if (omitted(3)) from.r1 - from.r0 + 1L else whole(3), SheetBuilder.MAX_ROWS)
            val (c0, c1) = line(from.c0 + whole(2), if (omitted(4)) from.c1 - from.c0 + 1L else whole(4), SheetBuilder.MAX_COLS)
            return at.run.found(CellArea(from.sheet, r0, c0, r1, c1))
        }

        /** [g] made as large as [model], as SUMIF takes the cells it adds up; the parser has done so where it could. */
        private fun like(g: AreaGrid, model: AreaGrid): AreaGrid {
            if (g.rows == model.rows && g.cols == model.cols) return g
            val a = g.area
            return at.run.found(a.copy(r1 = min(a.r0 + model.rows, SheetBuilder.MAX_ROWS) - 1, c1 = min(a.c0 + model.cols, SheetBuilder.MAX_COLS) - 1))
        }

        private fun index(): Any? {
            val g = arrays { grid(0) }
            var r = truncate(n(1)).toInt()
            var c = if (args.size > 2) truncate(n(2)).toInt() else 0
            if (args.size == 2 && g.rows == 1) {
                c = r
                r = 0
            }
            if (r < 0 || c < 0) throw Fail(VALUE)
            if (r > g.rows || c > g.cols) throw Fail(REF)
            if (g is AreaGrid) return g.part(max(r - 1, 0), max(c - 1, 0), if (r == 0) g.rows - 1 else r - 1, if (c == 0) g.cols - 1 else c - 1)
            if ((r == 0 && g.rows > 1) || (c == 0 && g.cols > 1)) throw NoValue()
            return g.get(max(r - 1, 0), max(c - 1, 0))
        }
    }

    private val SUBTOTALS = listOf("AVERAGE", "COUNT", "COUNTA", "MAX", "MIN", "PRODUCT", "STDEV", "STDEVP", "SUM", "VAR", "VARP")
    private val AGGREGATES = SUBTOTALS + listOf("MEDIAN", "MODE", "LARGE", "SMALL", "PERCENTILE.INC", "QUARTILE.INC", "PERCENTILE.EXC", "QUARTILE.EXC")
    private val SPACES = Regex(" +")
    private val WINDOWS = charset("windows-1252")
}

/** What COUNTIF and the like ask of a cell: a value, or text such as ">5", "<>x" or "a*". */
internal class Criteria(criterion: Any?) {
    private val op: String
    private val target: Any?
    private val pattern: Regex?

    init {
        val c = criterion ?: 0.0
        if (c is String) {
            op = OPS.firstOrNull { c.startsWith(it) } ?: ""
            val rest = c.substring(op.length)
            target = Values.parse(rest) ?: when (rest.uppercase()) {
                "TRUE" -> true
                "FALSE" -> false
                else -> FormulaError.entries.firstOrNull { it.code == rest.uppercase() } ?: rest
            }
        } else {
            op = ""
            target = c
        }
        pattern = if (target is String && op in EQUALS && target.any { it == '*' || it == '?' || it == '~' }) pattern(target) else null
    }

    fun meets(v: Any?): Boolean = when (op) {
        "", "=" -> equal(v)
        "<>" -> !equal(v)
        else -> {
            val t = target
            if (v == null || t == null || v is FormulaError || t is FormulaError || v.javaClass != t.javaClass) false else {
                val c = Values.compare(v, t)
                when (op) {
                    "<" -> c < 0
                    ">" -> c > 0
                    "<=" -> c <= 0
                    else -> c >= 0
                }
            }
        }
    }

    private fun equal(v: Any?): Boolean {
        val t = target
        if (t == "") return if (op.isEmpty()) v == null || v == "" else v == null
        return when {
            v == null -> false
            v is FormulaError || t is FormulaError -> v == t
            pattern != null -> v is String && pattern.matches(v)
            t is Double && v is String -> Values.parse(v)?.let { Values.compare(it, t) == 0 } ?: false
            v.javaClass != t!!.javaClass -> false
            else -> Values.compare(v, t) == 0
        }
    }

    companion object {
        private val OPS = listOf("<=", ">=", "<>", "<", ">", "=")
        private val EQUALS = listOf("", "=", "<>")

        /** What a condition of DSUM and the like asks: as a [Criteria], but a text without a sign is what others begin with. */
        fun ofList(condition: Any): (Any?) -> Boolean {
            if (condition is FormulaError || condition == "") throw NoValue()
            val plain = Criteria(condition)
            val text = plain.target as? String ?: return plain::meets
            if (plain.op.isEmpty()) return Criteria("=$text*")::meets
            if (plain.op != "<>" || text.isEmpty()) return plain::meets
            // Whether this too is about how texts begin is not documented.
            val begins = Criteria("=$text*")
            return { v -> plain.meets(v).also { if (it && begins.meets(v)) throw NoValue() } }
        }

        /** `*` stands for any text, `?` for any character; `~` takes the next one as it is. */
        private fun pattern(s: String): Regex {
            val sb = StringBuilder()
            var i = 0
            while (i < s.length) {
                val c = s[i]
                when {
                    c == '~' && i + 1 < s.length -> sb.append(Regex.escape(s[++i].toString()))
                    c == '*' -> sb.append(".*")
                    c == '?' -> sb.append('.')
                    else -> sb.append(Regex.escape(c.toString()))
                }
                i++
            }
            return Regex(sb.toString(), setOf(RegexOption.IGNORE_CASE, RegexOption.DOT_MATCHES_ALL))
        }

        /** Where [what], which may have wildcards, is first found in [within], from [from] on; -1 if it is not. */
        fun search(what: String, within: String, from: Int): Int =
            if (what.none { it == '*' || it == '?' || it == '~' }) within.indexOf(what, from, ignoreCase = true)
            else pattern(what).find(within, from)?.range?.first ?: -1
    }
}

/** Dates as Excel counts them: day 1 is 1 January 1900, and there is a 29 February 1900; or day 0 is 1 January 1904. */
internal class FormulaDates(private val date1904: Boolean) {
    private fun checked(serial: Double): Double = floor(serial).also { if (it < 0 || it > LAST) throw Fail(NUM) }

    /** Year, month and day. */
    fun civil(serial: Double): IntArray {
        val n = checked(serial).toLong()
        if (date1904) return civilOf(n + DAYS_1904)
        if (n == 0L) return intArrayOf(1900, 1, 0)
        if (n == 60L) return intArrayOf(1900, 2, 29)
        return civilOf(n - DAYS_1900 + if (n < 60) 1 else 0)
    }

    /** The day of a date, whose month and day may be out of their bounds. */
    fun serial(year: Double, month: Double, day: Double): Double {
        if (abs(month) > 1e6 || abs(day) > 1e8) throw Fail(NUM)
        val months = year * 12 + month - 1
        val y = floor(months / 12)
        if (y !in 1899.0..9999.0) throw Fail(NUM)
        val days = daysOf(y.toLong(), (months - y * 12).toInt() + 1) + day.toLong() - 1
        val n = if (date1904) days - DAYS_1904 else (days + DAYS_1900).let { if (it <= 60) it - 1 else it }
        if (n < 0 || n > LAST) throw Fail(NUM)
        return n.toDouble()
    }

    /** 0 for Sunday. */
    fun weekday(serial: Double): Int = ((checked(serial).toLong() + (if (date1904) 1462 else 0) + 6) % 7).toInt()

    /** The week of the year by one of WEEKNUM's ways of counting: 21 is that of ISO, the others begin a new week 1 on 1 January. */
    fun week(serial: Double, type: Int): Double {
        val day = checked(serial)
        if (type == 21) {
            // The week belongs to the year that has its Thursday.
            val thursday = day - (weekday(day) + 6) % 7 + 3
            return floor((thursday - serial(civil(thursday)[0].toDouble(), 1.0, 1.0)) / 7) + 1
        }
        val first = when (type) {
            1, 17 -> 0
            2 -> 1
            in 11..16 -> type - 10
            else -> throw Fail(NUM)
        }
        val start = serial(civil(day)[0].toDouble(), 1.0, 1.0)
        return floor((day - start + (weekday(start) - first + 7) % 7) / 7) + 1
    }

    private fun lastOfMonth(d: IntArray) = d[2] == lengthOf(d[0], d[1])

    private fun lengthOf(year: Int, month: Int): Int = when (month) {
        // By Excel's calendar 1900 had a leap day.
        2 -> if (leap(year)) 29 else 28
        4, 6, 9, 11 -> 30
        else -> 31
    }

    private fun leap(year: Int) = year % 4 == 0 && (year % 100 != 0 || year % 400 == 0) || year == 1900 && !date1904

    /** Days between dates of a year of twelve months of 30 days, as DAYS360 counts them. */
    fun days360(from: Double, to: Double, european: Boolean): Int {
        val a = civil(from)
        val b = civil(to)
        val first = if (a[2] > 30 || !european && lastOfMonth(a)) 30 else a[2]
        // In the American way the 31st is the first of the next month after a start before the 30th.
        val last = if (b[2] == 31 && (european || first == 30)) 30 else b[2]
        return (b[0] - a[0]) * 360 + (b[1] - a[1]) * 30 + last - first
    }

    /** Days between dates by one of Excel's bases: 0 and 4 have months of 30 days, the others are of the calendar. */
    fun days(from: Double, to: Double, basis: Double): Double {
        if (basis != 0.0 && basis != 4.0) return floor(to) - floor(from)
        val a = civil(from)
        val b = civil(to)
        var first = a[2]
        var last = b[2]
        if (basis == 4.0) {
            first = minOf(first, 30)
            last = minOf(last, 30)
        } else if (first >= 30) {
            first = 30
            last = minOf(last, 30)
        } else if (a[1] == 2 && lastOfMonth(a)) {
            first = 30
            if (b[1] == 2 && lastOfMonth(b)) last = 30
        }
        return (b[0] - a[0]) * 360.0 + (b[1] - a[1]) * 30 + last - first
    }

    /** The part of a year between two dates, whichever is first. */
    fun years(one: Double, other: Double, basis: Double): Double {
        val from = minOf(checked(one), checked(other))
        val to = maxOf(checked(one), checked(other))
        val year = when (basis) {
            0.0, 2.0, 4.0 -> 360.0
            3.0 -> 365.0
            1.0 -> yearOf(civil(from), civil(to))
            else -> throw Fail(NUM)
        }
        return if (from == to) 0.0 else days(from, to, basis) / year
    }

    /** How long a year is between two dates: that of one with 29 February in it, or the average of several. */
    private fun yearOf(a: IntArray, b: IntArray): Double {
        val within = a[0] == b[0] || a[0] + 1 == b[0] && (a[1] > b[1] || a[1] == b[1] && a[2] >= b[2])
        if (!within) return (a[0]..b[0]).sumOf { if (leap(it)) 366.0 else 365.0 } / (b[0] - a[0] + 1)
        val leapDay = a[0] == b[0] && leap(a[0]) || leap(a[0]) && a[1] <= 2 || leap(b[0]) && (b[1] > 2 || b[1] == 2 && b[2] == 29)
        return if (leapDay) 366.0 else 365.0
    }

    /** The date [months] before [serial]; the last day of a month stays one. */
    fun monthsBefore(serial: Double, months: Double): Double {
        val d = civil(serial)
        val end = serial(d[0].toDouble(), d[1] - months + 1, 0.0)
        return if (lastOfMonth(d)) end else minOf(serial(d[0].toDouble(), d[1] - months, d[2].toDouble()), end)
    }

    /** The same day [months] after [serial], or the last of a month that has no such day. */
    fun monthsAfter(serial: Double, months: Double): Double {
        val d = civil(serial)
        return minOf(serial(d[0].toDouble(), d[1] + months, d[2].toDouble()), serial(d[0].toDouble(), d[1] + months + 1, 0.0))
    }

    fun between(from: Double, to: Double, unit: String): Double {
        if (floor(from) > floor(to)) throw Fail(NUM)
        val (y0, m0, d0) = civil(from)
        val (y1, m1, d1) = civil(to)
        val months = (y1 - y0) * 12 + m1 - m0 - (if (d1 < d0) 1 else 0)
        return when (unit.uppercase()) {
            "D" -> floor(to) - floor(from)
            "M" -> months.toDouble()
            "Y" -> (months / 12).toDouble()
            "YM" -> (months % 12).toDouble()
            "MD" -> floor(to) - serial(y1.toDouble(), m1 - (if (d1 < d0) 1.0 else 0.0), d0.toDouble())
            "YD" -> floor(to) - serial(y1 - (if (m1 < m0 || (m1 == m0 && d1 < d0)) 1.0 else 0.0), m0.toDouble(), d0.toDouble())
            else -> throw Fail(NUM)
        }
    }

    private companion object {
        val NUM = FormulaError.NUM
        const val LAST = 2_958_465.0 // 31 December 9999

        /** Days from 1 January 1970 back to day 0, and on to it. */
        const val DAYS_1900 = 25_569L
        const val DAYS_1904 = -24_107L

        /** Days from 1 January 1970 to the first of a month. */
        fun daysOf(year: Long, month: Int): Long {
            val y = if (month <= 2) year - 1 else year
            val era = Math.floorDiv(y, 400L)
            val yoe = y - era * 400
            val doy = (153 * (month + (if (month > 2) -3 else 9)) + 2) / 5
            return era * 146_097 + yoe * 365 + yoe / 4 - yoe / 100 + doy - 719_468
        }

        fun civilOf(days: Long): IntArray {
            val z = days + 719_468
            val era = Math.floorDiv(z, 146_097L)
            val doe = z - era * 146_097
            val yoe = (doe - doe / 1460 + doe / 36_524 - doe / 146_096) / 365
            val doy = doe - (365 * yoe + yoe / 4 - yoe / 100)
            val mp = (5 * doy + 2) / 153
            val m = (if (mp < 10) mp + 3 else mp - 9).toInt()
            return intArrayOf((yoe + era * 400 + if (m <= 2) 1 else 0).toInt(), m, (doy - (153 * mp + 2) / 5 + 1).toInt())
        }
    }
}
