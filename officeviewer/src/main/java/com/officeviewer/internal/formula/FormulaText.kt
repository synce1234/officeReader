package com.officeviewer.internal.formula

import com.officeviewer.internal.SheetBuilder

/** What can be told from a formula's text without working it out: its references and function names. */
internal object FormulaText {

    /** A cell of a reference. A whole column has no [row] (-1) and a whole row no [col]. */
    class Part(val row: Int, val col: Int, val rowAbs: Boolean, val colAbs: Boolean, private val lower: Boolean) {
        fun at(row: Int, col: Int) = Part(row, col, rowAbs, colAbs, lower)

        override fun toString(): String {
            val sb = StringBuilder(8)
            if (col >= 0) {
                if (colAbs) sb.append('$')
                val name = columnName(col)
                sb.append(if (lower) name.lowercase() else name)
            }
            if (row >= 0) {
                if (rowAbs) sb.append('$')
                sb.append(row + 1)
            }
            return sb.toString()
        }
    }

    fun columnName(index: Int): String {
        val sb = StringBuilder(3)
        var n = index + 1
        while (n > 0) {
            n--
            sb.append('A' + n % 26)
            n /= 26
        }
        return sb.reverse().toString()
    }

    /** The cell at a row and column, counted from 1, as ADDRESS writes it: C2, or R2C3 without [a1]. Null when there is none. */
    fun address(row: Double, col: Double, rowAbs: Boolean, colAbs: Boolean, a1: Boolean): String? {
        if (row < 1 || row > SheetBuilder.MAX_ROWS || col < 1 || col > SheetBuilder.MAX_COLS) return null
        val r = row.toInt()
        val c = col.toInt()
        if (a1) return Part(r - 1, c - 1, rowAbs, colAbs, false).toString()
        return (if (rowAbs) "R$r" else "R[$r]") + (if (colAbs) "C$c" else "C[$c]")
    }

    private val PLAIN_SHEET = Regex("""[\p{L}_][\p{L}\p{N}_.]*""")

    /** What a reference to the sheet [name] begins with, in quotes where it needs them. */
    fun sheetPrefix(name: String): String =
        if (PLAIN_SHEET.matches(name) && !LIKE_R1C1.matches(name) && part(name)?.let { it.row >= 0 && it.col >= 0 } != true) "$name!" else "'${name.replace("'", "''")}'!"

    fun isWordChar(c: Char) = c.isLetterOrDigit() || c == '_' || c == '.' || c == '$' || c == '\\' || c == '?'

    /** Reads "B7", "$B$7", "B" or "7" as a part of a reference; null for any other word. */
    fun part(word: String): Part? {
        var i = 0
        val firstAbs = word.startsWith('$')
        if (firstAbs) i++
        val letters = i
        var col = 0
        while (i < word.length && (word[i] in 'A'..'Z' || word[i] in 'a'..'z')) {
            if (i - letters == 3) return null
            col = col * 26 + (word[i].uppercaseChar() - 'A' + 1)
            i++
        }
        val hasCol = i > letters
        if (hasCol && col > SheetBuilder.MAX_COLS) return null
        val lower = hasCol && word[letters] in 'a'..'z'
        if (i == word.length) return if (hasCol) Part(-1, col - 1, false, firstAbs, lower) else null
        val secondAbs = hasCol && word[i] == '$'
        if (secondAbs) i++
        if (word.length - i !in 1..7) return null
        var row = 0
        while (i < word.length) {
            if (word[i] !in '0'..'9') return null
            row = row * 10 + (word[i] - '0')
            i++
        }
        if (row !in 1..SheetBuilder.MAX_ROWS) return null
        return Part(row - 1, col - 1, if (hasCol) secondAbs else firstAbs, hasCol && firstAbs, lower)
    }

    /** Index after the text in quotes that starts at [i]; a doubled quote stands for one. */
    fun quoteEnd(s: String, i: Int): Int {
        val q = s[i]
        var k = i + 1
        while (k < s.length) {
            if (s[k] == q) {
                if (k + 1 < s.length && s[k + 1] == q) k++ else return k + 1
            }
            k++
        }
        return s.length
    }

    /** Index after the bracket that starts at [i], such as `[[#This Row],[Price]]`. */
    fun bracketEnd(s: String, i: Int): Int {
        var depth = 0
        var k = i
        while (k < s.length) {
            when (s[k]) {
                '\'' -> k++ // Escapes the next character.
                '[' -> depth++
                ']' -> if (--depth == 0) return k + 1
            }
            k++
        }
        return s.length
    }

    /**
     * The formula with each reference replaced by what [change] returns; null leaves it. It gets the name of
     * the sheet the reference is to, if it names one, and its one or two parts.
     */
    fun mapReferences(formula: String, change: (sheet: String?, a: Part, b: Part?) -> String?): String {
        val out = StringBuilder(formula.length + 8)
        var changed = false
        var sheet: String? = null
        walk(formula, { from, to -> out.append(formula, from, to) }) { from, to, kind ->
            val word = formula.substring(from, to)
            when (kind) {
                Kind.SHEET -> {
                    sheet = sheetName(word)
                    out.append(word)
                }
                Kind.FUNCTION, Kind.OTHER -> {
                    sheet = null
                    out.append(word)
                }
                Kind.REFERENCE -> {
                    val colon = word.indexOf(':')
                    val a = part(if (colon < 0) word else word.substring(0, colon))!!
                    val next = change(sheet, a, if (colon < 0) null else part(word.substring(colon + 1)))
                    if (next != null && next != word) changed = true
                    out.append(next ?: word)
                    sheet = null
                }
            }
        }
        return if (changed) out.toString() else formula
    }

    /**
     * The formula with each reference to a table's cells replaced by what [change] returns; null leaves it. It gets
     * the table's name, or null when there is none, as in `[@Price]`, and what is between the outer brackets.
     * Tables of other workbooks are left out.
     */
    fun mapTables(formula: String, change: (table: String?, inner: String) -> String?): String {
        if ('[' !in formula) return formula
        val out = StringBuilder(formula.length + 8)
        val parameters = optionals(formula)
        var i = 0
        while (i < formula.length) {
            val c = formula[i]
            var e = i + 1
            if (c == '"' || c == '\'') e = quoteEnd(formula, i) else if (i in parameters) e = bracketEnd(formula, i) else if (c == '[' || isWordChar(c)) {
                var open = i
                while (open < formula.length && isWordChar(formula[open])) open++
                e = open
                if (open < formula.length && formula[open] == '[') {
                    e = bracketEnd(formula, open)
                    var k = e
                    while (k < formula.length && isWordChar(formula[k])) k++
                    val outside = (k < formula.length && formula[k] == '!') || (i > 0 && formula[i - 1] == '!')
                    if (!outside && e - open >= 2 && formula[e - 1] == ']') {
                        val next = change(if (open == i) null else formula.substring(i, open), formula.substring(open + 1, e - 1))
                        if (next != null) {
                            out.append(next)
                            i = e
                            continue
                        }
                    }
                }
            }
            out.append(formula, i, e)
            i = e
        }
        return out.toString()
    }

    /** "Sheet1!" or "'Tháng 1'!" without its quotes and mark. */
    fun sheetName(prefix: String): String {
        val s = prefix.removeSuffix("!")
        return if (s.startsWith('\'')) s.substring(1, s.length - 1).replace("''", "'") else s
    }

    private enum class Kind { SHEET, FUNCTION, REFERENCE, OTHER }

    /** Goes over the words of a formula; what is between them goes to [plain]. */
    private inline fun walk(s: String, plain: (Int, Int) -> Unit, word: (Int, Int, Kind) -> Unit) {
        var i = 0
        while (i < s.length) {
            val c = s[i]
            if (c == '"') {
                val e = quoteEnd(s, i)
                plain(i, e)
                i = e
            } else if (c == '\'') {
                val e = quoteEnd(s, i)
                if (e < s.length && s[e] == '!') {
                    word(i, e + 1, Kind.SHEET)
                    i = e + 1
                } else {
                    plain(i, e)
                    i = e
                }
            } else if (c == '[') {
                // Another workbook, with its sheet, or a column of a table.
                var e = bracketEnd(s, i)
                var k = e
                while (k < s.length && isWordChar(s[k])) k++
                if (k < s.length && s[k] == '!') {
                    e = k + 1
                    word(i, e, Kind.SHEET)
                } else {
                    plain(i, e)
                }
                i = e
            } else if (c == '#' && s.getOrNull(i + 1)?.isLetter() == true) {
                var e = i + 1
                while (e < s.length && (s[e].isLetterOrDigit() || s[e] == '/')) e++
                if (e < s.length && (s[e] == '!' || s[e] == '?') && e > i + 1) e++
                word(i, e, Kind.OTHER)
                i = e
            } else if (isWordChar(c)) {
                var e = i + 1
                while (e < s.length && isWordChar(s[e])) e++
                var kind = Kind.OTHER
                if (e < s.length && s[e] == '!') {
                    e++
                    kind = Kind.SHEET
                } else if (e < s.length && s[e] == '(') {
                    kind = Kind.FUNCTION
                } else if (e < s.length && s[e] == '[') {
                    kind = Kind.OTHER
                } else {
                    val a = part(s.substring(i, e))
                    if (a != null) {
                        val e2 = secondEnd(s, e, a)
                        if (e2 > 0) {
                            // "Q1:Q4!A1" names the sheets from Q1 to Q4.
                            if (e2 < s.length && s[e2] == '!') e = e2 + 1 else { e = e2; kind = Kind.REFERENCE }
                        } else if (a.row >= 0 && a.col >= 0) {
                            kind = Kind.REFERENCE
                        }
                    }
                }
                word(i, e, kind)
                i = e
            } else {
                plain(i, i + 1)
                i++
            }
        }
    }

    /** Where the second half of a range starting with [a] ends, when a colon follows at [at]; else 0. */
    fun secondEnd(s: String, at: Int, a: Part): Int {
        if (at >= s.length || s[at] != ':') return 0
        var e = at + 1
        while (e < s.length && isWordChar(s[e])) e++
        val b = part(s.substring(at + 1, e)) ?: return 0
        val same = (a.row >= 0) == (b.row >= 0) && (a.col >= 0) == (b.col >= 0)
        return if (same && !(e < s.length && s[e] == '(')) e else 0
    }

    // ------------------------------------------------------------------ newer functions

    /** Functions newer than the file format: files hold them with a prefix that nobody types or sees. */
    private val NEWER = (
        "ACOT ACOTH AGGREGATE ARABIC ARRAYTOTEXT BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV BITAND BITLSHIFT " +
            "BITOR BITRSHIFT BITXOR BYCOL BYROW CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT " +
            "CHISQ.TEST CHOOSECOLS CHOOSEROWS COMBINA CONCAT CONFIDENCE.NORM CONFIDENCE.T COT COTH COVARIANCE.P COVARIANCE.S CSC " +
            "CSCH DAYS DECIMAL DROP ENCODEURL ERF.PRECISE ERFC.PRECISE EXPAND EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST " +
            "FILTERXML FLOOR.MATH FLOOR.PRECISE FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT " +
            "FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE GAUSS HSTACK HYPGEOM.DIST IFNA IFS IMAGE IMCOSH " +
            "IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ISFORMULA ISOMITTED ISOWEEKNUM LAMBDA LET LOGNORM.DIST LOGNORM.INV " +
            "MAKEARRAY MAP MAXIFS MINIFS MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV " +
            "NUMBERVALUE PDURATION PERCENTILE.EXC PERCENTILE.INC PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI POISSON.DIST " +
            "QUARTILE.EXC QUARTILE.INC RANDARRAY RANK.AVG RANK.EQ REDUCE RRI SCAN SEC SECH SEQUENCE SHEET SHEETS SKEW.P SORTBY " +
            "STDEV.P STDEV.S SWITCH T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT " +
            "TOCOL TOROW UNICHAR UNICODE UNIQUE VAR.P VAR.S VSTACK WEBSERVICE WEIBULL.DIST WRAPCOLS WRAPROWS XLOOKUP XMATCH XOR " +
            "Z.TEST"
        ).split(' ').toHashSet()
    private const val PREFIX = "_xlfn."

    /** Two of them have a longer one. */
    private val SHEET_ONLY = setOf("FILTER", "SORT")
    private const val SHEET_PREFIX = "_xlfn._xlws."

    /** A formula of a file as people write it. */
    fun shown(formula: String): String {
        val row = TablePart.Item.THIS_ROW
        val text = if (!formula.contains(row.text, ignoreCase = true)) formula else {
            mapTables(formula) { name, inner -> TablePart.parse(inner)?.takeIf { row in it.items }?.let { "${name.orEmpty()}[${it.write(file = false)}]" } }
        }
        if (!text.contains(PREFIX, ignoreCase = true)) return text
        val plain = mapFunctions(mapNames(unfold(text)) { functionValue(it) }) {
            if (it.startsWith(SHEET_PREFIX, ignoreCase = true) && it.substring(SHEET_PREFIX.length).uppercase() in SHEET_ONLY) it.substring(SHEET_PREFIX.length)
            else if (it.startsWith(PREFIX, ignoreCase = true) && it.substring(PREFIX.length).uppercase() in NEWER) it.substring(PREFIX.length) else it
        }
        if (!plain.contains(VARIABLE, ignoreCase = true) && !plain.contains(OPTIONAL, ignoreCase = true)) return plain
        val out = StringBuilder(plain.length)
        walk(plain, { from, to -> out.append(plain, from, to) }) { from, to, _ ->
            val word = plain.substring(from, to)
            out.append(if (isOptional(word)) "[${variableName(word)}]" else variableName(word))
        }
        // Two names with a colon between that look like columns would not be known again.
        return out.toString().takeIf { variables(it).equals(plain, ignoreCase = true) } ?: plain
    }

    /** Files have this before the name of a function that stands for the function itself, as in BYROW(A1:C2,_xleta.SUM). */
    private const val VALUE = "_xleta."

    fun functionValue(word: String) = if (word.startsWith(VALUE, ignoreCase = true)) word.substring(VALUE.length) else word

    // ------------------------------------------------------------------ the names of LET and LAMBDA

    /** Files have this before each name that LET or LAMBDA gives. */
    private const val VARIABLE = "_xlpm."

    /** And this where LAMBDA says that a parameter may be left out, which people write as `[x]`. */
    private const val OPTIONAL = "_xlop."
    private val VARIABLE_NAME = Regex("""[\p{L}_\\][\p{L}\p{N}_.\\?]{0,254}""")
    private val LIKE_R1C1 = Regex("""R\d*(C\d*)?|C\d*|TRUE|FALSE""", RegexOption.IGNORE_CASE)

    fun variableName(word: String) = if (word.startsWith(VARIABLE, ignoreCase = true) || isOptional(word)) word.substring(VARIABLE.length) else word

    fun isOptional(word: String) = word.startsWith(OPTIONAL, ignoreCase = true)

    /** Whether LAMBDA may give [name]: Microsoft's examples have r and c, which LET does not take. */
    fun isParameter(name: String) = '.' !in name && (isVariable(name) || name.equals("r", ignoreCase = true) || name.equals("c", ignoreCase = true))

    /** Where in [s] the parameters of LAMBDAs are that are written as `[x]`. Anywhere else such a thing is a column of a table. */
    private fun optionals(s: String): Set<Int> {
        if (!s.contains("LAMBDA(", ignoreCase = true)) return emptySet()
        val out = HashSet<Int>()
        val open = ArrayList<Boolean>()
        var lambda = false
        var first = false
        walk(s, { from, to ->
            when (val c = s[from]) {
                '(' -> open.add(lambda)
                ')' -> if (open.isNotEmpty()) open.removeAt(open.size - 1)
                '[' -> if (first && open.lastOrNull() == true && after(s, to) == ',') out.add(from)
                else -> if (c.isWhitespace()) return@walk
            }
            first = s[from] == '(' || s[from] == ','
            lambda = false
        }) { from, to, kind ->
            first = false
            lambda = kind == Kind.FUNCTION && isFunction(s.substring(from, to), "LAMBDA")
        }
        return out
    }

    /** The next character of [s] from [i] on that is no space. */
    private fun after(s: String, i: Int): Char? = (i until s.length).firstOrNull { !s[it].isWhitespace() }?.let { s[it] }

    private fun isFunction(word: String, name: String) = word.equals(name, ignoreCase = true) || word.equals(PREFIX + name, ignoreCase = true)

    /** Whether LET may give [name]: not if it looks like a cell. */
    fun isVariable(name: String) = VARIABLE_NAME.matches(name) && !LIKE_R1C1.matches(name) && part(name).let { it == null || it.row < 0 }

    private enum class Giver { LET, LAMBDA }

    /** What is between two brackets, up to the place reached; [giver] is the function before them, if it is one that gives names. */
    private class Inside(val giver: Giver?) {
        var argument = 0
        var empty = true

        /** The name whose value is next. */
        var next: String? = null
        val names = ArrayList<String>()

        /** Whether a name may be here: every other argument of a LET, all but the last of a LAMBDA. */
        val takesName: Boolean get() = empty && (giver == Giver.LAMBDA || giver == Giver.LET && argument % 2 == 0)
        val whole: Boolean get() = !empty && (giver != Giver.LET || (argument >= 2 && argument % 2 == 0))
        fun mayGive(name: String) = (if (giver == Giver.LAMBDA) isParameter(name) else isVariable(name)) && names.none { it.equals(name, ignoreCase = true) }
    }

    /** [formula] with the prefix of files before the names that LET and LAMBDA give, or null if Excel would not take one of those. */
    fun variables(formula: String): String? {
        if (!formula.contains("LET(", ignoreCase = true) && !formula.contains("LAMBDA(", ignoreCase = true)) return formula
        val optionals = optionals(formula)
        val out = StringBuilder(formula.length + 32)
        val open = ArrayList<Inside>()
        var ok = true
        var giver: Giver? = null
        var onSheet = false
        walk(formula, { from, to ->
            val top = open.lastOrNull()
            if (from in optionals) {
                val name = formula.substring(from + 1, to - 1).trim()
                if (top == null || !top.mayGive(name)) ok = false
                top?.next = name
                top?.empty = false
                out.append(OPTIONAL).append(name)
                return@walk
            }
            out.append(formula, from, to)
            when (val c = if (to - from == 1) formula[from] else '"') {
                '(', '{' -> {
                    top?.empty = false
                    open.add(Inside(if (c == '(') giver else null))
                }
                ')', '}' -> if (top != null) {
                    if (top.giver != null && !top.whole) ok = false
                    open.removeAt(open.size - 1)
                }
                ',' -> if (top != null) {
                    val name = top.next
                    if (top.giver != null && name == null) ok = false
                    if ((top.giver == Giver.LAMBDA || top.argument % 2 != 0) && name != null) {
                        top.names.add(name)
                        top.next = null
                    }
                    top.argument++
                    top.empty = true
                }
                else -> if (!c.isWhitespace()) top?.empty = false
            }
            giver = null
            onSheet = false
        }) { from, to, kind ->
            val word = formula.substring(from, to)
            val name = variableName(word)
            val top = open.lastOrNull()
            if (top != null && top.takesName && after(formula, to) == ',') {
                if (!top.mayGive(name)) ok = false
                top.next = name
                out.append(if (isOptional(word)) OPTIONAL else VARIABLE).append(name)
            } else {
                val free = kind == Kind.OTHER && formula.getOrNull(to) != '[' || kind == Kind.FUNCTION && !FormulaFunctions.knows(name.uppercase())
                val known = if (!free || onSheet) null else open.asReversed().firstNotNullOfOrNull { o -> o.names.firstOrNull { it.equals(name, ignoreCase = true) } }
                if (known != null) out.append(VARIABLE).append(known) else out.append(word)
            }
            top?.empty = false
            giver = if (kind != Kind.FUNCTION) null else Giver.entries.firstOrNull { isFunction(word, it.name) }
            onSheet = kind == Kind.SHEET
        }
        return if (ok) out.toString() else null
    }

    // Files have the operators # and @ as functions: A1# is _xlfn.ANCHORARRAY(A1), and @A1:A9 is _xlfn.SINGLE(A1:A9).

    private const val SPILLED = "_xlfn.ANCHORARRAY"
    private const val SINGLE = "_xlfn.SINGLE"

    /** Index after the bracket that closes the one at [i]. */
    private fun close(s: String, i: Int): Int {
        var depth = 0
        var k = i
        while (k < s.length) {
            when (s[k]) {
                '"', '\'' -> {
                    k = quoteEnd(s, k)
                    continue
                }
                '[' -> {
                    k = bracketEnd(s, k)
                    continue
                }
                '(' -> depth++
                ')' -> if (--depth == 0) return k + 1
            }
            k++
        }
        return s.length
    }

    /** Index after the reference, name, function or part in brackets that starts at [from]; [from] itself when there is none. */
    private fun operandEnd(s: String, from: Int): Int {
        var i = from
        while (i < s.length) {
            val c = s[i]
            if (c == '\'') {
                i = quoteEnd(s, i)
                if (s.getOrNull(i) != '!') return from
                i++
                continue
            }
            if (c == '(') i = close(s, i) else if (c == '[') i = bracketEnd(s, i) else if (isWordChar(c)) {
                while (i < s.length && isWordChar(s[i])) i++
                when (s.getOrNull(i)) {
                    '(' -> i = close(s, i)
                    '[' -> i = bracketEnd(s, i)
                    '!' -> {
                        i++
                        continue
                    }
                }
            } else return from
            // A sheet of another workbook: [1]Sheet1!A1.
            if (c == '[' && i < s.length && isWordChar(s[i])) continue
            if (s.getOrNull(i) != ':') break
            i++
        }
        return if (s.getOrNull(i) == '#' && s.getOrNull(i + 1)?.isLetter() != true) i + 1 else i
    }

    /** The formula with # and @ as files have them, or null when one of them is out of place. */
    fun fold(s: String): String? {
        if ('#' !in s && '@' !in s) return s
        val out = StringBuilder(s.length + 24)
        var i = 0
        while (i < s.length) {
            val c = s[i]
            when {
                c == '"' -> quoteEnd(s, i).let {
                    out.append(s, i, it)
                    i = it
                }
                c == '@' -> {
                    val e = operandEnd(s, i + 1)
                    if (e == i + 1) return null
                    out.append(SINGLE).append('(').append(fold(s.substring(i + 1, e)) ?: return null).append(')')
                    i = e
                }
                c == '#' -> {
                    val error = FormulaError.entries.firstOrNull { s.startsWith(it.code, i, ignoreCase = true) } ?: return null
                    val e = i + error.code.length
                    val spilled = s.getOrNull(e) == '#'
                    if (spilled) out.append(SPILLED).append('(').append(error.code).append(')') else out.append(s, i, e)
                    i = if (spilled) e + 1 else e
                }
                c == '\'' || c == '[' || isWordChar(c) -> {
                    var e = i
                    while (true) {
                        if (e < s.length && s[e] == '\'') e = quoteEnd(s, e)
                        if (e < s.length && s[e] == '[') e = bracketEnd(s, e)
                        while (e < s.length && isWordChar(s[e])) e++
                        if (e < s.length && s[e] == '[') e = bracketEnd(s, e)
                        if (s.getOrNull(e) == '!') e++ else break
                    }
                    if (s.getOrNull(e) == '#' && s.getOrNull(e + 1)?.isLetter() != true) {
                        if (!s.startsWith(VARIABLE, i) && part(s.substring(i, e).substringAfterLast('!'))?.let { it.row >= 0 && it.col >= 0 } != true) return null
                        out.append(SPILLED).append('(').append(s, i, e).append(')')
                        i = e + 1
                    } else {
                        out.append(s, i, e)
                        i = e
                    }
                }
                else -> {
                    out.append(c)
                    i++
                }
            }
        }
        return out.toString()
    }

    /** The opposite of [fold]. */
    private fun unfold(s: String): String {
        if (!s.contains(SPILLED, ignoreCase = true) && !s.contains(SINGLE, ignoreCase = true)) return s
        val out = StringBuilder(s.length)
        var i = 0
        while (i < s.length) {
            var e = i + 1
            if (s[i] == '"' || s[i] == '\'') e = quoteEnd(s, i) else if (s[i] == '[') e = bracketEnd(s, i) else if (isWordChar(s[i])) {
                while (e < s.length && isWordChar(s[e])) e++
                val name = s.substring(i, e)
                val end = if (s.getOrNull(e) == '(') close(s, e) else e
                if (end - e > 2 && s[end - 1] == ')') {
                    val inner = unfold(s.substring(e + 1, end - 1))
                    if (name.equals(SPILLED, ignoreCase = true)) {
                        out.append(inner).append('#')
                        i = end
                        continue
                    }
                    if (name.equals(SINGLE, ignoreCase = true)) {
                        out.append('@').append(if (operandEnd(inner, 0) == inner.length) inner else "($inner)")
                        i = end
                        continue
                    }
                }
            }
            out.append(s, i, e)
            i = e
        }
        return out.toString()
    }

    /** Whether brackets and quotes are closed and nothing is missing at the end. Excel calls a file with other formulas damaged. */
    fun isWhole(formula: String): Boolean {
        val open = ArrayList<Char>()
        var i = 1
        while (i < formula.length) {
            when (val c = formula[i]) {
                '"', '\'' -> {
                    // A doubled quote ends one part and starts another.
                    i = formula.indexOf(c, i + 1)
                    if (i < 0) return false
                }
                '[' -> {
                    // A column's name may have any of the others in it.
                    i = bracketEnd(formula, i) - 1
                    if (formula[i] != ']') return false
                }
                '(' -> open.add(')')
                '{' -> open.add('}')
                ')', '}', ']' -> if (open.isEmpty() || open.removeAt(open.size - 1) != c) return false
            }
            i++
        }
        val text = formula.trimEnd()
        // Errors such as #REF! end in what otherwise wants more after it.
        return open.isEmpty() && (text.last() !in "=+-*/^&<>,;:!(@" || FormulaError.entries.any { text.endsWith(it.code, ignoreCase = true) })
    }

    /** The opposite of [shown]: without the prefix, Excel would not know the function. */
    fun stored(formula: String, named: (String) -> Boolean): String = mapFunctions(
        mapTables(mapNames(variables(formula) ?: formula) { if (FormulaFunctions.isValue(it.uppercase()) && !named(it)) VALUE + it.uppercase() else it }) { name, inner -> TablePart.parse(inner)?.takeIf { TablePart.Item.THIS_ROW in it.items }?.let { "${name.orEmpty()}[${it.write(file = true)}]" } },
    ) { word -> word.uppercase().let { if (it in SHEET_ONLY) SHEET_PREFIX + it else if (it in NEWER) PREFIX + it else word } }.let { fold(it) ?: it }

    /** Changes words that are neither functions called nor references, unless they are of another sheet or a table's. */
    private inline fun mapNames(formula: String, change: (String) -> String): String {
        val out = StringBuilder(formula.length + 8)
        var onSheet = false
        walk(formula, { from, to -> out.append(formula, from, to) }) { from, to, kind ->
            val word = formula.substring(from, to)
            out.append(if (kind == Kind.OTHER && !onSheet && formula.getOrNull(to) != '[') change(word) else word)
            onSheet = kind == Kind.SHEET
        }
        return out.toString()
    }

    private inline fun mapFunctions(formula: String, change: (String) -> String): String {
        val out = StringBuilder(formula.length + 8)
        walk(formula, { from, to -> out.append(formula, from, to) }) { from, to, kind ->
            val word = formula.substring(from, to)
            out.append(if (kind == Kind.FUNCTION) change(word) else word)
        }
        return out.toString()
    }
}
