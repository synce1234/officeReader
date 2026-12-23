package com.officeviewer.internal.edit

/** Character diff that lets a text edit keep the formatting of every character it did not touch. */
internal object TextDiff {
    /** Above this many cells the diff of the changed middle gives up and replaces it whole. */
    private const val MAX_DIFF_CELLS = 1_000_000

    /**
     * For each character of [b], the index of the character of [a] it keeps, or -1 when it is new: a
     * longest common subsequence of the middle left once the common start and end are taken off.
     */
    fun diff(a: CharArray, b: String): IntArray {
        val n = a.size
        val m = b.length
        val out = IntArray(m) { -1 }
        var pre = 0
        while (pre < n && pre < m && a[pre] == b[pre]) {
            out[pre] = pre
            pre++
        }
        var suf = 0
        while (suf < n - pre && suf < m - pre && a[n - 1 - suf] == b[m - 1 - suf]) {
            out[m - 1 - suf] = n - 1 - suf
            suf++
        }
        val an = n - pre - suf
        val bm = m - pre - suf
        if (an == 0 || bm == 0 || an.toLong() * bm > MAX_DIFF_CELLS) return out
        // lcs[i * w + j]: longest common subsequence of a[pre + i ..] and b[pre + j ..] within the middle.
        val w = bm + 1
        val lcs = IntArray((an + 1) * w)
        for (i in an - 1 downTo 0) {
            for (j in bm - 1 downTo 0) {
                lcs[i * w + j] = if (a[pre + i] == b[pre + j]) {
                    lcs[(i + 1) * w + j + 1] + 1
                } else {
                    maxOf(lcs[(i + 1) * w + j], lcs[i * w + j + 1])
                }
            }
        }
        var i = 0
        var j = 0
        while (i < an && j < bm) {
            when {
                a[pre + i] == b[pre + j] -> {
                    out[pre + j] = pre + i
                    i++
                    j++
                }
                lcs[(i + 1) * w + j] >= lcs[i * w + j + 1] -> i++
                else -> j++
            }
        }
        return out
    }
}
