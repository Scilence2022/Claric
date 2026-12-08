/**
 * Vendored from office-word-diff (Apache-2.0) — see LICENSE and NOTICE in
 * this directory. Implements the word-mode diff method from Google's
 * diff-match-patch library, extending the prototype safely (without editing
 * the vendored copy in src/lib/vendor).
 *
 * @module lib/word-diff/diff-wordmode
 */

import DiffMatchPatch from '../vendor/diff-match-patch.js';

DiffMatchPatch.prototype.diff_linesToWords_ = function (a, b) {
    function c(a) {
        var re = /(\w+|[^\w\s]+|\s+)/g; // split into words, punctuation, and whitespace
        var b = '';
        var match;
        while ((match = re.exec(a)) !== null) {
            var token = match[0];
            if (Object.prototype.hasOwnProperty.call(e, token)) {
                b += String.fromCharCode(e[token]);
            } else {
                d.push(token);
                e[token] = d.length - 1;
                b += String.fromCharCode(e[token]);
            }
        }
        return b;
    }

    var d = [], e = {};
    d[0] = '';
    var g = c(a);
    var h = c(b);
    return { chars1: g, chars2: h, lineArray: d };
};

function isSpaceOnlyEncoded(encoded, wordArray) {
    for (let i = 0; i < encoded.length; i++) {
        if (!/^\s+$/.test(wordArray[encoded.charCodeAt(i)])) return false;
    }
    return encoded.length > 0;
}

function isInlineSeparatorEncoded(encoded, wordArray) {
    if (!encoded.length) return false;
    for (let i = 0; i < encoded.length; i++) {
        const token = wordArray[encoded.charCodeAt(i)];
        if (/[\w\r\n\t]/.test(token)) return false;
    }
    return true;
}

function isWhitespaceOnlyEncoded(diffs, wordArray) {
    let hasEdit = false;
    for (let i = 0; i < diffs.length; i++) {
        if (diffs[i][0] === 0) continue;
        hasEdit = true;
        if (!isSpaceOnlyEncoded(diffs[i][1], wordArray)) return false;
    }
    return hasEdit;
}

DiffMatchPatch.prototype.diff_wordMode = function (text1, text2) {
    const dmp = /** @type {any} */ (this); // prototype extension below is outside the vendored lib's type surface
    const a = dmp.diff_linesToWords_(text1, text2);
    const wordText1 = a.chars1;
    const wordText2 = a.chars2;
    const wordArray = a.lineArray;

    let diffs = dmp.diff_main(wordText1, wordText2, false);
    // Coalesce inline separator equalities (spaces/punctuation, never tabs or
    // line breaks) flanked by non-whitespace edits on both sides BEFORE
    // decoding back to text. Keeps every unchanged word untouched while turning
    // adjacent word-by-word replacements into single phrase mutations.
    if (!isWhitespaceOnlyEncoded(diffs, wordArray)) {
        const coalesced = [];
        for (let i = 0; i < diffs.length; i++) {
            const [op, encoded] = diffs[i];
            if (op === 0 && isInlineSeparatorEncoded(encoded, wordArray)
                && coalesced.length > 0 && coalesced[coalesced.length - 1][0] !== 0
                && i + 1 < diffs.length && diffs[i + 1][0] !== 0
                && !isSpaceOnlyEncoded(coalesced[coalesced.length - 1][1], wordArray)
                && !isSpaceOnlyEncoded(diffs[i + 1][1], wordArray)) {
                coalesced.push([-1, encoded]);
                coalesced.push([1, encoded]);
                continue;
            }
            coalesced.push([op, encoded]);
        }
        dmp.diff_cleanupMerge(coalesced);
        diffs = coalesced;
    }
    dmp.diff_charsToLines_(diffs, wordArray);
    return diffs;
};

export default DiffMatchPatch;
