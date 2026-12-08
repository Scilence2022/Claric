/** Unicode-safe edit planning shared by draft checks and native Word writes. */
import DiffMatchPatch from './vendor/diff-match-patch.js';

function isWhitespaceOnlyEncoded(diffs, values) {
    let hasEdit = false;
    for (let i = 0; i < diffs.length; i++) {
        if (diffs[i][0] === 0) continue;
        hasEdit = true;
        const encoded = diffs[i][1];
        for (let j = 0; j < encoded.length; j++) {
            if (!/^\s+$/.test(values[encoded.charCodeAt(j)])) return false;
        }
    }
    return hasEdit;
}

export function diffUnicodeScalars(before, after, { semanticCleanup = false } = {}) {
    const values = [''];
    const ids = new Map();
    const encode = (text) => Array.from(text || '').map((scalar) => {
        if (!ids.has(scalar)) { ids.set(scalar, values.length); values.push(scalar); }
        if (values.length > 0xd7ff) throw new Error('Too many distinct characters for a safe text diff.');
        return String.fromCharCode(ids.get(scalar));
    }).join('');
    const dmp = new DiffMatchPatch();
    const diffs = dmp.diff_main(encode(before), encode(after), false);
    if (semanticCleanup && !isWhitespaceOnlyEncoded(diffs, values)) {
        dmp.diff_cleanupSemantic(diffs);
    }
    return diffs
        .map(([op, encoded]) => [op, Array.from(encoded).map((id) => values[id.charCodeAt(0)]).join('')]);
}

/** The locator chooses edit granularity; native object anchors apply to every diff. */
export function textEditHunks(before, after, protectedSpans = [], diff = diffUnicodeScalars) {
    // Unchanged native objects are anchors, rather than characters a global
    // diff may align with similar prose elsewhere in a rewritten paragraph.
    const spans = [...protectedSpans].sort((a, b) => a.start - b.start);
    if (spans.length && spans.every((s, i) => s.end > s.start && (!i || s.start >= spans[i - 1].end))) {
        const anchored = [];
        let oldOffset = 0, newOffset = 0;
        let valid = true;
        for (const span of spans) {
            const content = before.slice(span.start, span.end);
            const position = after.indexOf(content, newOffset);
            if (position < 0) { valid = false; break; }
            anchored.push(...textEditHunks(before.slice(oldOffset, span.start), after.slice(newOffset, position), [], diff)
                .map((h) => ({ ...h, start: h.start + oldOffset, end: h.end + oldOffset })));
            oldOffset = span.end;
            newOffset = position + content.length;
        }
        if (valid) return [...anchored, ...textEditHunks(before.slice(oldOffset), after.slice(newOffset), [], diff)
            .map((h) => ({ ...h, start: h.start + oldOffset, end: h.end + oldOffset }))];
    }
    const hunks = [];
    let offset = 0;
    let pending = null;
    for (const [op, text] of diff(before, after)) {
        if (op === 0) { pending = null; offset += text.length; continue; }
        if (!pending) { pending = { start: offset, end: offset, text: '' }; hunks.push(pending); }
        if (op === -1) { offset += text.length; pending.end = offset; }
        else pending.text += text;
    }
    return hunks;
}

/** Native fields are immutable, including empty fields crossed by an edit. */
export function touchesProtectedSpan(hunk, spans = []) {
    return spans.some(({ start, end }) => hunk.start === hunk.end
        ? hunk.start > start && hunk.start < end
        : start === end ? hunk.start < start && hunk.end > start
            : hunk.start < end && hunk.end > start);
}
