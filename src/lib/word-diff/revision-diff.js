/** Map final-view differences to verified Word ranges, preserving earlier revisions. */
import { textEditHunks, touchesProtectedSpan, diffUnicodeScalars } from '../text-edit-plan.js';
import DiffMatchPatch from './diff-wordmode.js';
import { diff_sentenceMode } from './sentence-diff.js';
import { recordNativeTextMismatch } from '../native-text-diagnostics.js';
import { queueRevisionRead, resolveRevisionRead, revisionTextState, normalizeRevisionText,
    RevisionSafetyError, MutationSafetyError, verifyMutationText, verifyMutationTextBatch,
    loadMutationVerifier, hostSupportsTrackedChanges,
    normalizeWordText, textMismatchDetail, queueCurrentTextRead, wordErrorDetail, projectNativeText,
    matchesReviewedDeletion } from '../word-revisions.js';

const MAX_TARGETS = 256;
const MAX_CANDIDATES = 1024;
const READ_BATCH_SIZE = 32;
const XML_READ_BATCH_SIZE = 24;
const SEARCH_BATCH_SIZE = 48;
const MAX_ANCHOR_CHARS = 64;
const CONTEXT_SEARCH_THRESHOLD = 4;
const MAX_CONTEXT_CHARS = 200;
const CJK_RE = /[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff\u3040-\u30ff\uac00-\ud7af]/;
const SEARCH_OPTIONS = { matchCase: true, matchWholeWord: false, matchWildcards: false,
    ignorePunct: false, ignoreSpace: false, matchPrefix: false, matchSuffix: false };

/**
 * Single-use verified preflight plans keyed by Word.Range proxy.
 * Avoids repeating search, prefix verification, and OOXML exports in the write
 * pass of the same Word.run; always validated against a fresh baseline before
 * any mutation is queued.
 * @type {WeakMap<object, object>}
 */
const preflightPlanCache = new WeakMap();

/** A paragraph with zero revisions, zero hidden runs, and zero protected objects. */
function isPristineState(state) {
    return !!(state && !state.hasRevisions && !state.hasHiddenContent
        && !state.protectedStructure && !(state.protectedSpans && state.protectedSpans.length));
}

function prevScalarStart(text, pos) {
    if (pos <= 0) return 0;
    const low = text.charCodeAt(pos - 1);
    if (pos >= 2 && low >= 0xdc00 && low <= 0xdfff) {
        const high = text.charCodeAt(pos - 2);
        if (high >= 0xd800 && high <= 0xdbff) return pos - 2;
    }
    return pos - 1;
}

function nextScalarEnd(text, pos) {
    if (pos >= text.length) return text.length;
    const high = text.charCodeAt(pos);
    if (pos + 1 < text.length && high >= 0xd800 && high <= 0xdbff) {
        const low = text.charCodeAt(pos + 1);
        if (low >= 0xdc00 && low <= 0xdfff) return pos + 2;
    }
    return pos + 1;
}

function isUniqueOccurrence(haystack, needle, start) {
    return needle.length > 0 && haystack.indexOf(needle) === start && haystack.indexOf(needle, start + 1) === -1;
}

function countOccurrences(haystack, needle) {
    if (!needle) return 0;
    let count = 0;
    let index = 0;
    while ((index = haystack.indexOf(needle, index)) !== -1) {
        count++;
        index += needle.length;
    }
    return count;
}

/** Bounds of the single editable segment containing [start, end), excluding
 * protected spans and paragraph/tab boundaries. */
function editableBounds(state, start, end) {
    const segment = state.segments.find((seg) => seg.start <= start && end <= seg.start + seg.text.length);
    if (!segment) return { minStart: start, maxEnd: end };
    let minStart = segment.start;
    let maxEnd = segment.start + segment.text.length;
    for (const span of state.protectedSpans) {
        if (span.end <= start) minStart = Math.max(minStart, span.end);
        else if (span.start >= end) maxEnd = Math.min(maxEnd, span.start);
        else return { minStart: start, maxEnd: end };
    }
    for (let i = start - 1; i >= minStart; i--) {
        if (state.text[i] === '\n' || state.text[i] === '\t') { minStart = i + 1; break; }
    }
    for (let i = end; i < maxEnd; i++) {
        if (state.text[i] === '\n' || state.text[i] === '\t') { maxEnd = i; break; }
    }
    return { minStart, maxEnd };
}

/** Expand a single-scalar insertion anchor inside its editable segment when
 * doing so yields a unique needle in visible text (avoids hundreds of matches
 * for spaces or common letters while keeping the exact insertion boundary). */
function expandUniqueAnchor(state, start, end, direction) {
    const initial = state.text.slice(start, end);
    if (isUniqueOccurrence(state.text, initial, start)) return { start, text: initial };
    const { minStart, maxEnd } = editableBounds(state, start, end);
    if (direction === 'left') {
        let s = start;
        while (s > minStart) {
            const next = prevScalarStart(state.text, s);
            if (end - next > MAX_ANCHOR_CHARS) break;
            s = next;
            const candidate = state.text.slice(s, end);
            if (isUniqueOccurrence(state.text, candidate, s)) return { start: s, text: candidate };
        }
    } else {
        let e = end;
        while (e < maxEnd) {
            const next = nextScalarEnd(state.text, e);
            if (next - start > MAX_ANCHOR_CHARS) break;
            e = next;
            const candidate = state.text.slice(start, e);
            if (isUniqueOccurrence(state.text, candidate, start)) return { start, text: candidate };
        }
    }
    return { start, text: initial };
}

/** Build a unique editable context window around a high-frequency target so
 * Word searches only inside that local window before scope-relative verification. */
function buildUniqueSearchContext(state, target) {
    if (!state || countOccurrences(state.text, target.text) <= CONTEXT_SEARCH_THRESHOLD) return null;
    const end = target.start + target.text.length;
    const { minStart, maxEnd } = editableBounds(state, target.start, end);
    let cs = target.start;
    let ce = end;
    while (cs > minStart || ce < maxEnd) {
        let grew = false;
        if (cs > minStart) {
            const nextLeft = prevScalarStart(state.text, cs);
            if (ce - nextLeft <= MAX_CONTEXT_CHARS) {
                cs = nextLeft;
                grew = true;
                const candidate = state.text.slice(cs, ce);
                if (isUniqueOccurrence(state.text, candidate, cs)) return { start: cs, text: candidate };
            }
        }
        if (ce < maxEnd) {
            const nextRight = nextScalarEnd(state.text, ce);
            if (nextRight - cs <= MAX_CONTEXT_CHARS) {
                ce = nextRight;
                grew = true;
                const candidate = state.text.slice(cs, ce);
                if (isUniqueOccurrence(state.text, candidate, cs)) return { start: cs, text: candidate };
            }
        }
        if (!grew) break;
    }
    return null;
}

/** A native prefix ending inside a field result or instruction. Editable
 * targets never lie inside a field; Mac Word can still export such a prefix
 * as the whole field, giving it the offset of the prose after the field. */
function endsInsideNativeField(text) {
    let depth = 0;
    for (const char of text) {
        if (char === '\u0013') depth++;
        else if (char === '\u0015') depth = Math.max(0, depth - 1);
    }
    return depth > 0;
}

async function syncLocationRead(context, stage) {
    try { await context.sync(); }
    catch (error) {
        throw new RevisionSafetyError(`Could not read ${stage} (${wordErrorDetail(error)}). No text was written.`);
    }
}

function planEdits(state, after, granularity) {
    // nativeTargets routes even pristine paragraphs here. Preserve the
    // caller's word/sentence strategy instead of silently using scalar diff,
    // which splits English rewrites into many edits inside otherwise whole words.
    const dmp = /** @type {any} */ (new DiffMatchPatch());
    const diff = granularity === 'word' ? (before, next) => dmp.diff_wordMode(before, next)
        : granularity === 'sentence' ? diff_sentenceMode
            : granularity === 'character' && (CJK_RE.test(state.text) || CJK_RE.test(after))
                ? (before, next) => diffUnicodeScalars(before, next, { semanticCleanup: true })
                : undefined;
    const hunks = textEditHunks(state.text, after, state.protectedSpans, diff)
        .map((hunk) => ({ ...hunk, targets: [], targetGroups: [], anchor: null, location: null }));
    for (const hunk of hunks) {
        if (/[\n\t]/.test(hunk.text + state.text.slice(hunk.start, hunk.end))) {
            throw new RevisionSafetyError('Cannot change paragraph or tab boundaries with unresolved revisions.');
        }
        if (touchesProtectedSpan(hunk, state.protectedSpans)) {
            throw new RevisionSafetyError('The proposed text changes a native field result or equation. Preserve formulas, citations, bibliography fields and links; edit surrounding prose only.');
        }
    }
    const targets = [];
    function target(start, text) {
        const item = { start, text, range: null };
        targets.push(item);
        if (targets.length > MAX_TARGETS) throw new RevisionSafetyError('Revision edit exceeds the safe range limit. Use a smaller selection.');
        return item;
    }
    for (const hunk of hunks) {
        if (hunk.start === hunk.end) {
            // Anchor to visible text, never the beginning of a deleted run.
            const prior = Array.from(state.text.slice(0, hunk.start)).pop();
            const next = Array.from(state.text.slice(hunk.start))[0];
            const protectedAt = (position) => state.protectedSpans.some(({ start, end }) => position >= start && position < end);
            if (prior && prior !== '\n' && prior !== '\t' && !protectedAt(hunk.start - prior.length)) {
                if (protectedAt(hunk.start)) {
                    // After the last prose character is also the start of
                    // the next math/field zone. Mac Word can absorb that
                    // insertion into the object. Move it inside the prose
                    // when the trailing scalar permits an exact rotation;
                    // otherwise replace only the proven prose character.
                    const anchor = target(hunk.start - prior.length, prior);
                    const preceding = Array.from(state.text.slice(0, hunk.start - prior.length)).pop();
                    if (hunk.text.endsWith(prior) && (!preceding
                        || (preceding !== '\n' && preceding !== '\t'
                            && !protectedAt(hunk.start - prior.length - preceding.length)))) {
                        hunk.text = prior + hunk.text.slice(0, -prior.length);
                        hunk.start -= prior.length;
                        hunk.end = hunk.start;
                        hunk.anchor = anchor;
                        hunk.location = Word.InsertLocation.before;
                    } else {
                        hunk.start -= prior.length;
                        hunk.text = prior + hunk.text;
                        hunk.targets.push(anchor);
                    }
                } else {
                    const expanded = expandUniqueAnchor(state, hunk.start - prior.length, hunk.start, 'left');
                    hunk.anchor = target(expanded.start, expanded.text);
                    hunk.location = Word.InsertLocation.after;
                }
            } else if (prior && protectedAt(hunk.start - prior.length) && next && next !== '\n' && next !== '\t'
                && !protectedAt(hunk.start)) {
                // Text inserted before a character inherits the preceding
                // character's run; Mac Word then places it inside the
                // equation or link that ends here. Keep the write in prose:
                // slide an insertion that begins with the next character past
                // it, otherwise replace that character together with the text.
                const anchor = target(hunk.start, next);
                if (Array.from(hunk.text)[0] === next && !protectedAt(hunk.start + next.length)) {
                    hunk.text = hunk.text.slice(next.length) + next;
                    hunk.start += next.length;
                    hunk.end = hunk.start;
                    hunk.anchor = anchor;
                    hunk.location = Word.InsertLocation.after;
                } else {
                    hunk.text += next;
                    hunk.end = hunk.start + next.length;
                    hunk.targets.push(anchor);
                }
            } else if (next && next !== '\n' && next !== '\t' && !protectedAt(hunk.start)) {
                const expanded = expandUniqueAnchor(state, hunk.start, hunk.start + next.length, 'right');
                hunk.anchor = target(expanded.start, expanded.text);
                hunk.location = Word.InsertLocation.before;
            } else if ((!hunk.start || hunk.start === state.text.length)
                && !state.protectedSpans.some(({ start, end }) => hunk.start >= start && hunk.start <= end)) {
                hunk.location = hunk.start ? Word.InsertLocation.after : Word.InsertLocation.before;
            }
            else throw new RevisionSafetyError('No safe visible insertion anchor. Select one paragraph.');
        } else {
            for (const segment of state.segments) {
                const start = Math.max(hunk.start, segment.start);
                const end = Math.min(hunk.end, segment.start + segment.text.length);
                // Word searches are capped at 255 UTF-16 code units.
                let pos = start;
                const group = [];
                while (pos < end) {
                    let stop = Math.min(pos + 200, end);
                    const code = state.text.charCodeAt(stop - 1);
                    if (stop < end && code >= 0xd800 && code <= 0xdbff) stop--;
                    const piece = target(pos, state.text.slice(pos, stop));
                    hunk.targets.push(piece);
                    group.push(piece);
                    pos = stop;
                }
                if (group.length) hunk.targetGroups.push(group);
            }
            if (hunk.targets.reduce((n, t) => n + t.text.length, 0) !== hunk.end - hunk.start) {
                throw new RevisionSafetyError('The edit crosses an uneditable revision boundary.');
            }
        }
    }
    return { hunks, targets };
}

/** Search-sized pieces are location evidence, not separate text mutations.
 * Combine only pieces from one visible segment; earlier deletion/insertion
 * boundaries remain disjoint. Prove each union before the first write. */
async function prepareWriteRanges(context, hunks, pristine = false) {
    const combined = [];
    for (const hunk of hunks) {
        // Equation-boundary insertions can become a one-character replacement.
        const groups = hunk.targetGroups.length ? hunk.targetGroups : hunk.targets.map((target) => [target]);
        hunk.writeRanges = groups.map((group) => {
            if (group.length === 1) return group[0].range;
            const range = group[0].range.expandTo(group.at(-1).range);
            combined.push({ range, text: group.map((target) => target.text).join('') });
            return range;
        });
    }
    for (let start = 0; start < combined.length; start += XML_READ_BATCH_SIZE) {
        const batch = combined.slice(start, start + XML_READ_BATCH_SIZE).map((target) => {
            const currentText = pristine ? queueCurrentTextRead(target.range) : null;
            return { ...target, currentText, read: currentText ? null : queueRevisionRead(target.range, { paragraph: true }) };
        });
        await syncLocationRead(context, 'combined mutation ranges');
        for (const { range, text, currentText, read } of batch) {
            if (currentText) {
                if (typeof currentText.value !== 'string' || normalizeWordText(currentText.value) !== text) {
                    throw new RevisionSafetyError('Combined mutation range crosses hidden or protected content. No text was written.');
                }
                continue;
            }
            if (!read) throw new RevisionSafetyError('Combined mutation range cannot be verified. No text was written.');
            const state = resolveRevisionRead(range, read, { paragraph: true, includeFingerprint: false });
            if ((read.currentText && normalizeWordText(read.currentText.value) !== text)
                || state.text !== text || state.hasHiddenContent || state.protectedStructure || state.protectedSpans.length) {
                throw new RevisionSafetyError('Combined mutation range crosses hidden or protected content. No text was written.');
            }
        }
    }
}

async function locate(context, scope, targets, options, allowSplit = true, nativeProjection = null, xmlBaseline = null, state = null) {
    const pristine = isPristineState(state);
    // High-frequency targets (e.g. "the", ",", " ") can generate hundreds of
    // search matches each in long paragraphs. First narrow them with a unique
    // editable context window, then verify every resulting target range against
    // the full scope (prefix, content and OOXML) as usual.
    const uniqueTargets = new Map();
    for (const item of targets) {
        const key = JSON.stringify([item.start, item.text]);
        if (!uniqueTargets.has(key)) uniqueTargets.set(key, item);
    }
    const plannedContexts = new Map();
    const contextSearches = new Map();
    if (state) {
        for (const [key, item] of uniqueTargets) {
            const ctx = buildUniqueSearchContext(state, item);
            if (!ctx) continue;
            plannedContexts.set(key, ctx);
            if (!contextSearches.has(ctx.text)) {
                const matches = scope.search(ctx.text, SEARCH_OPTIONS);
                matches.load('items');
                contextSearches.set(ctx.text, matches);
            }
        }
        if (contextSearches.size) await syncLocationRead(context, 'native context search results');
        let contextMatchCount = 0;
        for (const matches of contextSearches.values()) contextMatchCount += matches.items.length;
        if (contextMatchCount > MAX_CANDIDATES) {
            throw new RevisionSafetyError('Too many ambiguous revision matches. Use a smaller selection.');
        }
    }
    // Assign each unique (start, text) target to exactly one search source so
    // overlapping contexts never feed the same physical occurrence twice.
    const scopedSearches = new Map(); // JSON([ctxText, targetText]) -> { ranges, text, allowedStarts }
    const directSearches = new Map(); // targetText -> { text, allowedStarts, matches }
    for (const [key, item] of uniqueTargets) {
        const ctx = plannedContexts.get(key);
        const ctxRanges = ctx ? contextSearches.get(ctx.text)?.items : null;
        if (ctx && ctxRanges && ctxRanges.length > 0 && ctxRanges.length <= CONTEXT_SEARCH_THRESHOLD * 2
            && ctxRanges.every((r) => typeof r.search === 'function')) {
            const pairKey = JSON.stringify([ctx.text, item.text]);
            let entry = scopedSearches.get(pairKey);
            if (!entry) {
                entry = {
                    text: item.text,
                    allowedStarts: new Set(),
                    matchGroups: ctxRanges.map((ctxRange) => {
                        const matches = ctxRange.search(item.text, SEARCH_OPTIONS);
                        matches.load('items');
                        return matches;
                    }),
                };
                scopedSearches.set(pairKey, entry);
            }
            entry.allowedStarts.add(item.start);
        } else {
            let entry = directSearches.get(item.text);
            if (!entry) {
                const matches = scope.search(item.text, SEARCH_OPTIONS);
                matches.load('items');
                entry = { text: item.text, allowedStarts: new Set(), matches };
                directSearches.set(item.text, entry);
            }
            entry.allowedStarts.add(item.start);
        }
    }
    if (directSearches.size || scopedSearches.size) await syncLocationRead(context, 'native search results');
    const candidates = [];
    for (const entry of directSearches.values()) {
        for (const range of entry.matches.items) {
            candidates.push({ text: entry.text, range, allowedStarts: entry.allowedStarts });
        }
    }
    for (const entry of scopedSearches.values()) {
        for (const matches of entry.matchGroups) {
            for (const range of matches.items) {
                candidates.push({ text: entry.text, range, allowedStarts: entry.allowedStarts });
            }
        }
    }
    if (candidates.length > MAX_CANDIDATES) throw new RevisionSafetyError('Too many ambiguous revision matches. Use a smaller selection.');
    const verified = new Map();
    const duplicates = new Map();
    const needed = new Set(uniqueTargets.keys());
    // Verify both content and final-view position. Nth raw search matches
    // are unsafe when old deletions contain the same word as visible text.
    for (let start = 0; start < candidates.length; start += READ_BATCH_SIZE) {
        const batch = candidates.slice(start, start + READ_BATCH_SIZE).map((candidate) => {
            const prefix = scope.getRange(Word.RangeLocation.start).expandTo(candidate.range.getRange(Word.RangeLocation.start));
            // OOXML exports can include a terminal empty paragraph that is
            // indistinguishable from a genuine paragraph-start fragment in
            // a multi-paragraph prefix. Current-view native text retains
            // the exact range boundary without that export padding.
            const currentPrefix = queueCurrentTextRead(prefix);
            const currentContent = queueCurrentTextRead(candidate.range);
            return { ...candidate, currentPrefix, currentContent, prefixRange: prefix,
                xml: currentContent ? null : queueRevisionRead(candidate.range, { paragraph: true }),
                prefix: currentPrefix ? null : prefix.getOoxml() };
        });
        await syncLocationRead(context, 'current-view search ranges');
        if (xmlBaseline !== null) {
            // A collapsed paragraph-start range has a proven empty native
            // prefix. Mac Word can throw GeneralException when exporting
            // that empty range; never request its OOXML.
            for (const candidate of batch) {
                if (candidate.currentPrefix && typeof candidate.currentPrefix.value !== 'string') {
                    throw new RevisionSafetyError('The current-view revision prefix is unreadable. Generate a fresh proposal.');
                }
                if (candidate.currentPrefix && normalizeWordText(candidate.currentPrefix.value)) {
                    candidate.prefix = candidate.prefixRange.getOoxml();
                }
            }
            if (batch.some((candidate) => candidate.currentPrefix && candidate.prefix)) {
                await syncLocationRead(context, 'nonempty XML position prefixes');
            }
        }
        const selected = [];
        const needXmlVerify = [];
        for (const candidate of batch) {
            if (candidate.currentPrefix && typeof candidate.currentPrefix.value !== 'string') {
                throw new RevisionSafetyError('The current-view revision prefix is unreadable. Generate a fresh proposal.');
            }
            if (candidate.currentContent && typeof candidate.currentContent.value !== 'string') {
                throw new RevisionSafetyError('The current-view search target is unreadable. Generate a fresh proposal.');
            }
            if (xmlBaseline !== null && !candidate.currentContent) {
                throw new RevisionSafetyError('Native prose verification is unavailable. No text was written.');
            }
            if (candidate.currentContent && normalizeWordText(candidate.currentContent.value) !== candidate.text) continue;
            const prefix = candidate.currentPrefix && normalizeWordText(candidate.currentPrefix.value);
            if (prefix && endsInsideNativeField(prefix)) continue;
            // Word includes REF instructions and legacy symbol placeholders
            // in native prefixes. Their raw lengths are not visible offsets.
            // Match the prefix to the independently verified whole stream.
            if (nativeProjection && prefix !== null && !nativeProjection.native.startsWith(prefix)) continue;
            const prefixState = xmlBaseline !== null && candidate.currentPrefix && !prefix
                ? { text: '', paragraphCount: 1 }
                : candidate.currentPrefix && xmlBaseline === null ? null : revisionTextState(candidate.prefix.value,
                    xmlBaseline === null ? { ...options, includeFingerprint: false } : { ...options, singleParagraphContent: true, includeFingerprint: false });
            if (xmlBaseline !== null && prefixState.paragraphCount !== 1) continue;
            const prefixText = prefixState?.text;
            if (xmlBaseline !== null && !xmlBaseline.startsWith(prefixText)) continue;
            const offset = candidate.currentPrefix && xmlBaseline === null
                ? nativeProjection ? nativeProjection.offsets[prefix.length] : prefix.length
                : prefixText.length;
            if (!candidate.allowedStarts.has(offset)) continue;
            const key = JSON.stringify([offset, candidate.text]);
            if (!needed.has(key)) continue;
            // For a proven-pristine paragraph (no revisions, hidden runs, or
            // protected objects anywhere in its OOXML), native reviewed text
            // and prefix offset already prove the sub-range without exporting
            // a full OPC XML package per target.
            if (pristine && xmlBaseline === null && candidate.currentContent) {
                selected.push({ ...candidate, key, pristineVerified: true });
            } else {
                const entry = { ...candidate, key, pristineVerified: false, xml: candidate.xml || queueRevisionRead(candidate.range, { paragraph: true }) };
                selected.push(entry);
                if (candidate.currentContent) needXmlVerify.push(entry);
            }
        }
        // Full OOXML exports are expensive in macOS Word. Read only the
        // non-pristine candidates at requested native offsets, rather than
        // every repeated character match and every prefix in the paragraph.
        if (needXmlVerify.length) await syncLocationRead(context, 'verified prose target XML');
        for (const candidate of selected) {
            if (!candidate.pristineVerified) {
                const content = resolveRevisionRead(candidate.range, candidate.xml, { paragraph: true, includeFingerprint: false });
                if (content.hasHiddenContent || (content.protectedStructure && !(options.nativeTargets && content.fieldOnlyProtection))
                    || content.protectedSpans.some(({ start, end }) => end > start) || content.text !== candidate.text) continue;
            }
            const key = candidate.key;
            if (verified.has(key)) {
                duplicates.set(key, [...(duplicates.get(key) || [{ ...candidate, range: verified.get(key) }]), candidate]);
                continue;
            }
            verified.set(key, candidate.range);
        }
    }
    if (duplicates.size) await resolveDuplicates(context, scope, duplicates, verified, options, nativeProjection, xmlBaseline);
    for (const target of targets) {
        target.range = verified.get(JSON.stringify([target.start, target.text]));
    }
    const missing = targets.filter((target) => !target.range);
    if (!missing.length) return;
    if (!allowSplit) throw new RevisionSafetyError('Unverified visible revision target. Generate a fresh proposal.');
    // Greedy Word searches can skip a self-overlapping occurrence of a long
    // piece. Locate its scalar endpoints, then verify the entire union.
    const endpoints = missing.map((target) => {
        const scalars = Array.from(target.text);
        const first = { start: target.start, text: scalars[0], range: null };
        const lastText = scalars[scalars.length - 1];
        const last = { start: target.start + target.text.length - lastText.length, text: lastText, range: null };
        return { target, first, last };
    });
    await locate(context, scope, endpoints.flatMap(({ first, last }) => [first, last]), options, false, nativeProjection, xmlBaseline, state);
    for (let start = 0; start < endpoints.length; start += XML_READ_BATCH_SIZE) {
      const unions = endpoints.slice(start, start + XML_READ_BATCH_SIZE).map(({ target, first, last }) => {
          target.range = first.range.expandTo(last.range);
          const currentText = pristine && xmlBaseline === null ? queueCurrentTextRead(target.range) : null;
          return { target, currentText, xml: currentText ? null : queueRevisionRead(target.range, { paragraph: true }) };
      });
      await syncLocationRead(context, 'combined prose target XML');
      for (const { target, currentText, xml } of unions) {
        if (currentText) {
            if (typeof currentText.value !== 'string' || normalizeWordText(currentText.value) !== target.text) {
                throw new RevisionSafetyError('Located text crosses a revision boundary. Generate a fresh proposal.');
            }
            continue;
        }
        const content = resolveRevisionRead(target.range, xml, { paragraph: true, includeFingerprint: false });
        if ((xml?.currentText && normalizeWordText(xml.currentText.value) !== target.text)
            || content.hasHiddenContent || (content.protectedStructure && !(options.nativeTargets && content.fieldOnlyProtection))
            || content.protectedSpans.some(({ start, end }) => end > start) || content.text !== target.text) {
            throw new RevisionSafetyError('Located text crosses a revision boundary. Generate a fresh proposal.');
        }
      }
    }
}

/** Two native ranges proved the same start offset. Keep only a candidate
 * whose end boundary also maps to the expected final-view offset. */
async function resolveDuplicates(context, scope, duplicates, verified, options, nativeProjection, xmlBaseline) {
    const reads = [];
    for (const [key, candidates] of duplicates) {
        const [offset, text] = JSON.parse(key);
        for (const candidate of candidates) {
            const through = scope.getRange(Word.RangeLocation.start).expandTo(candidate.range.getRange(Word.RangeLocation.end));
            const current = xmlBaseline === null ? queueCurrentTextRead(through) : null;
            reads.push({ key, end: offset + text.length, candidate, current, xml: current ? null : through.getOoxml() });
        }
    }
    if (reads.length > MAX_CANDIDATES) throw new RevisionSafetyError('Too many ambiguous revision matches. Use a smaller selection.');
    await syncLocationRead(context, 'ambiguous target boundaries');
    const accepted = new Map();
    for (const { key, end, candidate, current, xml } of reads) {
        let valid;
        if (current) {
            if (typeof current.value !== 'string') continue;
            const native = normalizeWordText(current.value);
            valid = !endsInsideNativeField(native) && (nativeProjection
                ? nativeProjection.native.startsWith(native) && nativeProjection.offsets[native.length] === end
                : native.length === end);
        } else {
            const state = revisionTextState(xml.value, xmlBaseline === null
                ? { ...options, includeFingerprint: false }
                : { ...options, singleParagraphContent: true, includeFingerprint: false });
            valid = xmlBaseline === null ? state.text.length === end
                : state.paragraphCount === 1 && state.text === xmlBaseline.slice(0, end);
        }
        if (valid) accepted.set(key, accepted.has(key) ? null : candidate.range);
    }
    for (const key of duplicates.keys()) {
        if (!accepted.get(key)) throw new RevisionSafetyError('Ambiguous visible revision target. Generate a fresh proposal.');
        verified.set(key, accepted.get(key));
    }
}

/** Independently prove every editable character when a host's whole-text
 * serializer cannot represent native inline objects. Protected results are
 * excluded; no native prose discrepancy or ambiguous range is tolerated. */
function proseProofTargets(state) {
    const targets = [];
    for (const segment of state.segments) {
        let intervals = [{ start: segment.start, end: segment.start + segment.text.length }];
        for (const span of state.protectedSpans) intervals = intervals.flatMap(({ start, end }) =>
            span.end <= start || span.start >= end ? [{ start, end }]
                : [{ start, end: Math.max(start, span.start) }, { start: Math.min(end, span.end), end }].filter((s) => s.end > s.start));
        for (const interval of intervals) {
            let start = interval.start;
            while (start < interval.end) {
                let end = Math.min(start + 200, interval.end);
                if (end < interval.end && /[\uD800-\uDBFF]/.test(state.text[end - 1])) end--;
                targets.push({ start, text: state.text.slice(start, end), range: null });
                start = end;
                if (targets.length > MAX_TARGETS) throw new RevisionSafetyError('Too many prose ranges to verify safely. Use a smaller selection.');
            }
        }
    }
    return targets;
}

/** Validate baseline state and plan hunks without touching Word. */
function preparePlanFromState(state, read, before, after, options) {
    const readOptions = options.paragraph && options.nativeTargets ? { ...options, singleParagraphContent: true } : options;
    const comparable = (text) => options.paragraph ? normalizeWordText(text) : normalizeRevisionText(text);
    if (comparable(before) !== comparable(state.text)) {
        throw new RevisionSafetyError('Current text differs from the proposal baseline. Generate a fresh proposal.');
    }
    if (read?.currentText && typeof read.currentText.value !== 'string') {
        throw new RevisionSafetyError('Native current text is unreadable before writing. Draft a new proposal.');
    }
    const nativeProjection = read?.currentText && projectNativeText(state,
        read.currentText.value, { trimEnd: !options.paragraph });
    if (read?.currentText && !nativeProjection) recordNativeTextMismatch(read, state, { contextScope: options.contextScope });
    const opaqueObjects = !!(read?.currentText && !nativeProjection && options.paragraph && state.paragraphCount === 1
        && state.inlineFingerprint && state.protectedSpans.length && (!state.protectedStructure || state.fieldOnlyProtection));
    const reviewedDeletion = readOptions.singleParagraphContent && !nativeProjection
        && matchesReviewedDeletion(state, read?.currentText?.value);
    if (read?.currentText && !nativeProjection && !opaqueObjects && !reviewedDeletion) {
        throw new RevisionSafetyError(`Native text and XML disagree before writing (${textMismatchDetail(comparable(state.text), comparable(read.currentText.value))}). Draft a new proposal.`);
    }
    if (!state.hasRevisions && !options.nativeTargets && !state.protectedSpans.length) return null;
    if (!state.fingerprint || (state.protectedStructure && !state.fieldOnlyProtection)) {
        const reasons = state.protectionReasons?.length ? ` (${state.protectionReasons.join(', ')})` : '';
        throw new RevisionSafetyError(`Structural revisions or protected objects prevent this edit${reasons}.`);
    }
    const plannedState = { ...state, text: comparable(state.text) };
    const expected = comparable(after);
    const { hunks, targets } = planEdits(plannedState, expected, options.diffGranularity);
    return {
        readOptions,
        state: plannedState,
        currentText: read?.currentText?.value,
        nativeProjection,
        opaqueObjects,
        reviewedDeletion,
        pristine: isPristineState(plannedState),
        hunks,
        targets,
    };
}

/** Queue reverse-order mutations for one located plan onto `context`. */
function queuePlanMutations(range, hunks) {
    let insertions = 0;
    let deletions = 0;
    let replacements = 0;
    const insertedRanges = [];
    for (const hunk of [...hunks].reverse()) {
        if (hunk.start === hunk.end) {
            const anchor = hunk.anchor?.range || range.getRange(hunk.location === Word.InsertLocation.before
                ? Word.RangeLocation.start : Word.RangeLocation.end);
            insertedRanges.push(anchor.insertText(hunk.text, hunk.location));
            insertions++;
        } else {
            for (let i = hunk.writeRanges.length - 1; i >= 0; i--) {
                const target = hunk.writeRanges[i];
                if (i === 0 && hunk.text) { insertedRanges.push(target.insertText(hunk.text, Word.InsertLocation.replace)); replacements++; }
                else { target.delete(); deletions++; }
            }
        }
    }
    return { insertions, deletions, replacements, insertedRanges };
}

function verificationOptionsFor(state, options) {
    return options.paragraph && state.paragraphCount === 1 && state.inlineFingerprint
        ? { ...options, verifiedInlineFingerprint: state.inlineFingerprint }
        : options;
}

function logAppliedPlan(log, options, hunks, targets, counts) {
    log(options.nativeTargets ? 'Verified edits against native text and positions.' : 'Verified edits against current revision text.', 'info');
    log(`Native diff: ${options.diffGranularity || 'character'} granularity, ${hunks.length} hunk(s), `
        + `${targets.length} search target(s), ${counts.insertions + counts.deletions + counts.replacements} mutation call(s).`, 'info');
}

/** Returns null for pristine legacy ranges; nativeTargets verifies pristine ranges too.
 * All errors here must bypass destructive fallbacks.
 * @param {Word.RequestContext} context @param {Word.Range} range
 * @param {string} before @param {string} after @param {function} [log] @param {object} [options]
 */
export async function tryRevisionDiff(context, range, before, after, log = () => {}, options = {}) {
    let mutationAttempted = false;
    try {
        await loadMutationVerifier();
        // nativeTargets + paragraph is used only for one proven paragraph's
        // Content, so a copied empty export paragraph is not a real boundary.
        const readOptions = options.paragraph && options.nativeTargets ? { ...options, singleParagraphContent: true } : options;
        const ownsTracking = options.trackChanges !== false;

        // Fast path: reuse a single-use preflight plan created on the SAME
        // Word.RequestContext, re-verifying the fresh baseline fingerprint
        // before queuing any mutation.
        const cached = !options.preflightOnly ? preflightPlanCache.get(range) : null;
        if (cached && cached.context === context && cached.before === before && cached.after === after
            && cached.diffGranularity === options.diffGranularity) {
            preflightPlanCache.delete(range);
            if (!cached.hunks.length) return { strategy: 'revision', insertions: 0, deletions: 0, replacements: 0, verified: true };
            if (ownsTracking && !hostSupportsTrackedChanges()) throw new RevisionSafetyError('This Word host cannot enable tracked changes.');
            if (ownsTracking || !cached.batchBaselineVerified) {
                if (ownsTracking) context.document.load('changeTrackingMode');
                const baseline = queueRevisionRead(range, readOptions);
                await context.sync();
                const baselineState = resolveRevisionRead(range, baseline, readOptions);
                if (baselineState.fingerprint !== cached.state.fingerprint
                    || (cached.currentText !== undefined && baseline?.currentText && baseline.currentText.value !== cached.currentText)) {
                    throw new RevisionSafetyError('Revision state changed during location. Generate a fresh proposal.');
                }
            }
            const previousMode = ownsTracking ? context.document.changeTrackingMode : null;
            let counts;
            try {
                if (ownsTracking) {
                    try {
                        context.document.changeTrackingMode = Word.ChangeTrackingMode.trackAll;
                        await context.sync();
                    } catch (error) {
                        throw new RevisionSafetyError(`Could not enable tracked changes (${error.message}); no text was written.`);
                    }
                }
                mutationAttempted = true;
                counts = queuePlanMutations(range, cached.hunks);
                await context.sync();
                await verifyMutationText(context, range, after, verificationOptionsFor(cached.state, options), counts.insertedRanges);
            } finally {
                if (ownsTracking) { context.document.changeTrackingMode = previousMode; await context.sync(); }
            }
            logAppliedPlan(log, options, cached.hunks, cached.targets, counts);
            return { strategy: 'revision', insertions: counts.insertions, deletions: counts.deletions, replacements: counts.replacements, verified: true };
        }

        let state;
        let read;
        if (options.preloadedState) {
            state = options.preloadedState;
            read = options.preloadedRead || null;
        } else {
            read = queueRevisionRead(range, readOptions);
            if (!read) return null;
            await context.sync();
            state = resolveRevisionRead(range, read, readOptions);
        }
        const plan = preparePlanFromState(state, read, before, after, options);
        if (!plan) return null;
        if (!plan.hunks.length) return { strategy: 'revision', insertions: 0, deletions: 0, replacements: 0, verified: true };
        if (ownsTracking && !hostSupportsTrackedChanges()) throw new RevisionSafetyError('This Word host cannot enable tracked changes.');
        if (plan.opaqueObjects) {
            await locate(context, range, [...proseProofTargets(plan.state), ...plan.targets], options, true, null, plan.state.text, plan.state);
            log('Verified all editable prose against native ranges and OOXML positions; native objects remain protected.', 'info');
        } else if (plan.reviewedDeletion) {
            // Shorter native prefixes can omit the extra deletion. Locate by
            // XML offsets and still require each target's native text and XML.
            await locate(context, range, plan.targets, options, true, null, plan.state.text, plan.state);
            log('Verified edit positions against OOXML after Word included a tracked deletion in its reviewed text.', 'info');
        } else {
            await locate(context, range, plan.targets, options, true, plan.nativeProjection, null, plan.state);
        }
        await prepareWriteRanges(context, plan.hunks, plan.pristine);
        // A section preflight locates every revised paragraph before its first
        // write without mutating anything. Cache the verified plan for the
        // imminent write pass, which confirms the baseline before writing.
        if (options.preflightOnly) {
            preflightPlanCache.set(range, {
                context, before, after, diffGranularity: options.diffGranularity,
                readOptions: plan.readOptions, state: plan.state, currentText: plan.currentText,
                pristine: plan.pristine, hunks: plan.hunks, targets: plan.targets,
                opaqueObjects: plan.opaqueObjects, reviewedDeletion: plan.reviewedDeletion,
                batchBaselineVerified: false,
            });
            return { strategy: 'revision', insertions: 0, deletions: 0, replacements: 0 };
        }
        if (ownsTracking) context.document.load('changeTrackingMode');
        const baseline = queueRevisionRead(range, readOptions);
        await context.sync();
        if (resolveRevisionRead(range, baseline, readOptions).fingerprint !== plan.state.fingerprint) {
            throw new RevisionSafetyError('Revision state changed during location. Generate a fresh proposal.');
        }
        const previousMode = ownsTracking ? context.document.changeTrackingMode : null;
        let counts;
        try {
            if (ownsTracking) {
                try {
                    context.document.changeTrackingMode = Word.ChangeTrackingMode.trackAll;
                    await context.sync();
                } catch (error) {
                    throw new RevisionSafetyError(`Could not enable tracked changes (${error.message}); no text was written.`);
                }
            }
            mutationAttempted = true;
            counts = queuePlanMutations(range, plan.hunks);
            await context.sync();
            // Keep immutable-object evidence even when the initial native
            // stream projected exactly. Word may switch equation/field text
            // serialization after a tracked write; fresh XML must prove the
            // final prose and unchanged objects in either location strategy.
            await verifyMutationText(context, range, after, verificationOptionsFor(plan.state, options), counts.insertedRanges);
        } finally {
            if (ownsTracking) { context.document.changeTrackingMode = previousMode; await context.sync(); }
        }
        logAppliedPlan(log, options, plan.hunks, plan.targets, counts);
        return { strategy: 'revision', insertions: counts.insertions, deletions: counts.deletions, replacements: counts.replacements, verified: true };
    } catch (error) {
        if (mutationAttempted) throw error instanceof MutationSafetyError ? error : new MutationSafetyError(error);
        throw error instanceof RevisionSafetyError ? error
            : new RevisionSafetyError(`Revision-safe application failed (${wordErrorDetail(error)}). Inspect Word before retrying.`);
    }
}

/**
 * Batched multi-paragraph preflight for a whole chunk: reuses already-read
 * content states, batches `scope.search()` and candidate prefix/content reads
 * across all paragraphs in the chunk, skips per-candidate OOXML exports on
 * proven-pristine paragraphs, and caches verified single-use plans for the
 * write pass.
 *
 * @param {Word.RequestContext} context
 * @param {Array<{range: Word.Range, before: string, after: string, options: object, preloadedState?: object, preloadedRead?: object}>} items
 * @param {function} [log]
 */
export async function preflightRevisionDiffBatch(context, items, log = () => {}) {
    if (!items.length) return;
    try {
        await loadMutationVerifier();
        // Phase 1: resolve any items without preloaded state in bounded batches.
        const needRead = items.filter((item) => !item.preloadedState);
        for (let start = 0; start < needRead.length; start += XML_READ_BATCH_SIZE) {
            const batch = needRead.slice(start, start + XML_READ_BATCH_SIZE).map((item) => {
                const readOptions = item.options.paragraph && item.options.nativeTargets
                    ? { ...item.options, singleParagraphContent: true } : item.options;
                return { item, readOptions, read: queueRevisionRead(item.range, readOptions) };
            });
            if (batch.some((entry) => entry.read)) await syncLocationRead(context, 'preflight paragraph baselines');
            for (const { item, readOptions, read } of batch) {
                if (!read) continue;
                item.preloadedRead = read;
                item.preloadedState = resolveRevisionRead(item.range, read, readOptions);
            }
        }

        // Phase 2: pure-JS validation + edit planning across all paragraphs.
        const active = [];
        for (const item of items) {
            if (!item.preloadedState) continue;
            const plan = preparePlanFromState(item.preloadedState, item.preloadedRead, item.before, item.after, item.options);
            if (!plan) continue;
            if (!plan.hunks.length) {
                preflightPlanCache.set(item.range, {
                    context, before: item.before, after: item.after, diffGranularity: item.options.diffGranularity,
                    readOptions: plan.readOptions, state: plan.state, currentText: plan.currentText,
                    pristine: plan.pristine, hunks: [], targets: [],
                    opaqueObjects: false, reviewedDeletion: false, batchBaselineVerified: false,
                });
                continue;
            }
            const locateTargets = plan.opaqueObjects ? [...proseProofTargets(plan.state), ...plan.targets] : plan.targets;
            const xmlBaseline = (plan.opaqueObjects || plan.reviewedDeletion) ? plan.state.text : null;
            const pristine = plan.pristine && xmlBaseline === null;
            active.push({
                item, plan, locateTargets, xmlBaseline, pristine,
                nativeProjection: xmlBaseline === null ? plan.nativeProjection : null,
                uniqueTargets: new Map(),
                plannedContexts: new Map(),
                contextSearches: new Map(),
                directSearches: new Map(),
                scopedSearches: new Map(),
                candidates: [],
                verified: new Map(),
                duplicates: new Map(),
                needed: new Set(locateTargets.map((target) => JSON.stringify([target.start, target.text]))),
            });
        }
        if (!active.length) return;

        // Phase 3: batched native searches across all paragraphs (bounded per sync),
        // narrowing high-frequency targets with unique editable context windows
        // first to avoid search candidate explosions.
        const contextSearchQueue = [];
        for (const entry of active) {
            for (const target of entry.locateTargets) {
                const key = JSON.stringify([target.start, target.text]);
                if (!entry.uniqueTargets.has(key)) entry.uniqueTargets.set(key, target);
            }
            for (const [key, target] of entry.uniqueTargets) {
                const ctx = buildUniqueSearchContext(entry.plan.state, target);
                if (!ctx) continue;
                entry.plannedContexts.set(key, ctx);
                if (!entry.contextSearches.has(ctx.text)) {
                    entry.contextSearches.set(ctx.text, null);
                    contextSearchQueue.push({ entry, text: ctx.text });
                }
            }
        }
        for (let start = 0; start < contextSearchQueue.length; start += SEARCH_BATCH_SIZE) {
            const batch = contextSearchQueue.slice(start, start + SEARCH_BATCH_SIZE);
            for (const req of batch) {
                const matches = req.entry.item.range.search(req.text, SEARCH_OPTIONS);
                matches.load('items');
                req.entry.contextSearches.set(req.text, matches);
            }
            await syncLocationRead(context, 'native context search results');
        }

        const searchQueue = [];
        for (const entry of active) {
            for (const [key, target] of entry.uniqueTargets) {
                const ctx = entry.plannedContexts.get(key);
                const ctxRanges = ctx ? entry.contextSearches.get(ctx.text)?.items : null;
                if (ctx && ctxRanges && ctxRanges.length > 0 && ctxRanges.length <= CONTEXT_SEARCH_THRESHOLD * 2
                    && ctxRanges.every((r) => typeof r.search === 'function')) {
                    const pairKey = JSON.stringify([ctx.text, target.text]);
                    let scoped = entry.scopedSearches.get(pairKey);
                    if (!scoped) {
                        scoped = { text: target.text, allowedStarts: new Set(), ctxRanges, matchGroups: [] };
                        entry.scopedSearches.set(pairKey, scoped);
                        for (const ctxRange of ctxRanges) {
                            searchQueue.push({ kind: 'scoped', scope: ctxRange, text: target.text, targetEntry: scoped });
                        }
                    }
                    scoped.allowedStarts.add(target.start);
                } else {
                    let direct = entry.directSearches.get(target.text);
                    if (!direct) {
                        direct = { text: target.text, allowedStarts: new Set(), matches: null };
                        entry.directSearches.set(target.text, direct);
                        searchQueue.push({ kind: 'direct', scope: entry.item.range, text: target.text, targetEntry: direct });
                    }
                    direct.allowedStarts.add(target.start);
                }
            }
        }
        for (let start = 0; start < searchQueue.length; start += SEARCH_BATCH_SIZE) {
            const batch = searchQueue.slice(start, start + SEARCH_BATCH_SIZE);
            for (const req of batch) {
                const matches = req.scope.search(req.text, SEARCH_OPTIONS);
                matches.load('items');
                if (req.kind === 'direct') req.targetEntry.matches = matches;
                else req.targetEntry.matchGroups.push(matches);
            }
            await syncLocationRead(context, 'native search results');
        }

        // Collect all search candidates across paragraphs.
        const allCandidates = [];
        for (const entry of active) {
            for (const direct of entry.directSearches.values()) {
                for (const range of direct.matches.items) {
                    entry.candidates.push({ text: direct.text, range, allowedStarts: direct.allowedStarts });
                    allCandidates.push({ entry, text: direct.text, range, allowedStarts: direct.allowedStarts });
                }
            }
            for (const scoped of entry.scopedSearches.values()) {
                for (const matches of scoped.matchGroups) {
                    for (const range of matches.items) {
                        entry.candidates.push({ text: scoped.text, range, allowedStarts: scoped.allowedStarts });
                        allCandidates.push({ entry, text: scoped.text, range, allowedStarts: scoped.allowedStarts });
                    }
                }
            }
            if (entry.candidates.length > MAX_CANDIDATES) {
                throw new RevisionSafetyError('Too many ambiguous revision matches. Use a smaller selection.');
            }
        }

        // Phase 4: batched candidate prefix & content verification across all paragraphs.
        const pendingXmlVerify = [];
        for (let start = 0; start < allCandidates.length; start += READ_BATCH_SIZE) {
            const batch = allCandidates.slice(start, start + READ_BATCH_SIZE).map((cand) => {
                const scope = cand.entry.item.range;
                const prefix = scope.getRange(Word.RangeLocation.start).expandTo(cand.range.getRange(Word.RangeLocation.start));
                const currentPrefix = queueCurrentTextRead(prefix);
                const currentContent = queueCurrentTextRead(cand.range);
                return {
                    ...cand, currentPrefix, currentContent, prefixRange: prefix,
                    xml: currentContent ? null : queueRevisionRead(cand.range, { paragraph: true }),
                    prefix: currentPrefix ? null : prefix.getOoxml(),
                };
            });
            await syncLocationRead(context, 'current-view search ranges');

            let needsXmlPrefix = false;
            for (const cand of batch) {
                if (cand.entry.xmlBaseline !== null) {
                    if (cand.currentPrefix && typeof cand.currentPrefix.value !== 'string') {
                        throw new RevisionSafetyError('The current-view revision prefix is unreadable. Generate a fresh proposal.');
                    }
                    if (cand.currentPrefix && normalizeWordText(cand.currentPrefix.value)) {
                        cand.prefix = cand.prefixRange.getOoxml();
                        needsXmlPrefix = true;
                    }
                }
            }
            if (needsXmlPrefix) {
                await syncLocationRead(context, 'nonempty XML position prefixes');
            }

            for (const cand of batch) {
                const { entry } = cand;
                const { xmlBaseline, nativeProjection, needed, pristine } = entry;
                const options = entry.item.options;
                if (cand.currentPrefix && typeof cand.currentPrefix.value !== 'string') {
                    throw new RevisionSafetyError('The current-view revision prefix is unreadable. Generate a fresh proposal.');
                }
                if (cand.currentContent && typeof cand.currentContent.value !== 'string') {
                    throw new RevisionSafetyError('The current-view search target is unreadable. Generate a fresh proposal.');
                }
                if (xmlBaseline !== null && !cand.currentContent) {
                    throw new RevisionSafetyError('Native prose verification is unavailable. No text was written.');
                }
                if (cand.currentContent && normalizeWordText(cand.currentContent.value) !== cand.text) continue;
                const prefix = cand.currentPrefix && normalizeWordText(cand.currentPrefix.value);
                if (prefix && endsInsideNativeField(prefix)) continue;
                if (nativeProjection && prefix !== null && !nativeProjection.native.startsWith(prefix)) continue;
                const prefixState = xmlBaseline !== null && cand.currentPrefix && !prefix
                    ? { text: '', paragraphCount: 1 }
                    : cand.currentPrefix && xmlBaseline === null ? null : revisionTextState(cand.prefix.value,
                        xmlBaseline === null ? { ...options, includeFingerprint: false }
                            : { ...options, singleParagraphContent: true, includeFingerprint: false });
                if (xmlBaseline !== null && prefixState.paragraphCount !== 1) continue;
                const prefixText = prefixState?.text;
                if (xmlBaseline !== null && !xmlBaseline.startsWith(prefixText)) continue;
                const offset = cand.currentPrefix && xmlBaseline === null
                    ? nativeProjection ? nativeProjection.offsets[prefix.length] : prefix.length
                    : prefixText.length;
                if (!cand.allowedStarts.has(offset)) continue;
                const key = JSON.stringify([offset, cand.text]);
                if (!needed.has(key)) continue;
                if (pristine && cand.currentContent) {
                    if (entry.verified.has(key)) {
                        entry.duplicates.set(key, [...(entry.duplicates.get(key) || [{ ...cand, range: entry.verified.get(key) }]), cand]);
                    } else {
                        entry.verified.set(key, cand.range);
                    }
                } else {
                    pendingXmlVerify.push({ ...cand, key });
                }
            }
        }

        // Phase 5: bounded OOXML target verification for non-pristine paragraphs only.
        for (let start = 0; start < pendingXmlVerify.length; start += XML_READ_BATCH_SIZE) {
            const batch = pendingXmlVerify.slice(start, start + XML_READ_BATCH_SIZE);
            let queued = false;
            for (const cand of batch) {
                if (!cand.xml) {
                    cand.xml = queueRevisionRead(cand.range, { paragraph: true });
                    queued = true;
                }
            }
            if (queued) await syncLocationRead(context, 'verified prose target XML');
            for (const cand of batch) {
                const { entry } = cand;
                const options = entry.item.options;
                const content = resolveRevisionRead(cand.range, cand.xml, { paragraph: true, includeFingerprint: false });
                if (content.hasHiddenContent || (content.protectedStructure && !(options.nativeTargets && content.fieldOnlyProtection))
                    || content.protectedSpans.some(({ start: s, end: e }) => e > s) || content.text !== cand.text) continue;
                if (entry.verified.has(cand.key)) {
                    entry.duplicates.set(cand.key, [...(entry.duplicates.get(cand.key) || [{ ...cand, range: entry.verified.get(cand.key) }]), cand]);
                } else {
                    entry.verified.set(cand.key, cand.range);
                }
            }
        }

        // Phase 6: resolve rare duplicates / greedy self-overlapping targets.
        for (const entry of active) {
            const { item, locateTargets, verified, duplicates, nativeProjection, xmlBaseline, pristine } = entry;
            if (duplicates.size) {
                await resolveDuplicates(context, item.range, duplicates, verified, item.options, nativeProjection, xmlBaseline);
            }
            for (const target of locateTargets) {
                target.range = verified.get(JSON.stringify([target.start, target.text]));
            }
            const missing = locateTargets.filter((target) => !target.range);
            if (missing.length) {
                const endpoints = missing.map((target) => {
                    const scalars = Array.from(target.text);
                    const first = { start: target.start, text: scalars[0], range: null };
                    const lastText = scalars[scalars.length - 1];
                    const last = { start: target.start + target.text.length - lastText.length, text: lastText, range: null };
                    return { target, first, last };
                });
                await locate(context, item.range, endpoints.flatMap(({ first, last }) => [first, last]),
                    item.options, false, nativeProjection, xmlBaseline, entry.plan.state);
                for (let start = 0; start < endpoints.length; start += XML_READ_BATCH_SIZE) {
                    const unions = endpoints.slice(start, start + XML_READ_BATCH_SIZE).map(({ target, first, last }) => {
                        target.range = first.range.expandTo(last.range);
                        const currentText = pristine ? queueCurrentTextRead(target.range) : null;
                        return { target, currentText, xml: currentText ? null : queueRevisionRead(target.range, { paragraph: true }) };
                    });
                    await syncLocationRead(context, 'combined prose target XML');
                    for (const { target, currentText, xml } of unions) {
                        if (currentText) {
                            if (typeof currentText.value !== 'string' || normalizeWordText(currentText.value) !== target.text) {
                                throw new RevisionSafetyError('Located text crosses a revision boundary. Generate a fresh proposal.');
                            }
                            continue;
                        }
                        const content = resolveRevisionRead(target.range, xml, { paragraph: true, includeFingerprint: false });
                        if ((xml?.currentText && normalizeWordText(xml.currentText.value) !== target.text)
                            || content.hasHiddenContent || (content.protectedStructure && !(item.options.nativeTargets && content.fieldOnlyProtection))
                            || content.protectedSpans.some(({ start: s, end: e }) => e > s) || content.text !== target.text) {
                            throw new RevisionSafetyError('Located text crosses a revision boundary. Generate a fresh proposal.');
                        }
                    }
                }
            }
        }

        // Phase 7: batched combined-range verification (>200 char hunks).
        const combinedAll = [];
        for (const entry of active) {
            for (const hunk of entry.plan.hunks) {
                const groups = hunk.targetGroups.length ? hunk.targetGroups : hunk.targets.map((target) => [target]);
                hunk.writeRanges = groups.map((group) => {
                    if (group.length === 1) return group[0].range;
                    const range = group[0].range.expandTo(group.at(-1).range);
                    combinedAll.push({ range, text: group.map((target) => target.text).join(''), pristine: entry.pristine });
                    return range;
                });
            }
        }
        for (let start = 0; start < combinedAll.length; start += XML_READ_BATCH_SIZE) {
            const batch = combinedAll.slice(start, start + XML_READ_BATCH_SIZE).map((target) => {
                const currentText = target.pristine ? queueCurrentTextRead(target.range) : null;
                return { ...target, currentText, read: currentText ? null : queueRevisionRead(target.range, { paragraph: true }) };
            });
            await syncLocationRead(context, 'combined mutation ranges');
            for (const { range, text, currentText, read } of batch) {
                if (currentText) {
                    if (typeof currentText.value !== 'string' || normalizeWordText(currentText.value) !== text) {
                        throw new RevisionSafetyError('Combined mutation range crosses hidden or protected content. No text was written.');
                    }
                    continue;
                }
                if (!read) throw new RevisionSafetyError('Combined mutation range cannot be verified. No text was written.');
                const state = resolveRevisionRead(range, read, { paragraph: true, includeFingerprint: false });
                if ((read.currentText && normalizeWordText(read.currentText.value) !== text)
                    || state.text !== text || state.hasHiddenContent || state.protectedStructure || state.protectedSpans.length) {
                    throw new RevisionSafetyError('Combined mutation range crosses hidden or protected content. No text was written.');
                }
            }
        }

        // Phase 8: log special modes and cache verified single-use plans.
        for (const entry of active) {
            const { item, plan } = entry;
            if (plan.opaqueObjects) {
                log('Verified all editable prose against native ranges and OOXML positions; native objects remain protected.', 'info');
            } else if (plan.reviewedDeletion) {
                log('Verified edit positions against OOXML after Word included a tracked deletion in its reviewed text.', 'info');
            }
            preflightPlanCache.set(item.range, {
                context, before: item.before, after: item.after, diffGranularity: item.options.diffGranularity,
                readOptions: plan.readOptions, state: plan.state, currentText: plan.currentText,
                pristine: plan.pristine, hunks: plan.hunks, targets: plan.targets,
                opaqueObjects: plan.opaqueObjects, reviewedDeletion: plan.reviewedDeletion,
                batchBaselineVerified: false,
            });
        }
    } catch (error) {
        throw error instanceof RevisionSafetyError ? error
            : new RevisionSafetyError(`Revision-safe application failed (${wordErrorDetail(error)}). Inspect Word before retrying.`);
    }
}

/**
 * Inspects a cached preflight plan for `(context, range)` without consuming it.
 * Used by the reassembler to group contiguous verified paragraphs into bounded
 * write batches.
 */
export function peekCachedPreflightPlan(context, range, before, after, diffGranularity) {
    const cached = preflightPlanCache.get(range);
    if (!cached || cached.context !== context || cached.before !== before || cached.after !== after
        || cached.diffGranularity !== diffGranularity) return null;
    return cached;
}

/**
 * Confirms the baseline fingerprints of all cached plans in bounded batches
 * right before entering the write loop. When `requireFullXml` is false and a
 * paragraph is pristine with WordApi 1.4 `getReviewedText`, verifies its
 * current text; when true, verifies full OOXML fingerprint too.
 */
export async function confirmPreflightBaselines(context, ranges, { requireFullXml = true } = {}) {
    const entries = ranges.map((range) => ({ range, cached: preflightPlanCache.get(range) }))
        .filter(({ cached }) => cached && cached.context === context && cached.hunks.length > 0);
    for (let start = 0; start < entries.length; start += XML_READ_BATCH_SIZE) {
        const batch = entries.slice(start, start + XML_READ_BATCH_SIZE).map(({ range, cached }) => {
            if (!requireFullXml && cached.pristine && cached.currentText !== undefined) {
                const currentText = queueCurrentTextRead(range);
                if (currentText) return { range, cached, currentText, read: null };
            }
            return { range, cached, currentText: null, read: queueRevisionRead(range, cached.readOptions) };
        });
        await syncLocationRead(context, 'pre-write revision baselines');
        for (const { range, cached, currentText, read } of batch) {
            if (currentText) {
                if (typeof currentText.value !== 'string' || currentText.value !== cached.currentText) {
                    throw new RevisionSafetyError('Revision state changed during location. Generate a fresh proposal.');
                }
                cached.batchBaselineVerified = true;
                continue;
            }
            const state = resolveRevisionRead(range, read, cached.readOptions);
            if (state.fingerprint !== cached.state.fingerprint
                || (cached.currentText !== undefined && read?.currentText && read.currentText.value !== cached.currentText)) {
                throw new RevisionSafetyError('Revision state changed during location. Generate a fresh proposal.');
            }
            cached.batchBaselineVerified = true;
        }
    }
}

/**
 * Applies a bounded batch of preflighted paragraphs (already in reverse
 * document order) in ONE mutation `context.sync()` followed by ONE batched
 * `verifyMutationTextBatch()` read-back. Caller owns tracking mode.
 *
 * @param {Word.RequestContext} context
 * @param {Array<{range: Word.Range, before: string, after: string, options: object}>} batchItems
 * @param {function} [log]
 * @returns {Promise<Array<{strategy: string, insertions: number, deletions: number, replacements: number, verified: boolean}>>}
 */
export async function applyRevisionDiffBatch(context, batchItems, log = () => {}) {
    if (!batchItems.length) return [];
    let mutationAttempted = false;
    try {
        await loadMutationVerifier();
        const plans = batchItems.map((item) => {
            const cached = preflightPlanCache.get(item.range);
            if (!cached || cached.context !== context || cached.before !== item.before || cached.after !== item.after
                || cached.diffGranularity !== item.options.diffGranularity) {
                throw new RevisionSafetyError('Missing verified preflight plan for batched write.');
            }
            preflightPlanCache.delete(item.range);
            return { item, cached };
        });

        // Verify any unconfirmed baselines in one batched sync before mutating.
        const unconfirmed = plans.filter(({ cached }) => cached.hunks.length > 0 && !cached.batchBaselineVerified);
        if (unconfirmed.length) {
            const reads = unconfirmed.map(({ item, cached }) => {
                if (cached.pristine && cached.currentText !== undefined) {
                    const currentText = queueCurrentTextRead(item.range);
                    if (currentText) return { item, cached, currentText, read: null };
                }
                return { item, cached, currentText: null, read: queueRevisionRead(item.range, cached.readOptions) };
            });
            await syncLocationRead(context, 'pre-write revision baselines');
            for (const { item, cached, currentText, read } of reads) {
                if (currentText) {
                    if (typeof currentText.value !== 'string' || currentText.value !== cached.currentText) {
                        throw new RevisionSafetyError('Revision state changed during location. Generate a fresh proposal.');
                    }
                    continue;
                }
                const state = resolveRevisionRead(item.range, read, cached.readOptions);
                if (state.fingerprint !== cached.state.fingerprint
                    || (cached.currentText !== undefined && read?.currentText && read.currentText.value !== cached.currentText)) {
                    throw new RevisionSafetyError('Revision state changed during location. Generate a fresh proposal.');
                }
            }
        }

        const results = [];
        const verifyEntries = [];
        for (const { item, cached } of plans) {
            if (!cached.hunks.length) {
                results.push({ strategy: 'revision', insertions: 0, deletions: 0, replacements: 0, verified: true });
                continue;
            }
            mutationAttempted = true;
            const counts = queuePlanMutations(item.range, cached.hunks);
            results.push({
                strategy: 'revision',
                insertions: counts.insertions,
                deletions: counts.deletions,
                replacements: counts.replacements,
                verified: true,
            });
            verifyEntries.push({
                range: item.range,
                expected: item.after,
                options: verificationOptionsFor(cached.state, item.options),
                insertedRanges: counts.insertedRanges,
                item,
                cached,
                counts,
            });
        }

        if (verifyEntries.length) {
            await context.sync();
            await verifyMutationTextBatch(context, verifyEntries);
            for (const { item, cached, counts } of verifyEntries) {
                logAppliedPlan(log, item.options, cached.hunks, cached.targets, counts);
            }
        }
        return results;
    } catch (error) {
        if (mutationAttempted) throw error instanceof MutationSafetyError ? error : new MutationSafetyError(error);
        throw error instanceof RevisionSafetyError ? error
            : new RevisionSafetyError(`Revision-safe application failed (${wordErrorDetail(error)}). Inspect Word before retrying.`);
    }
}
