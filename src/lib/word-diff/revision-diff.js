/** Map final-view differences to verified Word ranges, preserving earlier revisions. */
import { textEditHunks, touchesProtectedSpan } from '../text-edit-plan.js';
import DiffMatchPatch from './diff-wordmode.js';
import { diff_sentenceMode } from './sentence-diff.js';
import { recordNativeTextMismatch } from '../native-text-diagnostics.js';
import { queueRevisionRead, resolveRevisionRead, revisionTextState, normalizeRevisionText,
    RevisionSafetyError, MutationSafetyError, verifyMutationText, loadMutationVerifier, hostSupportsTrackedChanges,
    normalizeWordText, textMismatchDetail, queueCurrentTextRead, wordErrorDetail, projectNativeText,
    matchesReviewedDeletion } from '../word-revisions.js';

const MAX_TARGETS = 256;
const MAX_CANDIDATES = 1024;
const READ_BATCH_SIZE = 24;
const MAX_ANCHOR_CHARS = 64;
const CONTEXT_SEARCH_THRESHOLD = 4;
const MAX_CONTEXT_CHARS = 200;
const SEARCH_OPTIONS = { matchCase: true, matchWholeWord: false, matchWildcards: false,
    ignorePunct: false, ignoreSpace: false, matchPrefix: false, matchSuffix: false };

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
        : granularity === 'sentence' ? diff_sentenceMode : undefined;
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
async function prepareWriteRanges(context, hunks) {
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
    for (let start = 0; start < combined.length; start += READ_BATCH_SIZE) {
        const batch = combined.slice(start, start + READ_BATCH_SIZE)
            .map((target) => ({ ...target, read: queueRevisionRead(target.range, { paragraph: true }) }));
        await syncLocationRead(context, 'combined mutation ranges');
        for (const { range, text, read } of batch) {
            if (!read) throw new RevisionSafetyError('Combined mutation range cannot be verified. No text was written.');
            const state = resolveRevisionRead(range, read, { paragraph: true });
            if ((read.currentText && normalizeWordText(read.currentText.value) !== text)
                || state.text !== text || state.hasHiddenContent || state.protectedStructure || state.protectedSpans.length) {
                throw new RevisionSafetyError('Combined mutation range crosses hidden or protected content. No text was written.');
            }
        }
    }
}

async function locate(context, scope, targets, options, allowSplit = true, nativeProjection = null, xmlBaseline = null, state = null) {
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
                    xmlBaseline === null ? options : { ...options, singleParagraphContent: true });
            if (xmlBaseline !== null && prefixState.paragraphCount !== 1) continue;
            const prefixText = prefixState?.text;
            if (xmlBaseline !== null && !xmlBaseline.startsWith(prefixText)) continue;
            const offset = candidate.currentPrefix && xmlBaseline === null
                ? nativeProjection ? nativeProjection.offsets[prefix.length] : prefix.length
                : prefixText.length;
            if (!candidate.allowedStarts.has(offset)) continue;
            const key = JSON.stringify([offset, candidate.text]);
            if (!needed.has(key)) continue;
            selected.push({ ...candidate, key, xml: candidate.xml || queueRevisionRead(candidate.range, { paragraph: true }) });
        }
        // Full OOXML exports are expensive in macOS Word. Read only the
        // candidates at requested native offsets, rather than every repeated
        // character match and every prefix in the paragraph.
        if (selected.some((candidate) => candidate.currentContent)) await syncLocationRead(context, 'verified prose target XML');
        for (const candidate of selected) {
            const content = resolveRevisionRead(candidate.range, candidate.xml, { paragraph: true });
            if (content.hasHiddenContent || (content.protectedStructure && !(options.nativeTargets && content.fieldOnlyProtection))
                || content.protectedSpans.some(({ start, end }) => end > start) || content.text !== candidate.text) continue;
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
    await locate(context, scope, endpoints.flatMap(({ first, last }) => [first, last]), options, false, nativeProjection, xmlBaseline);
    for (let start = 0; start < endpoints.length; start += READ_BATCH_SIZE) {
      const unions = endpoints.slice(start, start + READ_BATCH_SIZE).map(({ target, first, last }) => {
          target.range = first.range.expandTo(last.range);
          return { target, xml: queueRevisionRead(target.range, { paragraph: true }) };
      });
      await syncLocationRead(context, 'combined prose target XML');
      for (const { target, xml } of unions) {
        const content = resolveRevisionRead(target.range, xml, { paragraph: true });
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
            const state = revisionTextState(xml.value, xmlBaseline === null ? options : { ...options, singleParagraphContent: true });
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
        const read = queueRevisionRead(range, readOptions);
        if (!read) return null;
        await context.sync();
        const state = resolveRevisionRead(range, read, readOptions);
        // Paragraph reads preserve actual manual line breaks. Whole-range
        // protocols normalize the native terminal paragraph boundary.
        const comparable = (text) => options.paragraph
            ? normalizeWordText(text) : normalizeRevisionText(text);
        if (comparable(before) !== comparable(state.text)) {
            throw new RevisionSafetyError('Current text differs from the proposal baseline. Generate a fresh proposal.');
        }
        if (read.currentText && typeof read.currentText.value !== 'string') {
            throw new RevisionSafetyError('Native current text is unreadable before writing. Draft a new proposal.');
        }
        const nativeProjection = read.currentText && projectNativeText(state,
            read.currentText.value, { trimEnd: !options.paragraph });
        if (read.currentText && !nativeProjection) recordNativeTextMismatch(read, state, { contextScope: options.contextScope });
        const opaqueObjects = !!(read.currentText && !nativeProjection && options.paragraph && state.paragraphCount === 1
            && state.inlineFingerprint && state.protectedSpans.length && (!state.protectedStructure || state.fieldOnlyProtection));
        const reviewedDeletion = readOptions.singleParagraphContent && !nativeProjection
            && matchesReviewedDeletion(state, read.currentText?.value);
        if (read.currentText && !nativeProjection && !opaqueObjects && !reviewedDeletion) {
            throw new RevisionSafetyError(`Native text and XML disagree before writing (${textMismatchDetail(comparable(state.text), comparable(read.currentText.value))}). Draft a new proposal.`);
        }
        if (!state.hasRevisions && !options.nativeTargets && !state.protectedSpans.length) return null;
        if (!state.fingerprint || (state.protectedStructure && !state.fieldOnlyProtection)) {
            throw new RevisionSafetyError('Structural revisions or protected objects prevent this edit.');
        }
        state.text = comparable(state.text);
        const expected = comparable(after);
        const { hunks, targets } = planEdits(state, expected, options.diffGranularity);
        if (!hunks.length) return { strategy: 'revision', insertions: 0, deletions: 0, replacements: 0 };
        const ownsTracking = options.trackChanges !== false;
        if (ownsTracking && !hostSupportsTrackedChanges()) throw new RevisionSafetyError('This Word host cannot enable tracked changes.');
        if (opaqueObjects) {
            await locate(context, range, [...proseProofTargets(state), ...targets], options, true, null, state.text, state);
            log('Verified all editable prose against native ranges and OOXML positions; native objects remain protected.', 'info');
        } else if (reviewedDeletion) {
            // Shorter native prefixes can omit the extra deletion. Locate by
            // XML offsets and still require each target's native text and XML.
            await locate(context, range, targets, options, true, null, state.text, state);
            log('Verified edit positions against OOXML after Word included a tracked deletion in its reviewed text.', 'info');
        } else await locate(context, range, targets, options, true, nativeProjection, null, state);
        await prepareWriteRanges(context, hunks);
        if (ownsTracking) context.document.load('changeTrackingMode');
        const baseline = queueRevisionRead(range, readOptions);
        await context.sync();
        if (resolveRevisionRead(range, baseline, readOptions).fingerprint !== state.fingerprint) {
            throw new RevisionSafetyError('Revision state changed during location. Generate a fresh proposal.');
        }
        // A section can locate every revised paragraph before its first
        // write. The write pass repeats location and baseline validation so
        // this read-only check never becomes a stale permission to mutate.
        if (options.preflightOnly) return { strategy: 'revision', insertions: 0, deletions: 0, replacements: 0 };
        const previousMode = ownsTracking ? context.document.changeTrackingMode : null;
        let insertions = 0;
        let deletions = 0;
        let replacements = 0;
        const insertedRanges = [];
        try {
            if (ownsTracking) {
                try {
                    context.document.changeTrackingMode = Word.ChangeTrackingMode.trackAll;
                    await context.sync();
                } catch (error) {
                    throw new RevisionSafetyError(`Could not enable tracked changes (${error.message}); no text was written.`);
                }
            }
            for (const hunk of [...hunks].reverse()) {
                mutationAttempted = true;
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
            await context.sync();
            // Keep immutable-object evidence even when the initial native
            // stream projected exactly. Word may switch equation/field text
            // serialization after a tracked write; fresh XML must prove the
            // final prose and unchanged objects in either location strategy.
            await verifyMutationText(context, range, after, options.paragraph && state.paragraphCount === 1 && state.inlineFingerprint
                ? { ...options, verifiedInlineFingerprint: state.inlineFingerprint } : options, insertedRanges);
        } finally {
            if (ownsTracking) { context.document.changeTrackingMode = previousMode; await context.sync(); }
        }
        log(options.nativeTargets ? 'Verified edits against native text and positions.' : 'Verified edits against current revision text.', 'info');
        log(`Native diff: ${options.diffGranularity || 'character'} granularity, ${hunks.length} hunk(s), `
            + `${targets.length} search target(s), ${insertions + deletions + replacements} mutation call(s).`, 'info');
        return { strategy: 'revision', insertions, deletions, replacements };
    } catch (error) {
        if (mutationAttempted) throw error instanceof MutationSafetyError ? error : new MutationSafetyError(error);
        throw error instanceof RevisionSafetyError ? error
            : new RevisionSafetyError(`Revision-safe application failed (${wordErrorDetail(error)}). Inspect Word before retrying.`);
    }
}
