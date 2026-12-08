/** @jest-environment jsdom */

import { applyChunkResults } from '../src/lib/reassembler.js';
import { tryRevisionDiff } from '../src/lib/word-diff/revision-diff.js';
import { computeDiff, computeCharEdits } from '../src/lib/word-diff/index.js';
import { textEditHunks } from '../src/lib/text-edit-plan.js';
import { documentPartRoot } from '../src/lib/ooxml-text.js';
import { revisionTextState } from '../src/lib/word-revisions.js';
import { watchSelection, suspendSelectionWatch, resumeSelectionWatch } from '../src/taskpane/word-actions.js';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const PKG = 'http://schemas.microsoft.com/office/2006/xmlPackage';
const escape = (text) => text.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');

/**
 * Multi-paragraph Word world with realistic multi-part OPC packages (including
 * bulky styles/theme XML), native getReviewedText, tracked revisions, and
 * precise instrumentation of sync, getOoxml, search, and mutation counts.
 */
function multiParagraphWorld(paragraphTexts, { bloatBytes = 4096, equations = {} } = {}) {
    const stylesPadding = '<w:style w:type="paragraph" w:styleId="Pad"><w:name w:val="Pad"/></w:style>'.repeat(Math.ceil(bloatBytes / 80));
    const stats = { syncs: 0, xmlReads: 0, searches: 0, writes: 0 };
    let seq = 0;

    function buildPara(text, paraIndex) {
        const eq = equations[paraIndex];
        const atoms = [];
        if (eq) {
            const pos = text.indexOf(eq.text);
            const before = text.slice(0, pos);
            const after = text.slice(pos + eq.text.length);
            for (const ch of Array.from(before)) atoms.push({ text: ch, type: 'plain', id: ++seq });
            Array.from(eq.text).forEach((ch, idx) => atoms.push({ text: ch, type: 'plain', id: ++seq, math: eq, mathStart: idx === 0 }));
            for (const ch of Array.from(after)) atoms.push({ text: ch, type: 'plain', id: ++seq });
        } else {
            for (const ch of Array.from(text)) atoms.push({ text: ch, type: 'plain', id: ++seq });
        }
        const ranges = [];
        const toXml = (slice) => {
            const inner = slice.map((atom) => {
                if (atom.math) return atom.mathStart ? atom.math.xml : '';
                const run = `<w:r><w:${atom.type === 'del' ? 'delText' : 't'}>${escape(atom.text)}</w:${atom.type === 'del' ? 'delText' : 't'}></w:r>`;
                return atom.type === 'plain' ? run : `<w:${atom.type} w:id="${atom.id}" w:author="Claric">${run}</w:${atom.type}>`;
            }).join('');
            return `<pkg:package xmlns:pkg="${PKG}">`
                + `<pkg:part pkg:name="/word/styles.xml"><pkg:xmlData><w:styles xmlns:w="${W}">${stylesPadding}</w:styles></pkg:xmlData></pkg:part>`
                + `<pkg:part pkg:name="/word/document.xml"><pkg:xmlData><w:document xmlns:w="${W}"><w:body><w:p>${inner}</w:p></w:body></w:document></pkg:xmlData></pkg:part>`
                + '</pkg:package>';
        };
        const toReviewed = (slice) => slice.filter((a) => a.type !== 'del').map((a) => (a.math ? (a.mathStart ? a.math.native : '') : a.text)).join('');

        function makeRange(start, end, isScope = false) {
            const span = { start, end, isScope };
            ranges.push(span);
            const range = {
                _span: span,
                load: jest.fn(),
                get text() { return atoms.slice(span.start, span.end).map((a) => a.text).join(''); },
                getOoxml: jest.fn(() => {
                    stats.xmlReads++;
                    return { value: toXml(atoms.slice(span.start, span.end)) };
                }),
                getReviewedText: jest.fn(() => ({ value: toReviewed(atoms.slice(span.start, span.end)) })),
                getRange: (loc) => loc === 'Start' ? makeRange(span.start, span.start)
                    : loc === 'End' ? makeRange(span.end, span.end) : makeRange(span.start, span.end),
                expandTo: (other) => makeRange(Math.min(span.start, other._span.start), Math.max(span.end, other._span.end)),
                search: jest.fn((needle) => {
                    stats.searches++;
                    const raw = atoms.slice(span.start, span.end).map((a) => a.text).join('');
                    const items = [];
                    let pos = 0;
                    while ((pos = raw.indexOf(needle, pos)) !== -1) {
                        const first = Array.from(raw.slice(0, pos)).length;
                        const last = first + Array.from(needle).length;
                        items.push(makeRange(span.start + first, span.start + last));
                        pos += needle.length;
                    }
                    return { items, load: jest.fn() };
                }),
                delete: jest.fn(() => {
                    stats.writes++;
                    for (const atom of atoms.slice(span.start, span.end)) {
                        atom.type = 'del';
                        atom.id = ++seq;
                    }
                }),
                insertText: jest.fn((inserted, location) => {
                    stats.writes++;
                    if (location === 'Replace') {
                        for (const atom of atoms.slice(span.start, span.end)) {
                            atom.type = 'del';
                            atom.id = ++seq;
                        }
                    }
                    const at = location === 'Before' ? span.start : span.end;
                    const added = Array.from(inserted).map((ch) => ({ text: ch, type: 'ins', id: ++seq }));
                    atoms.splice(at, 0, ...added);
                    for (const live of ranges) {
                        if (live.start >= at && live !== span && !live.isScope) live.start += added.length;
                        if (live.end > at || live === span || live.isScope) live.end += added.length;
                    }
                    return makeRange(at, at + added.length);
                }),
            };
            return range;
        }

        const scope = makeRange(0, atoms.length, true);
        const paragraph = {
            load: jest.fn(),
            get text() { return scope.text; },
            parentTableOrNullObject: { isNullObject: true, load: jest.fn() },
            getOoxml: scope.getOoxml,
            getRange: () => scope,
            delete: jest.fn(),
            insertParagraph: jest.fn(),
        };
        return { atoms, scope, paragraph, visibleText: () => toReviewed(atoms) };
    }

    const paras = paragraphTexts.map((text, idx) => buildPara(text, idx));
    const chunkRange = {
        isNullObject: false,
        load: jest.fn(),
        get text() { return paras.map((p) => p.scope.text).join('\r'); },
        paragraphs: { items: paras.map((p) => p.paragraph), load: jest.fn() },
    };
    const context = {
        sync: jest.fn(async () => { stats.syncs++; }),
        document: {
            changeTrackingMode: 'Off',
            load: jest.fn(),
            getBookmarkRangeOrNullObject: jest.fn(() => chunkRange),
        },
    };
    global.Word = {
        run: async (fn) => fn(context),
        RangeLocation: { start: 'Start', end: 'End', content: 'Content' },
        InsertLocation: { before: 'Before', after: 'After', replace: 'Replace' },
        ChangeTrackingMode: { trackAll: 'TrackAll', off: 'Off' },
    };
    return { paras, chunkRange, context, stats };
}

afterEach(() => {
    delete global.Word;
    delete global.Office;
    jest.useRealTimers();
});

describe('Apply changes performance optimizations', () => {
    test('20-paragraph chunk apply batches preflight, baseline, writes, and verification into bounded syncs and XML reads', async () => {
        const before = Array.from({ length: 20 }, (_, i) => (
            `Paragraph ${i + 1}: The investigation demonstrated substantial improvement in reproducibility across experimental trials.`
        ));
        const after = Array.from({ length: 20 }, (_, i) => (
            `Paragraph ${i + 1}: The analysis showed considerable gains in reliability across experimental trials.`
        ));
        const w = multiParagraphWorld(before);
        const chunk = {
            id: 'sec-1',
            startIndex: 0,
            endIndex: before.length - 1,
            paragraphs: before.map((text) => ({ text })),
        };
        const result = await applyChunkResults(
            [{ chunkId: 'sec-1', status: 'fulfilled', chunk, amendment: after.join('\n') }],
            new Map([['sec-1', '_sec1']]),
            { trackChangesEnabled: true, lineDiffEnabled: false, log: jest.fn() }
        );

        expect(result).toMatchObject({ amendmentsApplied: 1, appliedParagraphs: 20, errors: [] });
        expect(w.paras.map((p) => p.visibleText())).toEqual(after);
        expect(w.context.document.changeTrackingMode).toBe('Off');
        // Previously ~265 syncs and ~320 getOoxml() calls for 20 changed paragraphs.
        // Batched preflight + pristine fast-verify + bounded write batches keep
        // this under 22 syncs and 45 XML reads (re-anchor + content read only).
        expect(w.stats.syncs).toBeLessThanOrEqual(22);
        expect(w.stats.xmlReads).toBeLessThanOrEqual(45);
        // Word-level inline-separator coalescing keeps mutations minimal (2 per para = 40 vs 100 uncoalesced).
        expect(w.stats.writes).toBeLessThanOrEqual(45);
    });

    test('20-paragraph Chinese chunk apply coalesces fragmented edits and completes with bounded syncs', async () => {
        const before = Array.from({ length: 20 }, (_, i) => (
            `第${i + 1}段：本研究提出了一种基于深度学习的新型多模态融合框架，旨在解决现有方法在复杂场景下泛化能力不足的问题。通过引入自适应注意力机制和跨模态对比学习策略，该方法在公开基准数据集上保持稳定表现。`
        ));
        const after = Array.from({ length: 20 }, (_, i) => (
            `第${i + 1}段：本文构建了一种面向复杂场景的深度多模态融合架构，以克服传统方法泛化性能受限的瓶颈。通过引入自适应注意力机制与跨模态对比学习策略，该方法在公开基准数据集上保持稳定表现。`
        ));
        const w = multiParagraphWorld(before);
        const chunk = {
            id: 'zh-1',
            startIndex: 0,
            endIndex: before.length - 1,
            paragraphs: before.map((text) => ({ text })),
        };
        const result = await applyChunkResults(
            [{ chunkId: 'zh-1', status: 'fulfilled', chunk, amendment: after.join('\n') }],
            new Map([['zh-1', '_zh1']]),
            { trackChangesEnabled: true, lineDiffEnabled: false, log: jest.fn() }
        );

        expect(result).toMatchObject({ amendmentsApplied: 1, appliedParagraphs: 20, errors: [] });
        expect(w.paras.map((p) => p.visibleText())).toEqual(after);
        expect(w.stats.syncs).toBeLessThanOrEqual(25);
        // Semantic cleanup on CJK cuts ~12+ fragmented 1-char hunks/para down to ~2-3 clean phrase mutations.
        expect(w.stats.writes).toBeLessThanOrEqual(60);
    });

    test('OPC package fast-slicing matches full-package parsing and preserves hyperlink relationships', () => {
        const stylesBloat = '<w:style w:type="paragraph" w:styleId="S"><w:name w:val="S"/></w:style>'.repeat(1500);
        const url = 'https://example.org/paper';
        const ooxml = `<pkg:package xmlns:pkg="${PKG}">`
            + `<pkg:part pkg:name="/word/styles.xml"><pkg:xmlData><w:styles xmlns:w="${W}">${stylesBloat}</w:styles></pkg:xmlData></pkg:part>`
            + `<pkg:part pkg:name="/word/document.xml"><pkg:xmlData><w:document xmlns:w="${W}"><w:body>`
            + `<w:p><w:r><w:t>See </w:t></w:r><w:hyperlink xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId7"><w:r><w:t>${url}</w:t></w:r></w:hyperlink><w:r><w:t>.</w:t></w:r></w:p>`
            + '</w:body></w:document></pkg:xmlData></pkg:part>'
            + '<pkg:part pkg:name="/word/_rels/document.xml.rels"><pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + `<Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${url}" TargetMode="External"/>`
            + '</Relationships></pkg:xmlData></pkg:part>'
            + '</pkg:package>';

        const fullRoot = documentPartRoot(ooxml, { sliceParts: false });
        const slicedRoot = documentPartRoot(ooxml, { sliceParts: true, includeRelsIfHyperlink: true });
        expect(slicedRoot).not.toBeNull();
        expect(slicedRoot.textContent).toBe(fullRoot.textContent);

        const state = revisionTextState(ooxml, { paragraph: true, singleParagraphContent: true });
        expect(state.text).toBe(`See ${url}.`);
        expect(state.inlineFingerprint).toContain(url);
        expect(state.protectedSpans).toEqual([{ start: 4, end: 4 + url.length }]);
    });

    test('semantic diff coalescing cuts hunks while keeping whitespace-only edits surgical', () => {
        const zhBefore = '本研究提出了一种基于深度学习的新型多模态融合框架，旨在解决现有方法在复杂场景下泛化能力不足的问题。通过引入自适应注意力机制和跨模态对比学习策略，该方法能够有效提取不同模态之间的互补特征。';
        const zhAfter = '本文构建了一种面向复杂场景的深度多模态融合架构，以克服传统方法泛化性能受限的瓶颈。借助自适应注意力机制与跨模态对比学习策略，所提架构可充分挖掘多源模态间的互补信息。';
        const rawHunks = textEditHunks(zhBefore, zhAfter, []);
        const cleanedOps = computeCharEdits(zhBefore, zhAfter);
        const cleanedHunks = textEditHunks(zhBefore, zhAfter, [], () => cleanedOps);
        expect(cleanedHunks.length).toBeLessThan(rawHunks.length);
        expect(cleanedHunks.length).toBeLessThanOrEqual(8);

        // Whitespace-only CJK edit stays surgical (does not delete/reinsert '乙').
        const wsOps = computeCharEdits('甲  乙  丙', '甲 乙 丙');
        const deletedWs = wsOps.filter(([op]) => op === -1).map(([, text]) => text);
        expect(deletedWs).toEqual([' ', ' ']);

        // Word-mode coalesces space-separated adjacent word replacements without touching kept words.
        const enDiffs = computeDiff(
            'The investigation demonstrated substantial improvement in reproducibility.',
            'The analysis showed considerable gains in reliability.'
        );
        const enHunks = textEditHunks(
            'The investigation demonstrated substantial improvement in reproducibility.',
            'The analysis showed considerable gains in reliability.',
            [],
            () => enDiffs
        );
        expect(enHunks).toHaveLength(2);
        expect(enDiffs.some(([op, text]) => op === 0 && text.includes(' in '))).toBe(true);
    });

    test('batched chunk apply catches mid-apply concurrent drift between write batches before mutating the drifted batch', async () => {
        // 12 paragraphs -> batch 1 writes paragraphs 12..5, batch 2 writes paragraphs 4..1.
        const before = Array.from({ length: 12 }, (_, i) => `Paragraph ${i + 1} has clear wording.`);
        const after = Array.from({ length: 12 }, (_, i) => `Paragraph ${i + 1} has precise wording.`);
        const w = multiParagraphWorld(before);
        const originalSync = w.context.sync.getMockImplementation();
        let injectedDrift = false;
        w.context.sync.mockImplementation(async () => {
            await originalSync();
            // After batch 1 finishes writing paragraph 12, simulate a concurrent user edit to paragraph 1.
            if (!injectedDrift && w.paras[11].visibleText() === after[11]) {
                injectedDrift = true;
                w.paras[0].atoms.push({ text: '!', type: 'plain', id: 99999 });
                w.paras[0].scope._span.end = w.paras[0].atoms.length;
            }
        });
        const chunk = {
            id: 'drift-sec',
            startIndex: 0,
            endIndex: before.length - 1,
            paragraphs: before.map((text) => ({ text })),
        };
        const result = await applyChunkResults(
            [{ chunkId: 'drift-sec', status: 'fulfilled', chunk, amendment: after.join('\n') }],
            new Map([['drift-sec', '_drift']]),
            { trackChangesEnabled: true, log: jest.fn() }
        );
        expect(result.amendmentsApplied).toBe(0);
        expect(result.partialChunkIds).toEqual(['drift-sec']);
        expect(result.errors[0]).toMatch(/Revision state changed/);
        // Paragraph 1 was never mutated by batch 2.
        expect(w.paras[0].visibleText()).toBe(`${before[0]}!`);
    });

    test('batched chunk apply protects equations and reports exact paragraph stage on post-write corruption', async () => {
        const math = {
            xml: '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>k</m:t></m:r></m:oMath>',
            native: '𝑘',
            text: '𝑘',
        };
        const before = ['First clear sentence.', 'Second clear 𝑘 result.', 'Third clear sentence.'];
        const after = ['First precise sentence.', 'Second precise 𝑘 result.', 'Third precise sentence.'];
        multiParagraphWorld(before, { equations: { 1: math } });
        const log = jest.fn((msg) => {
            if (msg.startsWith('Verified edits against native text')) {
                math.xml = math.xml.replace('<m:t>k', '<m:t>z');
            }
        });
        const chunk = {
            id: 'eq-sec',
            startIndex: 0,
            endIndex: 2,
            paragraphs: before.map((text) => ({ text })),
        };
        const result = await applyChunkResults(
            [{ chunkId: 'eq-sec', status: 'fulfilled', chunk, amendment: after.join('\n') }],
            new Map([['eq-sec', '_eq']]),
            { trackChangesEnabled: true, log }
        );
        expect(result.amendmentsApplied).toBe(0);
        expect(result.uncertainChunkIds).toEqual(['eq-sec']);
        expect(result.errors[0]).toMatch(/read-back differs.*paragraph 2: read-back/);
    });

    test('tryRevisionDiff reuses preflight plan in write pass without repeating searches', async () => {
        const w = multiParagraphWorld(['The old wording is clear.']);
        const scope = w.paras[0].scope;
        await tryRevisionDiff(w.context, scope, 'The old wording is clear.', 'The new wording is clear.', jest.fn(),
            { paragraph: true, nativeTargets: true, preflightOnly: true, diffGranularity: 'word' });
        const searchesAfterPreflight = w.stats.searches;
        const xmlAfterPreflight = w.stats.xmlReads;
        await tryRevisionDiff(w.context, scope, 'The old wording is clear.', 'The new wording is clear.', jest.fn(),
            { paragraph: true, nativeTargets: true, diffGranularity: 'word' });
        expect(w.paras[0].visibleText()).toBe('The new wording is clear.');
        expect(w.stats.searches).toBe(searchesAfterPreflight);
        // Only 1 baseline XML read in the write pass (no initial duplicate read, no candidate XML reads).
        expect(w.stats.xmlReads - xmlAfterPreflight).toBe(1);
    });

    test('watchSelection suppresses competing Word.run reads while paused and flushes once on resume', async () => {
        jest.useFakeTimers();
        let handler = null;
        global.Office = {
            EventType: { DocumentSelectionChanged: 'DocumentSelectionChanged' },
            context: {
                document: {
                    addHandlerAsync: jest.fn((_ev, fn) => { handler = fn; }),
                    removeHandlerAsync: jest.fn(),
                },
            },
        };
        const wordRun = jest.fn(async () => {});
        global.Word = { run: wordRun };

        const callback = jest.fn();
        suspendSelectionWatch();
        const unsubscribe = watchSelection(callback, { debounceMs: 50 });

        // Simulate multiple selection change events fired by Word mutations during Apply.
        handler();
        handler();
        jest.advanceTimersByTime(500);
        await Promise.resolve();
        expect(wordRun).not.toHaveBeenCalled();

        // Resuming schedules one deferred refresh.
        resumeSelectionWatch();
        jest.advanceTimersByTime(60);
        await Promise.resolve();
        expect(wordRun).toHaveBeenCalledTimes(1);

        unsubscribe();
    });
});
