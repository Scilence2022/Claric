/** @jest-environment jsdom */

jest.mock('../src/lib/word-diff/index.js', () => ({
  applyTokenMapStrategy: jest.fn(),
  applySentenceDiffStrategy: jest.fn(),
}));
jest.mock('../src/lib/word-diff/revision-diff.js', () => ({ tryRevisionDiff: jest.fn() }));

const { applyTokenMapStrategy, applySentenceDiffStrategy } = require('../src/lib/word-diff/index.js');
const { applyChunkResults, readChunkSnapshot } = require('../src/lib/reassembler.js');
const { RevisionSafetyError, MutationSafetyError } = require('../src/lib/word-revisions.js');
const { tryRevisionDiff } = require('../src/lib/word-diff/revision-diff.js');

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const escaped = (text) => text.replace(/&/g, '&amp;').replace(/</g, '&lt;');
const paragraphXml = (text) => `<w:document xmlns:w="${W}"><w:body><w:p><w:r><w:t>${escaped(text)}</w:t></w:r></w:p></w:body></w:document>`;

function nativeDocument(texts, contentOverrides = {}) {
  const states = texts.map((text) => ({ text }));
  const contentRanges = states.map((state, index) => ({
    get text() { return state.text; },
    load: jest.fn(),
    getOoxml: jest.fn(() => ({ value: paragraphXml(contentOverrides[index] ?? state.text) })),
    insertText: jest.fn(),
    state,
  }));
  const paragraphs = states.map((state, index) => ({
    get text() { return state.text; },
    load: jest.fn(),
    getOoxml: jest.fn(() => ({ value: paragraphXml(state.text) })),
    parentTableOrNullObject: { isNullObject: true, load: jest.fn() },
    getRange: jest.fn(() => contentRanges[index]),
    delete: jest.fn(),
    insertParagraph: jest.fn(),
  }));
  const range = {
    text: texts.join('\r'), isNullObject: false, load: jest.fn(),
    paragraphs: { items: paragraphs, load: jest.fn() },
    insertText: jest.fn(),
  };
  const context = { sync: jest.fn(async () => {}), document: {
    changeTrackingMode: 'Off',
    getBookmarkRangeOrNullObject: jest.fn(() => range),
  } };
  global.Word = {
    run: async (callback) => callback(context),
    ChangeTrackingMode: { trackAll: 'TrackAll', off: 'Off' },
    InsertLocation: { replace: 'Replace', before: 'Before', after: 'After' },
  };
  return { context, states, paragraphs, contentRanges, range };
}

const storedTexts = ['The first paragraph has clear wording.', 'The second paragraph has clear wording.'];
const amendedTexts = ['The first paragraph has precise wording.', 'The second paragraph has precise wording.'];

async function apply(log = jest.fn(), onChunkApplied = jest.fn()) {
  const chunk = { id: 'section', startIndex: 0, endIndex: 1,
    paragraphs: storedTexts.map((text) => ({ text })) };
  const result = await applyChunkResults([
    { chunkId: 'section', status: 'fulfilled', chunk, amendment: amendedTexts.join('\n') },
  ], new Map([['section', '_section']]), {
    trackChangesEnabled: true, lineDiffEnabled: false, log, onChunkApplied,
  });
  return { result, log, onChunkApplied };
}

beforeEach(() => {
  jest.resetAllMocks();
  applyTokenMapStrategy.mockImplementation(async (_context, range, _before, after) => { range.state.text = after; });
});
afterEach(() => { delete global.Word; });

function sectionFixtures(ids = ['head', 'tail']) {
  const sections = ids.map((id, index) => {
    const source = storedTexts.map((text) => `${id}: ${text}`);
    const document = nativeDocument(source);
    document.range.insertComment = jest.fn();
    return { id, document, result: { chunkId: id, status: 'fulfilled',
      amendment: source.map((text) => text.replace('clear', 'precise')).join('\n'), comment: 'Review note.',
      chunk: { id, startIndex: index * 2, endIndex: index * 2 + 1, paragraphs: source.map((text) => ({ text })) } } };
  });
  const context = sections.at(-1).document.context;
  context.document.getBookmarkRangeOrNullObject.mockImplementation((name) => sections.find(({ id }) => `_${id}` === name).document.range);
  global.Word.run = jest.fn(async (callback) => callback(context));
  return { sections, context, results: sections.map(({ result }) => result), bookmarks: new Map(ids.map((id) => [id, `_${id}`])) };
}

test('post-apply maintenance is awaited between sections and cannot reclassify a verified write on failure', async () => {
  const { context, results, bookmarks } = sectionFixtures();
  let finish;
  let started;
  const entered = new Promise((resolve) => { started = resolve; });
  const held = new Promise((resolve) => { finish = resolve; });
  const log = jest.fn();
  const onChunkApplied = jest.fn(async (id) => {
    // The editing Word.run has restored the document's tracking mode.
    expect(context.document.changeTrackingMode).toBe('Off');
    if (id === 'tail') { started(); await held; throw new Error('Cleanup unavailable'); }
  });
  const pending = applyChunkResults(results, bookmarks, { log, onChunkApplied });
  await entered;
  expect(applyTokenMapStrategy).toHaveBeenCalledTimes(2);
  expect(context.document.getBookmarkRangeOrNullObject.mock.calls.map(([name]) => name)).toEqual(['_tail']);
  finish();
  const result = await pending;
  expect(result).toMatchObject({ appliedChunkIds: ['tail', 'head'], failedChunkIds: [], errors: [], amendmentsApplied: 2 });
  expect(log).toHaveBeenCalledWith(expect.stringContaining('post-apply notification failed'), 'warning');
});

test('an unverified partial write is isolated; earlier sections and their comments still apply', async () => {
  const { sections, context, results, bookmarks } = sectionFixtures();
  applyTokenMapStrategy.mockImplementation(async (_ctx, range, _before, after) => {
    range.state.text = after;
    if (range === sections[1].document.contentRanges[0]) {
      range.state.text = 'Unexpected read-back.';
      throw new MutationSafetyError(new Error('Read-back differs.'));
    }
  });
  const onChunkApplied = jest.fn();
  const onProgress = jest.fn();
  const result = await applyChunkResults(results, bookmarks, { log: jest.fn(), onChunkApplied, onProgress });
  expect(result).toMatchObject({ halted: false, interrupted: false, attemptedChunkIds: ['tail', 'head'],
    amendmentsApplied: 1, appliedChunkIds: ['head'], partialChunkIds: ['tail'],
    uncertainChunkIds: ['tail'], skippedChunkIds: [], commentsInserted: 1 });
  expect(applyTokenMapStrategy).toHaveBeenCalledTimes(4);
  expect(context.document.getBookmarkRangeOrNullObject.mock.calls.map(([name]) => name)).toEqual(['_tail', '_head', '_head']);
  expect(sections[0].document.states.map(({ text }) => text).join('\n')).toBe(results[0].amendment);
  expect(sections[1].document.range.insertComment).not.toHaveBeenCalled();
  expect(sections[0].document.range.insertComment).toHaveBeenCalledTimes(1);
  expect(onChunkApplied).toHaveBeenCalledWith('head', { applied: true, noChange: false });
  expect(onProgress).toHaveBeenCalledWith({ chunkId: 'head', stage: 'bookmark and source read', appliedParagraphs: 0 });
  expect(onProgress).toHaveBeenCalledWith({ chunkId: 'head', stage: 'paragraph 1: read-back', appliedParagraphs: 2 });
});

test.each(['drift', 'missing source', 'missing bookmark', 'missing paragraph evidence'])('continuation rejects %s in one section and still checks the next', async (failure) => {
  const { sections, results, bookmarks } = sectionFixtures(['head', 'middle', 'tail']);
  if (failure === 'drift') sections[1].document.states[0].text = 'Edited since staging.';
  if (failure === 'missing source') delete results[1].chunk.paragraphs;
  if (failure === 'missing bookmark') sections[1].document.range.isNullObject = true;
  if (failure === 'missing paragraph evidence') delete sections[1].document.range.paragraphs;
  applyTokenMapStrategy.mockRejectedValueOnce(new MutationSafetyError(new Error('Unverified write.')));
  const result = await applyChunkResults(results, bookmarks, { log: jest.fn() });
  expect(result).toMatchObject({ attemptedChunkIds: ['tail', 'middle', 'head'], failedChunkIds: ['tail', 'middle'],
    appliedChunkIds: ['head'], uncertainChunkIds: ['tail'], halted: false });
  expect(applyTokenMapStrategy).toHaveBeenCalledTimes(3);
  expect(sections[1].document.range.insertComment).not.toHaveBeenCalled();
});

test('user cancellation still stops between sections after an unverified write', async () => {
  const { results, bookmarks } = sectionFixtures();
  const controller = new AbortController();
  applyTokenMapStrategy.mockRejectedValueOnce(new MutationSafetyError(new Error('Unverified write.')));
  const result = await applyChunkResults(results, bookmarks, { signal: controller.signal,
    onChunkApplied: () => controller.abort() });
  expect(result).toMatchObject({ attemptedChunkIds: ['tail'], interrupted: true, commentsInserted: 0 });
  expect(applyTokenMapStrategy).toHaveBeenCalledTimes(1);
});

test('recovery snapshots read current text and revision evidence only within the failed bookmark', async () => {
  const { sections, results } = sectionFixtures();
  sections[1].document.states[0].text = 'Current partially applied paragraph.';
  const snapshot = await readChunkSnapshot(results[1].chunk, '_tail');
  expect(snapshot.paragraphs[0].text).toBe('Current partially applied paragraph.');
  expect(snapshot.paragraphs[0].revisionFingerprint).toBeDefined();
  expect(results[1].chunk.paragraphs[0].text).toContain('tail:');
  sections[1].document.range.paragraphs.items.pop();
  await expect(readChunkSnapshot(results[1].chunk, '_tail')).rejects.toThrow('boundaries changed');
  sections[1].document.range.isNullObject = true;
  await expect(readChunkSnapshot(results[1].chunk, '_tail')).rejects.toThrow('no longer be located');
});

test('apply-time re-anchoring and changed-content reads bound full OOXML exports to 24 per sync', async () => {
  const source = Array.from({ length: 50 }, (_, index) => `The original paragraph number ${index} has clear wording.`);
  const amended = source.map((text) => text.replace('clear', 'precise'));
  const document = nativeDocument(source);
  let pending = 0;
  let largest = 0;
  for (const range of [...document.paragraphs, ...document.contentRanges]) {
    const getXml = range.getOoxml.getMockImplementation();
    range.getOoxml.mockImplementation(() => { pending++; return getXml(); });
  }
  document.context.sync.mockImplementation(async () => { largest = Math.max(largest, pending); pending = 0; });
  const result = await applyChunkResults([{ chunkId: 'section', status: 'fulfilled', amendment: amended.join('\n'),
    chunk: { id: 'section', paragraphs: source.map((text) => ({ text })) } }], new Map([['section', '_section']]),
  { trackChangesEnabled: true, log: jest.fn() });
  expect(result.amendmentsApplied).toBe(1);
  expect(largest).toBeLessThanOrEqual(24);
  expect(largest).toBe(24);
});

test('model blank separator lines never cause structural paragraph writes', async () => {
  const document = nativeDocument(storedTexts);
  const result = await applyChunkResults([{ chunkId: 'section', status: 'fulfilled', amendment: amendedTexts.join('\n\n\n'),
    chunk: { id: 'section', paragraphs: storedTexts.map((text) => ({ text })) } }], new Map([['section', '_section']]),
  { trackChangesEnabled: true, log: jest.fn() });
  expect(result.amendmentsApplied).toBe(1);
  for (const paragraph of document.paragraphs) {
    expect(paragraph.insertParagraph).not.toHaveBeenCalled();
    expect(paragraph.delete).not.toHaveBeenCalled();
  }
});

test('native content mismatch in the first paragraph prevents writes to the tail of the section', async () => {
  const document = nativeDocument(storedTexts, { 0: 'A different native content baseline.' });
  const { result, onChunkApplied } = await apply();

  expect(result).toMatchObject({ amendmentsApplied: 0, appliedParagraphs: 0,
    appliedChunkIds: [], attemptedChunkIds: ['section'], failedChunkIds: ['section'],
    partialChunkIds: [], uncertainChunkIds: [] });
  expect(result.errors[0]).toMatch(/Paragraph 1: native content differs/);
  expect(applyTokenMapStrategy).not.toHaveBeenCalled();
  expect(document.states.map((state) => state.text)).toEqual(storedTexts);
  expect(document.contentRanges.every((range) => !range.insertText.mock.calls.length)).toBe(true);
  expect(document.range.insertText).not.toHaveBeenCalled();
  expect(onChunkApplied).toHaveBeenCalledWith('section', { applied: false, error: true, partial: false, uncertain: false });
});

test.each([
  { lineDiffEnabled: false, whitespaceOnly: false, granularity: 'word' },
  { lineDiffEnabled: true, whitespaceOnly: false, granularity: 'sentence' },
  { lineDiffEnabled: true, whitespaceOnly: true, granularity: 'character' },
])('paragraph preflight uses the same $granularity plan as its write strategy', async ({ lineDiffEnabled, whitespaceOnly, granularity }) => {
  const before = whitespaceOnly ? 'Original  text.' : 'Original text.';
  const after = whitespaceOnly ? 'Original text.' : 'Changed text.';
  nativeDocument([before]);
  tryRevisionDiff.mockRejectedValueOnce(new RevisionSafetyError('Stop after capturing preflight.'));
  await applyChunkResults([{ chunkId: 'section', status: 'fulfilled', whitespaceOnly, amendment: after,
    chunk: { id: 'section', startIndex: 0, endIndex: 0, paragraphs: [{ text: before }] } }],
  new Map([['section', '_section']]), { lineDiffEnabled });
  expect(tryRevisionDiff).toHaveBeenCalledWith(expect.anything(), expect.anything(), before, after, expect.any(Function),
    expect.objectContaining({ preflightOnly: true, nativeTargets: true, diffGranularity: granularity }));
  expect(applyTokenMapStrategy).not.toHaveBeenCalled();
  expect(applySentenceDiffStrategy).not.toHaveBeenCalled();
});

test('unlocatable existing revisions fail preflight before any paragraph is written', async () => {
  const document = nativeDocument(storedTexts);
  const revisedXml = () => ({ value: paragraphXml(storedTexts[0]).replace('<w:r>', '<w:ins><w:r>').replace('</w:r>', '</w:r></w:ins>') });
  document.paragraphs[0].getOoxml.mockImplementation(revisedXml);
  document.contentRanges[0].getOoxml.mockImplementation(revisedXml);
  tryRevisionDiff.mockRejectedValueOnce(new RevisionSafetyError('Unverified visible revision target.'));
  const { result } = await apply();
  expect(tryRevisionDiff).toHaveBeenCalledWith(document.context, document.contentRanges[0], storedTexts[0], amendedTexts[0],
    expect.any(Function), { trackChanges: false, paragraph: true, preflightOnly: true, nativeTargets: true, diffGranularity: 'word' });
  expect(result).toMatchObject({ amendmentsApplied: 0, appliedParagraphs: 0, partialChunkIds: [], uncertainChunkIds: [] });
  expect(result.errors[0]).toMatch(/Unverified visible revision target/);
  expect(applyTokenMapStrategy).not.toHaveBeenCalled();
  expect(document.states.map((state) => state.text)).toEqual(storedTexts);
});

test('a later baseline failure reports already verified paragraph edits without retrying the whole range', async () => {
  const document = nativeDocument(storedTexts);
  applyTokenMapStrategy.mockImplementationOnce(async (_context, range, _before, after) => { range.state.text = after; })
    .mockRejectedValueOnce(new RevisionSafetyError('The remaining paragraph baseline changed.'));
  const { result, log, onChunkApplied } = await apply();

  expect(result).toMatchObject({ amendmentsApplied: 0, appliedParagraphs: 1,
    appliedChunkIds: [], attemptedChunkIds: ['section'], failedChunkIds: ['section'],
    partialChunkIds: ['section'], uncertainChunkIds: [] });
  expect(document.states.map((state) => state.text)).toEqual([storedTexts[0], amendedTexts[1]]);
  expect(applyTokenMapStrategy).toHaveBeenCalledTimes(2);
  expect(applySentenceDiffStrategy).not.toHaveBeenCalled();
  expect(document.range.insertText).not.toHaveBeenCalled();
  for (const range of document.contentRanges) expect(range.insertText).not.toHaveBeenCalled();
  expect(log).toHaveBeenCalledWith(expect.stringContaining('1 paragraph edit(s) already applied'), 'error');
  expect(onChunkApplied).toHaveBeenCalledWith('section', { applied: false, error: true, partial: true, uncertain: false });
  expect(document.context.document.changeTrackingMode).toBe('Off');
});

test('an unverified strategy write is reported separately from confirmed paragraph edits and never falls back', async () => {
  const document = nativeDocument(storedTexts);
  applyTokenMapStrategy.mockRejectedValueOnce(new MutationSafetyError(new Error('Host write timed out.')));
  const { result, log, onChunkApplied } = await apply();

  expect(result).toMatchObject({ amendmentsApplied: 0, appliedParagraphs: 0,
    appliedChunkIds: [], attemptedChunkIds: ['section'], failedChunkIds: ['section'],
    partialChunkIds: [], uncertainChunkIds: ['section'] });
  expect(applyTokenMapStrategy).toHaveBeenCalledTimes(1);
  expect(document.range.insertText).not.toHaveBeenCalled();
  for (const range of document.contentRanges) expect(range.insertText).not.toHaveBeenCalled();
  expect(log).toHaveBeenCalledWith(expect.stringContaining('writes could not be verified'), 'error');
  expect(onChunkApplied).toHaveBeenCalledWith('section', { applied: false, error: true, partial: false, uncertain: true });
  expect(document.context.document.changeTrackingMode).toBe('Off');
});

function failTrackingRestoration(context, previousMode = 'Off') {
  let mode = previousMode;
  let enteredTracking = false;
  let restoring = false;
  Object.defineProperty(context.document, 'changeTrackingMode', {
    configurable: true,
    get: () => mode,
    set: (value) => {
      if (value === 'TrackAll') enteredTracking = true;
      restoring = enteredTracking && value === previousMode;
      mode = value;
    },
  });
  context.sync.mockImplementation(async () => {
    if (restoring) throw new Error('Tracking restoration failed after committed edits.');
  });
}

function fallbackDocument(previousMode = 'Off') {
  const state = { text: 'Original fallback paragraph.' };
  const range = { state, text: state.text, isNullObject: false, load: jest.fn(),
    getOoxml: jest.fn(() => ({ value: paragraphXml(state.text) })), insertText: jest.fn() };
  const context = { sync: jest.fn(async () => {}), document: {
    changeTrackingMode: previousMode, getBookmarkRangeOrNullObject: jest.fn(() => range),
  } };
  global.Word = { run: async (callback) => callback(context),
    ChangeTrackingMode: { trackAll: 'TrackAll', off: 'Off' }, InsertLocation: { replace: 'Replace' } };
  return { context, range, state };
}

test('structural edits committed before tracking restoration fails remain reported as uncertain writes', async () => {
  const document = nativeDocument(storedTexts);
  failTrackingRestoration(document.context);
  const onChunkApplied = jest.fn();
  const result = await applyChunkResults([{ chunkId: 'section', status: 'fulfilled', amendment: storedTexts[0],
    chunk: { id: 'section', paragraphs: storedTexts.map((text) => ({ text })) } }],
  new Map([['section', '_section']]), { trackChangesEnabled: true, lineDiffEnabled: false, log: jest.fn(), onChunkApplied });

  expect(document.paragraphs[1].delete).toHaveBeenCalledTimes(1);
  expect(applyTokenMapStrategy).not.toHaveBeenCalled();
  expect(result).toMatchObject({ amendmentsApplied: 0, appliedParagraphs: 0, failedChunkIds: ['section'],
    appliedChunkIds: [], partialChunkIds: [], uncertainChunkIds: ['section'] });
  expect(result.errors[0]).toContain('Tracking restoration failed');
  expect(onChunkApplied).toHaveBeenCalledWith('section', { applied: false, error: true, partial: false, uncertain: true });
});

test('a successful fallback write followed by tracking restoration failure is never reported as untouched', async () => {
  const document = fallbackDocument();
  failTrackingRestoration(document.context);
  const result = await applyChunkResults([{ chunkId: 'section', status: 'fulfilled',
    amendment: 'Revised fallback paragraph.', chunk: { id: 'section' } }],
  new Map([['section', '_section']]), { trackChangesEnabled: true, lineDiffEnabled: false, log: jest.fn() });

  expect(applyTokenMapStrategy).toHaveBeenCalledWith(document.context, document.range,
    'Original fallback paragraph.', 'Revised fallback paragraph.', expect.any(Function), { trackChanges: false });
  expect(document.state.text).toBe('Revised fallback paragraph.');
  expect(result).toMatchObject({ amendmentsApplied: 0, appliedParagraphs: 0, appliedChunkIds: [],
    attemptedChunkIds: ['section'], failedChunkIds: ['section'], partialChunkIds: [], uncertainChunkIds: ['section'] });
});

test('fallback revision-read failure while Stop is pressed restores the original tracking mode before returning', async () => {
  const document = fallbackDocument('TrackMine');
  const controller = new AbortController();
  document.range.getOoxml.mockImplementation(() => {
    controller.abort();
    return { value: '<unreadable />' };
  });
  const result = await applyChunkResults([{ chunkId: 'section', status: 'fulfilled',
    amendment: 'Revised fallback paragraph.', chunk: { id: 'section' } }],
  new Map([['section', '_section']]), {
    trackChangesEnabled: true, lineDiffEnabled: false, log: jest.fn(), signal: controller.signal,
  });

  expect(controller.signal.aborted).toBe(true);
  expect(applyTokenMapStrategy).not.toHaveBeenCalled();
  expect(document.context.document.changeTrackingMode).toBe('TrackMine');
  expect(result).toMatchObject({ amendmentsApplied: 0, appliedChunkIds: [], failedChunkIds: ['section'],
    partialChunkIds: [], uncertainChunkIds: [] });
});

test('paragraph edits restore an existing caller tracking mode even when app tracking is disabled', async () => {
  const document = nativeDocument(storedTexts);
  document.context.document.changeTrackingMode = 'TrackMine';
  const result = await applyChunkResults([{ chunkId: 'section', status: 'fulfilled', amendment: amendedTexts.join('\n'),
    chunk: { id: 'section', paragraphs: storedTexts.map((text) => ({ text })) } }],
  new Map([['section', '_section']]), { trackChangesEnabled: false, lineDiffEnabled: false, log: jest.fn() });

  expect(result.amendmentsApplied).toBe(1);
  expect(document.context.document.changeTrackingMode).toBe('TrackMine');
});

test.each(['paragraph', 'fallback'])('%s application loads the native tracking property before reading it', async (kind) => {
  const document = kind === 'paragraph' ? nativeDocument(storedTexts) : fallbackDocument('TrackMine');
  let loaded = false;
  let queued = false;
  let mode = 'TrackMine';
  document.context.document.load = jest.fn((property) => { if (property === 'changeTrackingMode') queued = true; });
  document.context.sync.mockImplementation(async () => { if (queued) loaded = true; });
  Object.defineProperty(document.context.document, 'changeTrackingMode', {
    configurable: true,
    get: () => {
      if (!loaded) throw new Error('PropertyNotLoaded: changeTrackingMode');
      return mode;
    },
    set: (value) => { mode = value; },
  });
  const result = await applyChunkResults([{ chunkId: 'section', status: 'fulfilled',
    amendment: kind === 'paragraph' ? amendedTexts.join('\n') : 'Revised fallback paragraph.',
    chunk: { id: 'section', ...(kind === 'paragraph' ? { paragraphs: storedTexts.map((text) => ({ text })) } : {}) } }],
  new Map([['section', '_section']]), { trackChangesEnabled: true, lineDiffEnabled: false, log: jest.fn() });

  expect(result.errors).toEqual([]);
  expect(result.amendmentsApplied).toBe(1);
  expect(document.context.document.load).toHaveBeenCalledWith('changeTrackingMode');
  expect(document.context.document.changeTrackingMode).toBe('TrackMine');
});

test.each(['paragraph', 'fallback'])('%s application refuses writes when the host cannot enable requested tracked changes', async (kind) => {
  const document = kind === 'paragraph' ? nativeDocument(storedTexts) : fallbackDocument();
  delete global.Word.ChangeTrackingMode;
  const result = await applyChunkResults([{ chunkId: 'section', status: 'fulfilled',
    amendment: kind === 'paragraph' ? amendedTexts.join('\n') : 'Revised fallback paragraph.',
    chunk: { id: 'section', ...(kind === 'paragraph' ? { paragraphs: storedTexts.map((text) => ({ text })) } : {}) } }],
  new Map([['section', '_section']]), { trackChangesEnabled: true, lineDiffEnabled: false, log: jest.fn() });

  expect(result).toMatchObject({ amendmentsApplied: 0, appliedChunkIds: [], failedChunkIds: ['section'],
    partialChunkIds: [], uncertainChunkIds: [] });
  expect(result.errors[0]).toContain('cannot enable tracked changes');
  expect(applyTokenMapStrategy).not.toHaveBeenCalled();
  expect(document.range.insertText).not.toHaveBeenCalled();
});

test.each([false, true])('the amendment comment pass restores caller tracking mode even after comment failure=%s', async (commentFails) => {
  const document = nativeDocument(storedTexts);
  document.context.document.changeTrackingMode = 'TrackMine';
  document.range.insertComment = jest.fn(() => {
    expect(document.context.document.changeTrackingMode).toBe('Off');
    if (commentFails) throw new Error('Host comment insertion failed.');
  });
  const result = await applyChunkResults([{ chunkId: 'section', status: 'fulfilled', amendment: amendedTexts.join('\n'),
    comment: 'Review the revised wording.', chunk: { id: 'section', paragraphs: storedTexts.map((text) => ({ text })) } }],
  new Map([['section', '_section']]), { trackChangesEnabled: true, lineDiffEnabled: false, log: jest.fn() });

  expect(result.amendmentsApplied).toBe(1);
  expect(result.commentsInserted).toBe(commentFails ? 0 : 1);
  expect(document.range.insertComment).toHaveBeenCalledTimes(1);
  expect(document.context.document.changeTrackingMode).toBe('TrackMine');
});

test.each(['structural', 'fallback'])('%s application confirms tracking before queuing any text mutations', async (kind) => {
  const document = kind === 'structural' ? nativeDocument(storedTexts) : fallbackDocument();
  document.context.sync.mockImplementation(async () => {
    if (document.context.document.changeTrackingMode === 'TrackAll') throw new Error('Tracking mode rejected.');
  });
  const result = await applyChunkResults([{ chunkId: 'section', status: 'fulfilled',
    amendment: 'An entirely unrelated substitute paragraph.',
    chunk: { id: 'section', ...(kind === 'structural' ? { paragraphs: storedTexts.map((text) => ({ text })) } : {}) } }],
  new Map([['section', '_section']]), { trackChangesEnabled: true, lineDiffEnabled: false, log: jest.fn() });

  expect(result).toMatchObject({ amendmentsApplied: 0, partialChunkIds: [], uncertainChunkIds: [] });
  expect(result.errors[0]).toContain('Could not set Word\'s revision mode');
  expect(applyTokenMapStrategy).not.toHaveBeenCalled();
  expect(document.range.insertText).not.toHaveBeenCalled();
  for (const paragraph of document.paragraphs || []) {
    expect(paragraph.delete).not.toHaveBeenCalled();
    expect(paragraph.insertParagraph).not.toHaveBeenCalled();
  }
  expect(document.context.document.changeTrackingMode).toBe('Off');
});

test('a multi-paragraph section never falls back to a whole-range rewrite that would delete blank spacers', async () => {
  // Blank spacer between the two stored paragraphs: present in Word, absent
  // from the amendment (the parser skips it).
  const document = nativeDocument([storedTexts[0], '', storedTexts[1]]);
  document.contentRanges[2].getOoxml.mockImplementation(() => { throw new Error('GeneralException'); });
  const { result, log, onChunkApplied } = await apply();

  expect(result).toMatchObject({ amendmentsApplied: 0, appliedParagraphs: 0, appliedChunkIds: [],
    failedChunkIds: ['section'], partialChunkIds: [], uncertainChunkIds: [] });
  expect(result.errors[0]).toMatch(/GeneralException.*multi-paragraph section cannot fall back/);
  expect(applyTokenMapStrategy).not.toHaveBeenCalled();
  expect(applySentenceDiffStrategy).not.toHaveBeenCalled();
  expect(document.range.insertText).not.toHaveBeenCalled();
  expect(document.states.map((state) => state.text)).toEqual([storedTexts[0], '', storedTexts[1]]);
  expect(log).not.toHaveBeenCalledWith(expect.stringContaining('falling back to range-level'), 'warning');
  expect(onChunkApplied).toHaveBeenCalledWith('section', { applied: false, error: true, partial: false, uncertain: false });
  expect(document.context.document.changeTrackingMode).toBe('Off');
});

test('a range without a paragraph collection refuses the fallback when its text spans paragraphs', async () => {
  const document = fallbackDocument('TrackMine');
  document.range.getOoxml.mockImplementation(() => ({ value: `<w:document xmlns:w="${W}"><w:body>`
    + '<w:p><w:r><w:t>First paragraph.</w:t></w:r></w:p><w:p/><w:p><w:r><w:t>Second paragraph.</w:t></w:r></w:p>'
    + '</w:body></w:document>' }));
  const result = await applyChunkResults([{ chunkId: 'section', status: 'fulfilled',
    amendment: 'First paragraph.\nSecond paragraph, revised.', chunk: { id: 'section' } }],
  new Map([['section', '_section']]), { trackChangesEnabled: true, lineDiffEnabled: false, log: jest.fn() });

  expect(result).toMatchObject({ amendmentsApplied: 0, failedChunkIds: ['section'], partialChunkIds: [], uncertainChunkIds: [] });
  expect(result.errors[0]).toContain('multi-paragraph section cannot fall back');
  expect(applyTokenMapStrategy).not.toHaveBeenCalled();
  expect(document.range.insertText).not.toHaveBeenCalled();
  expect(document.context.document.changeTrackingMode).toBe('TrackMine');
});

test('a pre-1.4 host refuses tracked writes even though office.js defines the tracking enum', async () => {
  const document = nativeDocument(storedTexts);
  global.Office = { context: { requirements: { isSetSupported: (name, version) => version !== '1.4' } } };
  try {
    const { result } = await apply();
    expect(result).toMatchObject({ amendmentsApplied: 0, failedChunkIds: ['section'], uncertainChunkIds: [] });
    expect(result.errors[0]).toContain('cannot enable tracked changes');
    expect(applyTokenMapStrategy).not.toHaveBeenCalled();
    expect(document.states.map((state) => state.text)).toEqual(storedTexts);
  } finally {
    delete global.Office;
  }
});

test('re-anchoring logs structural difference when text matches but OOXML fingerprint changed', async () => {
  nativeDocument(['Table 3. Caption.']);
  const log = jest.fn();
  const result = await applyChunkResults(
    [{ chunkId: 'chunk-7', status: 'fulfilled', amendment: 'Table 3. Updated caption.',
      chunk: { id: 'chunk-7', paragraphs: [{ text: 'Table 3. Caption.', revisionFingerprint: '["stale-structure"]' }] } }],
    new Map([['chunk-7', '_section']]),
    { trackChangesEnabled: true, log, chunkRevisionFingerprints: new Map([['chunk-7', ['["stale-structure"]']]]) }
  );
  expect(result).toMatchObject({ amendmentsApplied: 0, failedChunkIds: ['chunk-7'] });
  expect(log).toHaveBeenCalledWith(expect.stringMatching(/text matched at paragraphs 1-1.*structure changed/), 'warning');
  expect(applyTokenMapStrategy).not.toHaveBeenCalled();
});

test('re-anchoring tolerates Word-updated placeholder metadata when text and formatting are unchanged', async () => {
  const source = ['Protected reference.', 'Table 3. Caption.'];
  const document = nativeDocument(source);
  const withPlaceholder = (value) => paragraphXml(source[0])
    .replace('<w:r>', `<w:sdt><w:sdtPr><w:placeholder><w:docPart w:val="${value}"/></w:placeholder></w:sdtPr><w:sdtContent><w:r>`)
    .replace('</w:r>', '</w:r></w:sdtContent></w:sdt>');
  const { rangeStructureFingerprint } = require('../src/lib/ooxml-fingerprint.js');
  const stagedFingerprints = [rangeStructureFingerprint(withPlaceholder('Placeholder-1')),
    rangeStructureFingerprint(paragraphXml(source[1]))];
  const currentXml = withPlaceholder('Placeholder-2');
  document.paragraphs[0].getOoxml.mockReturnValue({ value: currentXml });
  document.contentRanges[0].getOoxml.mockReturnValue({ value: currentXml });

  const result = await applyChunkResults(
    [{ chunkId: 'section', status: 'fulfilled', amendment: 'Protected reference.\nTable 3. Updated caption.',
      chunk: { id: 'section', paragraphs: source.map((text, index) => ({ text, revisionFingerprint: stagedFingerprints[index] })) } }],
    new Map([['section', '_section']]),
    { trackChangesEnabled: true, log: jest.fn(), chunkRevisionFingerprints: new Map([['section', stagedFingerprints]]) }
  );

  expect(result).toMatchObject({ amendmentsApplied: 1, failedChunkIds: [], errors: [] });
  expect(document.states.map((state) => state.text)).toEqual(['Protected reference.', 'Table 3. Updated caption.']);
  expect(applyTokenMapStrategy).toHaveBeenCalledTimes(1);
});

test('inline content-control paragraphs allow surrounding prose edits while block content controls stay read-only', async () => {
  const source = ['DNA offers density1–8.', 'Table 3. Caption.'];
  const document = nativeDocument(source);
  const inlineControl = (value, prefix) => `<w:document xmlns:w="${W}"><w:body><w:p><w:r><w:t>${escaped(prefix)}</w:t></w:r>`
    + `<w:sdt><w:sdtPr><w:placeholder><w:docPart w:val="${value}"/></w:placeholder></w:sdtPr>`
    + '<w:sdtContent><w:r><w:t>1–8</w:t></w:r></w:sdtContent></w:sdt>'
    + '<w:r><w:t>.</w:t></w:r></w:p></w:body></w:document>';
  const { rangeStructureFingerprint } = require('../src/lib/ooxml-fingerprint.js');
  const stagedFingerprints = [rangeStructureFingerprint(inlineControl('Placeholder-1', 'DNA offers density')),
    rangeStructureFingerprint(paragraphXml(source[1]))];
  let xmlVersion = 2;
  const liveInlineXml = () => ({ value: inlineControl(`Placeholder-${xmlVersion++}`, document.states[0].text.replace(/1–8\.$/, '')) });
  document.paragraphs[0].getOoxml.mockImplementation(liveInlineXml);
  document.contentRanges[0].getOoxml.mockImplementation(liveInlineXml);

  const result = await applyChunkResults(
    [{ chunkId: 'section', status: 'fulfilled', amendment: 'DNA provides density1–8.\nTable 3. Updated caption.',
      chunk: { id: 'section', paragraphs: source.map((text, index) => ({ text, revisionFingerprint: stagedFingerprints[index] })) } }],
    new Map([['section', '_section']]),
    { trackChangesEnabled: true, log: jest.fn(), chunkRevisionFingerprints: new Map([['section', stagedFingerprints]]) }
  );

  expect(result).toMatchObject({ amendmentsApplied: 1, failedChunkIds: [], errors: [] });
  expect(document.states.map((state) => state.text)).toEqual(['DNA provides density1–8.', 'Table 3. Updated caption.']);
  expect(applyTokenMapStrategy).toHaveBeenCalledTimes(2);

  // A block-level SDT wrapping the whole paragraph must still block edits.
  applyTokenMapStrategy.mockClear();
  const blockDoc = nativeDocument(['Protected block.']);
  const blockXml = `<w:document xmlns:w="${W}"><w:body><w:sdt><w:sdtPr><w:id w:val="1"/></w:sdtPr>`
    + '<w:sdtContent><w:p><w:r><w:t>Protected block.</w:t></w:r></w:p></w:sdtContent></w:sdt></w:body></w:document>';
  const blockFp = rangeStructureFingerprint(blockXml);
  blockDoc.paragraphs[0].getOoxml.mockReturnValue({ value: blockXml });
  blockDoc.contentRanges[0].getOoxml.mockReturnValue({ value: blockXml });
  const blocked = await applyChunkResults(
    [{ chunkId: 'block', status: 'fulfilled', amendment: 'Changed block.',
      chunk: { id: 'block', paragraphs: [{ text: 'Protected block.', revisionFingerprint: blockFp }] } }],
    new Map([['block', '_block']]),
    { trackChangesEnabled: true, log: jest.fn(), chunkRevisionFingerprints: new Map([['block', [blockFp]]]) }
  );
  expect(blocked).toMatchObject({ amendmentsApplied: 0, failedChunkIds: ['block'] });
  expect(blocked.errors[0]).toMatch(/protected objects cannot be safely edited.*block-sdt/);
  expect(applyTokenMapStrategy).not.toHaveBeenCalled();
});

test('multi-paragraph chunk skips an uneditable protected paragraph, records diagnostics, and applies remaining editable paragraphs', async () => {
  const { getNativeTextDiagnostics } = require('../src/lib/native-text-diagnostics.js');
  const { rangeStructureFingerprint } = require('../src/lib/ooxml-fingerprint.js');
  const source = ['First editable paragraph.', 'Paragraph with drawing anchor.', 'Third editable paragraph.'];
  const document = nativeDocument(source);
  const protectedXml = `<w:document xmlns:w="${W}"><w:body><w:p><w:r><w:t>${source[1]}</w:t></w:r><w:r><w:drawing/></w:r></w:p></w:body></w:document>`;
  document.paragraphs[1].getOoxml.mockReturnValue({ value: protectedXml });
  document.contentRanges[1].getOoxml.mockReturnValue({ value: protectedXml });
  const stagedFingerprints = [
    rangeStructureFingerprint(paragraphXml(source[0])),
    rangeStructureFingerprint(protectedXml),
    rangeStructureFingerprint(paragraphXml(source[2])),
  ];
  const log = jest.fn();
  const onChunkApplied = jest.fn();
  const contextScope = 987654;

  const result = await applyChunkResults(
    [{
      chunkId: 'chunk-0',
      status: 'fulfilled',
      amendment: 'First polished paragraph.\nAttempted protected edit.\nThird polished paragraph.',
      chunk: { id: 'chunk-0', paragraphs: source.map((text, index) => ({ text, revisionFingerprint: stagedFingerprints[index] })) },
    }],
    new Map([['chunk-0', '_chunk0']]),
    {
      trackChangesEnabled: true,
      log,
      onChunkApplied,
      contextScope,
      chunkRevisionFingerprints: new Map([['chunk-0', stagedFingerprints]]),
    }
  );

  expect(result).toMatchObject({ amendmentsApplied: 1, failedChunkIds: [], errors: [] });
  expect(result.skippedParagraphs).toHaveLength(1);
  expect(result.skippedParagraphs[0]).toMatch(/Chunk chunk-0: Paragraph 2:.*drawing/);
  expect(document.states.map((state) => state.text)).toEqual([
    'First polished paragraph.',
    'Paragraph with drawing anchor.',
    'Third polished paragraph.',
  ]);
  expect(applyTokenMapStrategy).toHaveBeenCalledTimes(2);
  expect(onChunkApplied).toHaveBeenCalledWith('chunk-0', expect.objectContaining({
    applied: true,
    noChange: false,
    skippedParagraphs: [expect.stringMatching(/Paragraph 2:.*drawing/)],
  }));
  const diagnostics = getNativeTextDiagnostics(contextScope);
  expect(diagnostics.length).toBeGreaterThanOrEqual(1);
  expect(diagnostics.at(-1)).toMatchObject({ phase: 'preflight', mismatch: 'protected structure (drawing)' });
});

test('readChunkSnapshot preserves uneditable and protectionReasons metadata for recovery actions', async () => {
  const { readChunkSnapshot } = require('../src/lib/reassembler.js');
  const source = ['Editable.', 'Has pPrChange.'];
  const document = nativeDocument(source);
  const pPrXml = `<w:document xmlns:w="${W}"><w:body><w:p><w:pPr><w:pPrChange/></w:pPr><w:r><w:t>${source[1]}</w:t></w:r></w:p></w:body></w:document>`;
  document.paragraphs[1].getOoxml.mockReturnValue({ value: pPrXml });

  const snapshot = await readChunkSnapshot(
    { id: 'c0', paragraphs: source.map((text, index) => ({ index, text })) },
    '_c0'
  );
  expect(snapshot.paragraphs[0]).toMatchObject({ uneditable: false, protectionReasons: [] });
  expect(snapshot.paragraphs[1]).toMatchObject({ uneditable: true, protectedStructure: true, fieldOnlyProtection: false, protectionReasons: ['pPrChange'] });
});

test('re-anchoring skips a duplicate-text prefix whose fingerprint mismatches and anchors on the matching copy', async () => {
  const document = nativeDocument(['Repeated heading.', 'Repeated heading.']);
  // Make paragraph 0 bold while paragraph 1 keeps the plain staged fingerprint.
  const plainXml = document.paragraphs[1].getOoxml().value;
  document.paragraphs[0].getOoxml.mockImplementation(() => ({
    value: plainXml.replace('<w:r>', '<w:r><w:rPr><w:b/></w:rPr>'),
  }));
  const { rangeStructureFingerprint } = require('../src/lib/ooxml-fingerprint.js');
  const plainFingerprint = rangeStructureFingerprint(plainXml);
  // Narrowing a drifted range calls getRange('Start').expandTo(getRange('Content'));
  // provide a narrowed range pointing at paragraph 1.
  const narrowed = {
    text: 'Repeated heading.',
    load: jest.fn(),
    paragraphs: { items: [document.paragraphs[1]], load: jest.fn() },
  };
  document.paragraphs[1].getRange.mockImplementation((loc) => (loc === 'Start'
    ? { expandTo: jest.fn(() => narrowed) } : document.contentRanges[1]));
  const result = await applyChunkResults(
    [{ chunkId: 'section', status: 'fulfilled', amendment: 'Updated heading.',
      chunk: { id: 'section', paragraphs: [{ text: 'Repeated heading.', revisionFingerprint: plainFingerprint }] } }],
    new Map([['section', '_section']]),
    { trackChangesEnabled: true, log: jest.fn(), chunkRevisionFingerprints: new Map([['section', [plainFingerprint]]]) }
  );
  expect(result).toMatchObject({ amendmentsApplied: 1, errors: [] });
  expect(document.states[0].text).toBe('Repeated heading.');
  expect(document.states[1].text).toBe('Updated heading.');
});
