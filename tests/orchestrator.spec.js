/**
 * Unit tests for src/lib/orchestrator.js
 * Tests processChunksParallel() export.
 *
 * Covers:
 * - ORCH-01: Parallel dispatch with concurrency limit
 * - ORCH-02: Partial failure handling (Promise.allSettled semantics)
 * - ORCH-03: Cancellation via AbortController
 * - ORCH-04: Progress tracking with accurate counts
 * - Prompt composition per chunk (amendment, comment, merged modes)
 * - Context prefix inclusion in system message
 */
const { processChunksParallel } = require('../src/lib/orchestrator.js');
const { defangProtocolMarkers } = require('../src/lib/response-parser.js');

// --- Mock Helpers ---

function mockChunk(id, text, startIndex, endIndex, opts = {}) {
  return {
    id,
    paragraphs: [{ index: startIndex, text, headingLevel: 0 }],
    startIndex,
    endIndex,
    tokenCount: opts.tokenCount || Math.ceil(text.length / 4),
    sectionTitle: opts.sectionTitle || '',
    overlapBefore: opts.overlapBefore || '',
    // Set by document-chunker when a single paragraph alone busts the budget.
    oversized: opts.oversized === true,
  };
}

function mockPromptManager(mode = 'amendment', opts = {}) {
  const contextTemplate = opts.contextTemplate || null;
  const amendmentTemplate = opts.amendmentTemplate || 'Amend: {selection}';
  const commentTemplate = opts.commentTemplate || 'Comment: {selection}';

  return {
    getActiveMode: () => mode,
    getActivePrompt: (category) => {
      if (category === 'context' && contextTemplate) {
        return { id: 'ctx-1', name: 'Context', template: contextTemplate, description: '' };
      }
      if (category === 'amendment' && (mode === 'amendment' || mode === 'both')) {
        return { id: 'amd-1', name: 'Amend', template: amendmentTemplate, description: '' };
      }
      if (category === 'comment' && (mode === 'comment' || mode === 'both')) {
        return { id: 'cmt-1', name: 'Comment', template: commentTemplate, description: '' };
      }
      return null;
    },
  };
}

function mockDocumentContext() {
  return {
    definitions: [{ term: 'Party', definition: '"Party" means each signatory', paragraphIndex: 0 }],
    abbreviations: [{ abbreviation: 'NDA', expansion: 'Non-Disclosure Agreement', paragraphIndex: 1 }],
    outline: [{ level: 1, text: 'Article 1', paragraphIndex: 0 }],
  };
}

/**
 * Creates a mock sendMessages function that resolves after a delay.
 * @param {Object} opts
 * @param {number} opts.delayMs - Delay in ms before resolving
 * @param {string|function} opts.response - Fixed response string or function(messages) => string
 * @param {Set<number>} opts.failOnChunkIndex - Set of chunk indices (from messages) that should reject
 * @param {object} opts.tracker - Object with { inFlight, maxInFlight } to track concurrency
 */
function mockSendMessages(opts = {}) {
  const delayMs = opts.delayMs || 10;
  const response = opts.response || 'Amended text here';
  const failOnChunkIndex = opts.failOnChunkIndex || new Set();
  const tracker = opts.tracker || { inFlight: 0, maxInFlight: 0 };

  return async function fakeSendMessages(config, messages, log, signal, timeoutMs) {
    tracker.inFlight++;
    if (tracker.inFlight > tracker.maxInFlight) {
      tracker.maxInFlight = tracker.inFlight;
    }

    // Check for abort before starting
    if (signal && signal.aborted) {
      tracker.inFlight--;
      const err = new DOMException('The operation was aborted.', 'AbortError');
      throw err;
    }

    await new Promise((resolve, reject) => {
      const timer = setTimeout(resolve, delayMs);
      if (signal) {
        const onAbort = () => {
          clearTimeout(timer);
          reject(new DOMException('The operation was aborted.', 'AbortError'));
        };
        signal.addEventListener('abort', onAbort, { once: true });
      }
    });

    tracker.inFlight--;

    // Check which chunk this is for (look for [AMEND THIS TEXT] marker in user message)
    const userMsg = messages.find((m) => m.role === 'user');
    const failMatch = failOnChunkIndex.size > 0 && userMsg;

    // Determine chunk index from the user message content
    if (failMatch) {
      for (const idx of failOnChunkIndex) {
        if (userMsg.content.includes(`chunk-text-${idx}`)) {
          throw new Error(`LLM error for chunk ${idx}`);
        }
      }
    }

    if (typeof response === 'function') {
      return response(messages);
    }
    return response;
  };
}

const log = () => {}; // No-op logger

test('native placeholders survive polish and repair without asking the model to reproduce equation glyphs', async () => {
  const text = 'The old 𝑥 value should remain clear.';
  const chunk = mockChunk('native', text, 0, 0);
  chunk.paragraphs[0].protectedSpans = [{ start: 8, end: 10 }];
  const send = jest.fn(async (_config, messages) => {
    const source = messages.find((m) => m.role === 'user').content.split('[AMEND THIS TEXT]\n')[1].split('\n[END TEXT]')[0];
    expect(source).not.toContain('𝑥');
    const candidate = source.replace('old', 'revised');
    return send.mock.calls.length === 1 ? candidate.replace(/⟦CLARIC_NATIVE_[^⟧]+⟧/, '𝒙') : candidate;
  });
  const results = await processChunksParallel([chunk], { config: {}, promptManager: mockPromptManager(),
    documentContext: null, sendMessagesFn: send, log });
  expect(results[0]).toMatchObject({ status: 'fulfilled', amendment: 'The revised 𝑥 value should remain clear.' });
  expect(send).toHaveBeenCalledTimes(2);
  expect(send.mock.calls[1][1].find((m) => m.role === 'user').content).toContain('CLARIC_NATIVE');
  expect(send.mock.calls[1][1].at(-1).content).toContain('preserve each native placeholder');
});

test('native paragraph framing repairs an omitted heading and keeps markers out of the amendment', async () => {
  const chunk = mockChunk('native-heading', '', 0, 1);
  chunk.paragraphs = [{ text: '4.2 A short heading' },
    { text: 'An old 𝑥 result remains clear.', protectedSpans: [{ start: 7, end: 9 }] }];
  const send = jest.fn(async (_config, messages) => {
    const source = messages.find((m) => m.role === 'user').content.split('[AMEND THIS TEXT]\n')[1].split('\n[END TEXT]')[0];
    const candidate = source.replace('An old', 'The revised');
    return send.mock.calls.length === 1 ? candidate.split('\n').slice(1).join('\n') : candidate;
  });
  const results = await processChunksParallel([chunk], { config: {}, promptManager: mockPromptManager(),
    documentContext: null, sendMessagesFn: send, log });
  expect(send).toHaveBeenCalledTimes(2);
  expect(send.mock.calls[1][1].at(-1).content).toContain('Paragraph 1');
  expect(results[0]).toMatchObject({ status: 'fulfilled', amendment: '4.2 A short heading\nThe revised 𝑥 result remains clear.' });
});

// --- Test Suites ---

describe('processChunksParallel: chat replies are not document text', () => {
  const config = { url: 'http://localhost:11434', apiKey: '', model: 'test-model' };
  const REFUSAL = 'The Summary paragraph was not included in the text provided. '
    + 'The section supplied for amendment contains only Recommendations, Risk assessment, and Budget.';

  function chunkOf(id, paragraphs) {
    return {
      id,
      paragraphs: paragraphs.map((text, i) => ({ index: i, text, headingLevel: 0 })),
      startIndex: 0,
      endIndex: paragraphs.length - 1,
      tokenCount: 50,
      sectionTitle: '',
      overlapBefore: '',
      oversized: false,
    };
  }

  const paragraphs = [
    'Recommendations', 'We recommend adopting the phased rollout described above.',
    'Risk assessment', 'The overall delivery risk is moderate and manageable.',
    'Budget', 'The projected budget is within the approved envelope.',
  ];

  async function run(response, warnings = []) {
    return processChunksParallel([chunkOf('chunk-0', paragraphs)], {
      config,
      promptManager: mockPromptManager('amendment', { amendmentTemplate: 'Rewrite only the Summary paragraph.' }),
      documentContext: mockDocumentContext(),
      log: (message, type) => { if (type === 'warning') warnings.push(message); },
      sendMessagesFn: mockSendMessages({ response }),
    });
  }

  test('a refusal reply becomes "no change for this chunk" instead of an amendment', async () => {
    const warnings = [];
    const [result] = await run(REFUSAL, warnings);
    expect(result.status).toBe('fulfilled');
    expect(result.amendment).toBeNull();
    expect(result.guard).toMatchObject({ metaReply: true });
    expect(warnings.some((w) => /explanation instead of document text/.test(w))).toBe(true);
  });

  test('a genuine amendment of the chunk is kept', async () => {
    const edited = paragraphs.map((p) => p.replace('moderate', 'low')).join('\n');
    const [result] = await run(edited);
    expect(result.amendment).toBe(edited);
    expect(result.guard).toBeNull();
  });

  test('the prompt tells the model to echo the text instead of explaining', async () => {
    let prompt = '';
    await processChunksParallel([chunkOf('chunk-0', paragraphs)], {
      config,
      promptManager: mockPromptManager('amendment'),
      documentContext: mockDocumentContext(),
      log,
      sendMessagesFn: async (_c, messages) => { prompt = messages.find((m) => m.role === 'user').content; return paragraphs.join('\n'); },
    });
    expect(prompt).toMatch(/output the text exactly as given/);
  });
});

describe('processChunksParallel', () => {
  const defaultConfig = { url: 'http://localhost:11434', apiKey: '', model: 'test-model' };

  describe('ORCH-01: parallel dispatch with concurrency limit', () => {
    test('dispatches all chunks and returns results matching input order', async () => {
      const chunks = [
        mockChunk('chunk-0', 'chunk-text-0 Party', 0, 2),
        mockChunk('chunk-1', 'chunk-text-1 Party', 3, 5),
        mockChunk('chunk-2', 'chunk-text-2 Party', 6, 8),
      ];

      const results = await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: mockSendMessages({ response: 'Amended output' }),
        formatContextPrefixFn: () => 'CONTEXT PREFIX',
        concurrency: 4,
      });

      expect(results).toHaveLength(3);
      expect(results[0].chunkId).toBe('chunk-0');
      expect(results[0].chunkIndex).toBe(0);
      expect(results[1].chunkId).toBe('chunk-1');
      expect(results[1].chunkIndex).toBe(1);
      expect(results[2].chunkId).toBe('chunk-2');
      expect(results[2].chunkIndex).toBe(2);
    });

    test('concurrency is respected -- at most N LLM calls in-flight simultaneously', async () => {
      const chunks = [
        mockChunk('chunk-0', 'chunk-text-0 Party', 0, 2),
        mockChunk('chunk-1', 'chunk-text-1 Party', 3, 5),
        mockChunk('chunk-2', 'chunk-text-2 Party', 6, 8),
        mockChunk('chunk-3', 'chunk-text-3 Party', 9, 11),
      ];

      const tracker = { inFlight: 0, maxInFlight: 0 };

      await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: mockSendMessages({ delayMs: 30, tracker }),
        formatContextPrefixFn: () => 'CONTEXT PREFIX',
        concurrency: 2,
      });

      expect(tracker.maxInFlight).toBeLessThanOrEqual(2);
      expect(tracker.maxInFlight).toBeGreaterThanOrEqual(1);
    });
  });

  describe('ORCH-02: partial failure handling', () => {
    test('failed chunks return status="rejected" with error; successful chunks unaffected', async () => {
      const chunks = [
        mockChunk('chunk-0', 'chunk-text-0 Party', 0, 2),
        mockChunk('chunk-1', 'chunk-text-1 Party', 3, 5),
        mockChunk('chunk-2', 'chunk-text-2 Party', 6, 8),
      ];

      const results = await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: mockSendMessages({
          response: 'Amended output',
          failOnChunkIndex: new Set([1]),
        }),
        formatContextPrefixFn: () => 'CONTEXT PREFIX',
        concurrency: 4,
      });

      expect(results[0].status).toBe('fulfilled');
      expect(results[0].amendment).toBe('Amended output');
      expect(results[0].error).toBeNull();

      expect(results[1].status).toBe('rejected');
      expect(results[1].error).toMatch(/LLM error/);
      expect(results[1].amendment).toBeNull();

      expect(results[2].status).toBe('fulfilled');
      expect(results[2].amendment).toBe('Amended output');
    });
  });

  describe('ORCH-03: cancellation via AbortController', () => {
    test('when signal is aborted mid-processing, remaining chunks get status="cancelled"', async () => {
      const chunks = [
        mockChunk('chunk-0', 'chunk-text-0 Party', 0, 2),
        mockChunk('chunk-1', 'chunk-text-1 Party', 3, 5),
        mockChunk('chunk-2', 'chunk-text-2 Party', 6, 8),
        mockChunk('chunk-3', 'chunk-text-3 Party', 9, 11),
      ];

      const controller = new AbortController();
      let chunksDone = 0;

      const results = await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: async (config, messages, log, signal, timeoutMs) => {
          // Abort after first chunk completes
          await new Promise((resolve) => setTimeout(resolve, 10));
          chunksDone++;
          if (chunksDone >= 1) {
            // Small delay to let the first result register, then abort
            setTimeout(() => controller.abort(), 5);
          }
          return 'Amended output';
        },
        formatContextPrefixFn: () => 'CONTEXT PREFIX',
        concurrency: 1, // Sequential so we can control abort timing
        signal: controller.signal,
      });

      expect(results).toHaveLength(4);

      // First chunk should be fulfilled
      expect(results[0].status).toBe('fulfilled');

      // At least one subsequent chunk should be cancelled
      const cancelledResults = results.filter((r) => r.status === 'cancelled');
      expect(cancelledResults.length).toBeGreaterThan(0);

      // No result should be undefined
      for (const r of results) {
        expect(r).toBeDefined();
        expect(r.chunkId).toBeDefined();
      }
    });
  });

  describe('ORCH-04: progress tracking', () => {
    test('onProgress callback fires after each chunk settles with accurate counts', async () => {
      const chunks = [
        mockChunk('chunk-0', 'chunk-text-0 Party', 0, 2),
        mockChunk('chunk-1', 'chunk-text-1 Party', 3, 5),
        mockChunk('chunk-2', 'chunk-text-2 Party', 6, 8),
      ];

      const progressEvents = [];

      await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: mockSendMessages({ delayMs: 5, response: 'Amended' }),
        formatContextPrefixFn: () => 'CONTEXT PREFIX',
        concurrency: 1,
        onProgress: (progress) => progressEvents.push({ ...progress }),
      });

      // Should have 3 progress events (one per chunk)
      expect(progressEvents).toHaveLength(3);

      // First event
      expect(progressEvents[0].completed).toBe(1);
      expect(progressEvents[0].total).toBe(3);

      // Last event
      expect(progressEvents[2].completed).toBe(3);
      expect(progressEvents[2].total).toBe(3);
      expect(progressEvents[2].percentComplete).toBe(100);
    });

    test('onProgress.estimatedSecondsRemaining decreases as chunks complete', async () => {
      const chunks = [
        mockChunk('chunk-0', 'chunk-text-0 Party', 0, 2),
        mockChunk('chunk-1', 'chunk-text-1 Party', 3, 5),
        mockChunk('chunk-2', 'chunk-text-2 Party', 6, 8),
        mockChunk('chunk-3', 'chunk-text-3 Party', 9, 11),
      ];

      const progressEvents = [];

      await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: mockSendMessages({ delayMs: 20, response: 'Amended' }),
        formatContextPrefixFn: () => 'CONTEXT PREFIX',
        concurrency: 1,
        onProgress: (progress) => progressEvents.push({ ...progress }),
      });

      // Last event should have estimatedSecondsRemaining of 0
      const last = progressEvents[progressEvents.length - 1];
      expect(last.estimatedSecondsRemaining).toBe(0);

      // ETA should generally decrease (or at least not increase significantly)
      // The first event has 3 remaining, last has 0
      if (progressEvents.length >= 3) {
        expect(progressEvents[0].estimatedSecondsRemaining).toBeGreaterThanOrEqual(
          progressEvents[progressEvents.length - 1].estimatedSecondsRemaining
        );
      }
    });

    test('progress reports failed count accurately', async () => {
      const chunks = [
        mockChunk('chunk-0', 'chunk-text-0 Party', 0, 2),
        mockChunk('chunk-1', 'chunk-text-1 Party', 3, 5),
        mockChunk('chunk-2', 'chunk-text-2 Party', 6, 8),
      ];

      const progressEvents = [];

      await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: mockSendMessages({
          response: 'Amended',
          failOnChunkIndex: new Set([1]),
        }),
        formatContextPrefixFn: () => 'CONTEXT PREFIX',
        concurrency: 1,
        onProgress: (progress) => progressEvents.push({ ...progress }),
      });

      const last = progressEvents[progressEvents.length - 1];
      expect(last.completed).toBe(2);
      expect(last.failed).toBe(1);
      expect(last.total).toBe(3);
    });
  });

  describe('prompt composition per mode', () => {
    test('amendment mode: chunk result includes amendment text from LLM response', async () => {
      const chunks = [mockChunk('chunk-0', 'chunk-text-0 Party', 0, 2)];

      const results = await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: mockSendMessages({ response: 'Revised clause text' }),
        formatContextPrefixFn: () => 'CONTEXT PREFIX',
      });

      expect(results[0].status).toBe('fulfilled');
      expect(results[0].amendment).toBe('Revised clause text');
      expect(results[0].comment).toBeNull();
    });

    test('comment mode: chunk result includes comment text from LLM response', async () => {
      const chunks = [mockChunk('chunk-0', 'chunk-text-0 Party', 0, 2)];

      const results = await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('comment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: mockSendMessages({ response: 'This clause needs revision' }),
        formatContextPrefixFn: () => 'CONTEXT PREFIX',
      });

      expect(results[0].status).toBe('fulfilled');
      expect(results[0].comment).toBe('This clause needs revision');
      expect(results[0].amendment).toBeNull();
    });

    test('merged mode: chunk result includes both amendment and comment parsed from delimited response', async () => {
      const mergedResponse =
        '===AMENDMENT===\nRevised text here\n===COMMENT===\nSuggested improvement';

      const chunks = [mockChunk('chunk-0', 'chunk-text-0 Party', 0, 2)];

      const results = await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('both'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: mockSendMessages({ response: mergedResponse }),
        formatContextPrefixFn: () => 'CONTEXT PREFIX',
        commentInstructions: 'Provide legal analysis',
        parseDelimitedResponseFn: (text) => {
          // Inline parser matching the real parseDelimitedResponse behavior
          const amendIdx = text.indexOf('===AMENDMENT===');
          const commentIdx = text.indexOf('===COMMENT===');
          if (amendIdx === -1 && commentIdx === -1) return { amendment: null, comment: null, raw: text };
          let amendment = null, comment = null;
          if (amendIdx !== -1 && commentIdx !== -1) {
            amendment = text.substring(amendIdx + '===AMENDMENT==='.length, commentIdx).trim();
            comment = text.substring(commentIdx + '===COMMENT==='.length).trim();
          }
          return { amendment: amendment || null, comment: comment || null, raw: text };
        },
      });

      expect(results[0].status).toBe('fulfilled');
      expect(results[0].amendment).toBe('Revised text here');
      expect(results[0].comment).toBe('Suggested improvement');
    });

    test('amendment mode with commentInstructions: parses delimited response as merged', async () => {
      const mergedResponse =
        '===AMENDMENT===\nAmended clause text\n===COMMENT===\nThis clause was modified for clarity';

      const chunks = [mockChunk('chunk-0', 'original clause text', 0, 2)];

      const results = await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: mockSendMessages({ response: mergedResponse }),
        formatContextPrefixFn: () => 'CONTEXT PREFIX',
        commentInstructions: 'Explain all changes made',
        parseDelimitedResponseFn: (text) => {
          const amendIdx = text.indexOf('===AMENDMENT===');
          const commentIdx = text.indexOf('===COMMENT===');
          if (amendIdx === -1 && commentIdx === -1) return { amendment: null, comment: null, raw: text };
          let amendment = null, comment = null;
          if (amendIdx !== -1 && commentIdx !== -1) {
            amendment = text.substring(amendIdx + '===AMENDMENT==='.length, commentIdx).trim();
            comment = text.substring(commentIdx + '===COMMENT==='.length).trim();
          }
          return { amendment: amendment || null, comment: comment || null, raw: text };
        },
      });

      expect(results[0].status).toBe('fulfilled');
      expect(results[0].amendment).toBe('Amended clause text');
      expect(results[0].comment).toBe('This clause was modified for clarity');
    });

    test('amendment mode without commentInstructions: treats entire response as amendment', async () => {
      const plainResponse = 'Just the amended text, no delimiters';

      const chunks = [mockChunk('chunk-0', 'original text', 0, 2)];

      const results = await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: mockSendMessages({ response: plainResponse }),
        formatContextPrefixFn: () => 'CONTEXT PREFIX',
        commentInstructions: '', // Empty -- no merged behavior
      });

      expect(results[0].status).toBe('fulfilled');
      expect(results[0].amendment).toBe('Just the amended text, no delimiters');
      expect(results[0].comment).toBeNull();
    });
  });

  describe('context and prompt composition', () => {
    test('context prefix from formatContextPrefix is included in system message sent to LLM', async () => {
      const chunks = [mockChunk('chunk-0', 'chunk-text-0 Party', 0, 2)];
      let capturedMessages = null;

      await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: async (config, messages) => {
          capturedMessages = messages;
          return 'Amended';
        },
        formatContextPrefixFn: (ctx, chunkText, maxTokens) => 'FORMATTED CONTEXT: definitions and outline',
      });

      expect(capturedMessages).not.toBeNull();
      const systemMsg = capturedMessages.find((m) => m.role === 'system');
      expect(systemMsg).toBeDefined();
      expect(systemMsg.content).toContain('FORMATTED CONTEXT: definitions and outline');
    });

    test("user's active Context prompt is prepended to system message before document context", async () => {
      const chunks = [mockChunk('chunk-0', 'chunk-text-0 Party', 0, 2)];
      let capturedMessages = null;

      await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment', {
          contextTemplate: 'You are a legal document reviewer.',
        }),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: async (config, messages) => {
          capturedMessages = messages;
          return 'Amended';
        },
        formatContextPrefixFn: () => 'DOC CONTEXT HERE',
      });

      const systemMsg = capturedMessages.find((m) => m.role === 'system');
      expect(systemMsg).toBeDefined();
      // Context prompt should come before document context
      const contextPos = systemMsg.content.indexOf('You are a legal document reviewer.');
      const docContextPos = systemMsg.content.indexOf('DOC CONTEXT HERE');
      expect(contextPos).toBeLessThan(docContextPos);
      expect(contextPos).toBeGreaterThanOrEqual(0);
    });

    test('overlap text is wrapped in context markers in user message', async () => {
      const chunks = [
        mockChunk('chunk-0', 'chunk-text-0 Party', 0, 2, { overlapBefore: 'Previous chunk ending text' }),
      ];
      let capturedMessages = null;

      await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: async (config, messages) => {
          capturedMessages = messages;
          return 'Amended';
        },
        formatContextPrefixFn: () => 'DOC CONTEXT',
      });

      const userMsg = capturedMessages.find((m) => m.role === 'user');
      expect(userMsg).toBeDefined();
      expect(userMsg.content).toContain('[CONTEXT - DO NOT AMEND]');
      expect(userMsg.content).toContain('Previous chunk ending text');
      expect(userMsg.content).toContain('[END CONTEXT]');
      expect(userMsg.content).toContain('[AMEND THIS TEXT]');
      expect(userMsg.content).toContain('[END TEXT]');
    });

    test('chunk result includes reference to original chunk', async () => {
      const chunk = mockChunk('chunk-0', 'chunk-text-0 Party', 0, 2);
      const chunks = [chunk];

      const results = await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: mockSendMessages({ response: 'Amended' }),
        formatContextPrefixFn: () => 'CONTEXT',
      });

      expect(results[0].chunk).toBe(chunk);
    });
  });

  describe('post-processing: delimiter stripping', () => {
    test('strips [END TEXT] marker from amendment response', async () => {
      const responseWithMarker = 'Amended clause text.\n[END TEXT]';
      const chunks = [mockChunk('chunk-0', 'original clause text', 0, 2)];

      const results = await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: mockSendMessages({ response: responseWithMarker }),
        formatContextPrefixFn: () => '',
      });

      expect(results[0].status).toBe('fulfilled');
      expect(results[0].amendment).not.toContain('[END TEXT]');
      expect(results[0].amendment).toBe('Amended clause text.');
    });

    test('strips [AMEND THIS TEXT] marker from amendment response', async () => {
      const responseWithMarker = '[AMEND THIS TEXT]\nAmended clause text.';
      const chunks = [mockChunk('chunk-0', 'original clause text', 0, 2)];

      const results = await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: mockSendMessages({ response: responseWithMarker }),
        formatContextPrefixFn: () => '',
      });

      expect(results[0].status).toBe('fulfilled');
      expect(results[0].amendment).not.toContain('[AMEND THIS TEXT]');
      expect(results[0].amendment).toBe('Amended clause text.');
    });

    test('strips all chunk delimiter markers from echoed prompt structure', async () => {
      const echoedResponse = '[CONTEXT - DO NOT AMEND]\nOverlap text\n[END CONTEXT]\n\n[AMEND THIS TEXT]\nActual amended text.\n[END TEXT]';
      const chunks = [mockChunk('chunk-0', 'original text', 0, 2)];

      const results = await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: mockSendMessages({ response: echoedResponse }),
        formatContextPrefixFn: () => '',
      });

      expect(results[0].status).toBe('fulfilled');
      expect(results[0].amendment).not.toContain('[END TEXT]');
      expect(results[0].amendment).not.toContain('[AMEND THIS TEXT]');
      expect(results[0].amendment).not.toContain('[CONTEXT - DO NOT AMEND]');
      expect(results[0].amendment).not.toContain('[END CONTEXT]');
      expect(results[0].amendment).toContain('Actual amended text.');
    });

    test('prompt includes instruction not to output delimiter markers', async () => {
      const chunks = [mockChunk('chunk-0', 'original text', 0, 2)];
      let capturedMessages = null;

      await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: async (config, messages) => {
          capturedMessages = messages;
          return 'Amended text';
        },
        formatContextPrefixFn: () => '',
      });

      const userMsg = capturedMessages.find((m) => m.role === 'user');
      expect(userMsg.content).toContain('Do NOT include the delimiter markers');
      expect(userMsg.content).toContain('[AMEND THIS TEXT]');
      expect(userMsg.content).toContain('[END TEXT]');
    });
  });

  describe('edge cases', () => {
    test('empty chunks array returns empty results', async () => {
      const results = await processChunksParallel([], {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: mockSendMessages(),
        formatContextPrefixFn: () => '',
      });

      expect(results).toHaveLength(0);
    });

    test('single chunk works correctly', async () => {
      const chunks = [mockChunk('chunk-0', 'chunk-text-0 Party', 0, 2)];

      const results = await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: mockSendMessages({ response: 'Single amended' }),
        formatContextPrefixFn: () => 'CTX',
      });

      expect(results).toHaveLength(1);
      expect(results[0].status).toBe('fulfilled');
      expect(results[0].amendment).toBe('Single amended');
    });
  });

  describe('streaming (onChunkToken)', () => {
    test('uses sendMessagesStreamFn and streams content/reasoning per chunk', async () => {
      const chunks = [
        mockChunk('chunk-0', 'chunk-text-0 Party', 0, 2),
        mockChunk('chunk-1', 'chunk-text-1 Party', 3, 5),
      ];
      const tokens = [];

      const results = await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        onChunkToken: (info, kind, token) => tokens.push({ info, kind, token }),
        sendMessagesFn: jest.fn(async () => {
          throw new Error('non-streaming path should not be used when onChunkToken is set');
        }),
        sendMessagesStreamFn: async (config, messages, handlers) => {
          handlers.onContent('amended');
          handlers.onReasoning('thinking');
          return { content: 'amended', reasoning: 'thinking' };
        },
        formatContextPrefixFn: () => '',
      });

      expect(results).toHaveLength(2);
      expect(results.every((r) => r.status === 'fulfilled')).toBe(true);
      expect(results[0].amendment).toBe('amended');
      expect(results[0].reasoning).toBe('thinking');
      // Each chunk emitted both channels with its own chunkInfo
      for (const idx of [0, 1]) {
        expect(tokens).toContainEqual({ info: { id: `chunk-${idx}`, index: idx }, kind: 'content', token: 'amended' });
        expect(tokens).toContainEqual({ info: { id: `chunk-${idx}`, index: idx }, kind: 'reasoning', token: 'thinking' });
      }
    });

    test('results carry no reasoning when the model does not emit any', async () => {
      const chunks = [mockChunk('chunk-0', 'chunk-text-0 Party', 0, 2)];

      const results = await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        onChunkToken: () => {},
        sendMessagesStreamFn: async () => ({ content: 'output', reasoning: '' }),
        formatContextPrefixFn: () => '',
      });

      expect(results[0].amendment).toBe('output');
      expect(results[0].reasoning).toBeNull();
    });
  });

  // An oversized chunk holds a single paragraph bigger than the whole per-chunk
  // budget. It cannot be split (the reassembler anchors ranges by paragraph
  // index), so sending it costs a round trip and returns an opaque
  // context-length error. The orchestrator rejects it before dispatch.
  describe('oversized chunk rejection', () => {
    test('an oversized chunk is rejected without any LLM request', async () => {
      const chunks = [mockChunk('chunk-0', 'huge paragraph', 0, 0, { oversized: true, tokenCount: 15000 })];
      const sendMessagesFn = jest.fn(async () => 'should never be called');

      const results = await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn,
        formatContextPrefixFn: () => 'CTX',
      });

      // The point of the guard: no request goes out at all.
      expect(sendMessagesFn).not.toHaveBeenCalled();
      expect(results[0].status).toBe('rejected');
      expect(results[0].amendment).toBeNull();
    });

    test('the rejection names the token budget as the cause', async () => {
      const chunks = [mockChunk('chunk-0', 'huge paragraph', 0, 0, { oversized: true, tokenCount: 15000 })];

      const results = await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: async () => 'unused',
        formatContextPrefixFn: () => 'CTX',
      });

      // Actionable, not an opaque backend error.
      expect(results[0].error).toMatch(/budget/i);
      expect(results[0].error).toContain('15000');
      expect(results[0].error).toContain('chunk-0');
    });

    test('normal chunks alongside an oversized one are still processed', async () => {
      const chunks = [
        mockChunk('chunk-0', 'chunk-text-0 Party', 0, 2),
        mockChunk('chunk-1', 'huge paragraph', 3, 3, { oversized: true, tokenCount: 15000 }),
        mockChunk('chunk-2', 'chunk-text-2 Party', 4, 6),
      ];
      const sendMessagesFn = jest.fn(async () => 'Amended output');

      const results = await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn,
        formatContextPrefixFn: () => 'CTX',
      });

      expect(results[0].status).toBe('fulfilled');
      expect(results[0].amendment).toBe('Amended output');
      expect(results[1].status).toBe('rejected');
      expect(results[2].status).toBe('fulfilled');
      expect(results[2].amendment).toBe('Amended output');
      // Only the two healthy chunks reached the transport.
      expect(sendMessagesFn).toHaveBeenCalledTimes(2);
    });

    test('progress counts the oversized chunk as failed', async () => {
      const chunks = [
        mockChunk('chunk-0', 'chunk-text-0 Party', 0, 2),
        mockChunk('chunk-1', 'huge paragraph', 3, 3, { oversized: true, tokenCount: 15000 }),
      ];
      const progressEvents = [];

      await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: mockSendMessages({ response: 'Amended' }),
        formatContextPrefixFn: () => 'CTX',
        concurrency: 1,
        onProgress: (progress) => progressEvents.push({ ...progress }),
      });

      const last = progressEvents[progressEvents.length - 1];
      expect(last.completed).toBe(1);
      expect(last.failed).toBe(1);
    });
  });

  // Merged mode asks for delimited output. A reply with no delimiters at all
  // has an unknown role: treating it as the amendment fed prose like "I suggest
  // the following changes:" into the alignment pass as replacement text, which
  // the length-based truncation guard cannot catch.
  describe('merged mode: undelimited response is rejected', () => {
    test('a reply with no delimiters is rejected rather than used as an amendment', async () => {
      const chunks = [mockChunk('chunk-0', 'original clause text', 0, 2)];

      const results = await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: mockSendMessages({
          response: 'I suggest tightening the indemnity language throughout this clause.',
        }),
        formatContextPrefixFn: () => 'CTX',
        commentInstructions: 'Explain all changes made',
      });

      expect(results[0].status).toBe('rejected');
      expect(results[0].amendment).toBeNull();
      expect(results[0].comment).toBeNull();
    });

    test('the rejection reason points at the missing delimiters', async () => {
      const chunks = [mockChunk('chunk-0', 'original clause text', 0, 2)];

      const results = await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('both'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: mockSendMessages({ response: 'Plain prose with no markers at all.' }),
        formatContextPrefixFn: () => 'CTX',
        commentInstructions: 'Provide legal analysis',
      });

      expect(results[0].error).toMatch(/delimiter/i);
      expect(results[0].error).toContain('===AMENDMENT===');
      expect(results[0].error).toContain('===COMMENT===');
    });

    test('a reply carrying only ===COMMENT=== is still accepted', async () => {
      // Partial compliance is recoverable: the section role is unambiguous.
      const chunks = [mockChunk('chunk-0', 'original clause text', 0, 2)];

      const results = await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: mockSendMessages({ response: '===COMMENT===\nThis clause is one-sided.' }),
        formatContextPrefixFn: () => 'CTX',
        commentInstructions: 'Explain all changes made',
      });

      expect(results[0].status).toBe('fulfilled');
      expect(results[0].comment).toBe('This clause is one-sided.');
      expect(results[0].amendment).toBeNull();
    });

    test('plain amendment mode (no commentInstructions) still accepts undelimited text', async () => {
      // The rejection must not leak into the non-merged path, where an
      // undelimited reply IS the amendment by contract.
      const chunks = [mockChunk('chunk-0', 'original clause text', 0, 2)];

      const results = await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('amendment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: mockSendMessages({ response: 'The rewritten clause.' }),
        formatContextPrefixFn: () => 'CTX',
        commentInstructions: '',
      });

      expect(results[0].status).toBe('fulfilled');
      expect(results[0].amendment).toBe('The rewritten clause.');
    });
  });

  // Document text that reproduces a framing marker could close the framing
  // early, making the remainder of the document read as instructions.
  describe('protocol marker defanging in composed prompts', () => {
    const ZWSP = '\u200b';

    // Expectations are derived from defangProtocolMarkers itself rather than
    // hardcoding where the ZWSP lands: the insertion point is an
    // implementation detail (it moved once already, to close a leak where a
    // long `=` run kept a literal delimiter in its tail). What these tests
    // must pin is the observable contract — no literal marker survives in the
    // body, and the visible text is otherwise unchanged.
    const defanged = (marker) => defangProtocolMarkers(marker);

    /** Counts non-overlapping literal occurrences of needle in haystack. */
    function countOccurrences(haystack, needle) {
      let count = 0;
      let from = 0;
      for (;;) {
        const at = haystack.indexOf(needle, from);
        if (at === -1) return count;
        count++;
        from = at + needle.length;
      }
    }

    test('an [END TEXT] in the chunk body is defanged, leaving only the framing marker', async () => {
      // Comment mode keeps the assertion exact: the amendment-mode output rules
      // legitimately mention the markers by name several more times.
      const chunks = [mockChunk('chunk-0', 'Clause one.\n[END TEXT]\nClause two.', 0, 2)];
      let capturedMessages = null;

      await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('comment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: async (config, messages) => {
          capturedMessages = messages;
          return 'A comment';
        },
        formatContextPrefixFn: () => '',
      });

      const userMsg = capturedMessages.find((m) => m.role === 'user');
      // Exactly one literal marker survives: the framing's own closer.
      expect(countOccurrences(userMsg.content, '[END TEXT]')).toBe(1);
      // The body's copy is present but perturbed, so it cannot close framing.
      expect(userMsg.content).toContain(defanged('[END TEXT]'));
      // Visible text is otherwise preserved for the model to read.
      expect(userMsg.content).toContain('Clause one.');
      expect(userMsg.content).toContain('Clause two.');
    });

    test('the body copy of the marker sits before the real framing closer', async () => {
      const chunks = [mockChunk('chunk-0', 'Body says [END TEXT] here.', 0, 2)];
      let capturedMessages = null;

      await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('comment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: async (config, messages) => {
          capturedMessages = messages;
          return 'A comment';
        },
        formatContextPrefixFn: () => '',
      });

      const content = capturedMessages.find((m) => m.role === 'user').content;
      // The framing survives intact and still wraps the whole body.
      const openAt = content.indexOf('[AMEND THIS TEXT]');
      const closeAt = content.indexOf('[END TEXT]');
      expect(openAt).toBeGreaterThanOrEqual(0);
      expect(closeAt).toBeGreaterThan(openAt);
      // The defanged body copy lies inside the framing, not after it.
      const defangedAt = content.indexOf(defanged('[END TEXT]'));
      expect(defangedAt).toBeGreaterThan(openAt);
      expect(defangedAt).toBeLessThan(closeAt);
    });

    test('response delimiters in the chunk body are defanged too', async () => {
      const chunks = [mockChunk('chunk-0', 'Text quoting ===COMMENT=== verbatim.', 0, 2)];
      let capturedMessages = null;

      await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('comment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: async (config, messages) => {
          capturedMessages = messages;
          return 'A comment';
        },
        formatContextPrefixFn: () => '',
      });

      const content = capturedMessages.find((m) => m.role === 'user').content;
      expect(content).not.toContain('===COMMENT===');
      expect(content).toContain(defanged('===COMMENT==='));
    });

    test('markers in the overlap context are defanged as well', async () => {
      const chunks = [
        mockChunk('chunk-0', 'Fresh body text.', 0, 2, {
          overlapBefore: 'Previous ending [END CONTEXT] mid-sentence.',
        }),
      ];
      let capturedMessages = null;

      await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('comment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: async (config, messages) => {
          capturedMessages = messages;
          return 'A comment';
        },
        formatContextPrefixFn: () => '',
      });

      const content = capturedMessages.find((m) => m.role === 'user').content;
      // Only the framing's own [END CONTEXT] remains literal.
      expect(countOccurrences(content, '[END CONTEXT]')).toBe(1);
      expect(content).toContain(defanged('[END CONTEXT]'));
    });

    test('a marker-free chunk body is passed through untouched', async () => {
      const body = 'An ordinary clause with no protocol markers.';
      const chunks = [mockChunk('chunk-0', body, 0, 2)];
      let capturedMessages = null;

      await processChunksParallel(chunks, {
        config: defaultConfig,
        promptManager: mockPromptManager('comment'),
        documentContext: mockDocumentContext(),
        log,
        sendMessagesFn: async (config, messages) => {
          capturedMessages = messages;
          return 'A comment';
        },
        formatContextPrefixFn: () => '',
      });

      const content = capturedMessages.find((m) => m.role === 'user').content;
      expect(content).toContain(body);
      expect(content).not.toContain(ZWSP);
    });
  });
});

describe('document-order editing across parallel chunks', () => {
  const { extractContext } = require('../src/lib/context-extractor.js');
  const intro = mockChunk('intro', 'The confidence interval (CI) was wide.', 1, 1);
  const later = mockChunk('results', 'The CI was narrower at follow-up.', 10, 10);
  const documentContext = extractContext({ paragraphs: [...intro.paragraphs, ...later.paragraphs] });
  const repeated = later.paragraphs[0].text.replace('CI', 'confidence interval (CI)');

  test('repairs a new repeated definition while preserving a separate wording change', async () => {
    const corrected = 'The CI narrowed at follow-up.';
    const send = jest.fn(async (_config, messages) => {
      const prefix = messages[0].content;
      if (prefix.includes('within this passage')) return intro.paragraphs[0].text;
      expect(prefix).toContain('[p2, before this passage]');
      return messages.at(-1).content.includes('Recheck the added definition of CI')
        ? corrected : corrected.replace('CI', 'confidence interval (CI)');
    });
    const results = await processChunksParallel([intro, later], {
      documentContext, config: {}, sendMessagesFn: send, promptManager: mockPromptManager(), log,
    });
    expect(send).toHaveBeenCalledTimes(3);
    expect(results.map((r) => r.amendment)).toEqual([intro.paragraphs[0].text, corrected]);
  });

  test('rechecks a duplicate in a later paragraph of the same chunk', async () => {
    const combined = { ...intro, endIndex: later.endIndex, paragraphs: [...intro.paragraphs, ...later.paragraphs] };
    const original = combined.paragraphs.map((p) => p.text).join('\n');
    const send = jest.fn().mockResolvedValueOnce(intro.paragraphs[0].text + '\n' + repeated).mockResolvedValueOnce(original);
    const [result] = await processChunksParallel([combined], {
      documentContext, config: {}, sendMessagesFn: send, promptManager: mockPromptManager(), log,
    });
    expect(result.amendment).toBe(original);
    expect(send).toHaveBeenCalledTimes(2);
  });

  test('a single-section retry can retain an explicitly requested reintroduction', async () => {
    const send = jest.fn().mockResolvedValue(repeated);
    const logger = jest.fn();
    const [result] = await processChunksParallel([later], {
      documentContext, config: {}, sendMessagesFn: send, log: logger,
      promptManager: mockPromptManager('amendment', { amendmentTemplate: 'Define abbreviations in each standalone passage. {selection}' }),
    });
    expect(result.amendment).toBe(repeated);
    expect(send).toHaveBeenCalledTimes(2);
    expect(logger).toHaveBeenCalledWith(expect.stringContaining('retains a repeated definition of CI'), 'warning');
  });

  test('repeating a definition already in the source costs no repair request', async () => {
    const caption = mockChunk('caption', repeated, 20, 20);
    const send = jest.fn().mockResolvedValue(repeated);
    const [result] = await processChunksParallel([caption], {
      documentContext, config: {}, sendMessagesFn: send, promptManager: mockPromptManager(), log,
    });
    expect(result.amendment).toBe(repeated);
    expect(send).toHaveBeenCalledTimes(1);
  });

  test('instructs the model to keep uneditable paragraphs verbatim and restores them if altered', async () => {
    const mixed = {
      id: 'chunk-ro',
      startIndex: 0,
      endIndex: 1,
      tokenCount: 40,
      sectionTitle: '',
      overlapBefore: '',
      paragraphs: [
        { index: 0, text: 'Editable sentence.', protectedSpans: [] },
        { index: 1, text: 'Protected paragraph.', protectedSpans: [], uneditable: true, protectionReasons: ['pPrChange'] },
      ],
    };
    const send = jest.fn(async (_config, messages) => {
      const prompt = messages.at(-1).content;
      expect(prompt).toContain('Read-only paragraph(s) 2');
      return '⟦CLARIC_PARAGRAPH_1⟧Polished sentence.⟦/CLARIC_PARAGRAPH_1⟧\n'
        + '⟦CLARIC_PARAGRAPH_2⟧Altered protected paragraph.⟦/CLARIC_PARAGRAPH_2⟧';
    });
    const logger = jest.fn();
    const [result] = await processChunksParallel([mixed], {
      documentContext: mockDocumentContext(), config: {}, sendMessagesFn: send,
      promptManager: mockPromptManager('amendment'), log: logger,
    });
    expect(send).toHaveBeenCalledTimes(1);
    expect(result.status).toBe('fulfilled');
    expect(result.amendment).toBe('Polished sentence.\nProtected paragraph.');
    expect(logger).toHaveBeenCalledWith(expect.stringContaining('Preserved 1 read-only protected paragraph(s) verbatim: Paragraph 2 (pPrChange)'), 'info');
  });
});
