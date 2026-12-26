/**
 * Specs for the tool-calling stack's pure layers:
 *   - tool-registry.js: defineTool + buildToolLoopSystemPrompt
 *   - tool-loop.js: runToolLoop protocol behavior
 *
 * The loop's send/execute are injected fakes — no LLM, no Word.
 */

const {
    defineTool, buildToolLoopSystemPrompt, FINISH_TOOL, TOOL_LOOP_LIMITS,
} = require('../src/lib/tool-registry.js');
const { runToolLoop } = require('../src/lib/tool-loop.js');

const TOOLS = [
    defineTool({ name: 'set_cell', description: 'Set one cell.', argsExample: { row: 1, col: 1, text: 'x' } }),
    defineTool({ name: 'get_state', description: 'Read the grid.' }),
];

describe('defineTool', () => {
    test('normalizes and freezes a spec', () => {
        const spec = defineTool({ name: 'do_thing', description: 'Does a thing.', argsExample: { a: 1 } });
        expect(spec.name).toBe('do_thing');
        expect(Object.isFrozen(spec)).toBe(true);
    });

    test('rejects names that are not snake_case identifiers', () => {
        expect(() => defineTool({ name: 'Do Thing' })).toThrow(/Invalid tool name/);
        expect(() => defineTool({ name: '' })).toThrow(/Invalid tool name/);
        expect(() => defineTool({ name: '1bad' })).toThrow(/Invalid tool name/);
    });
});

describe('buildToolLoopSystemPrompt', () => {
    test('embeds the protocol, tools, examples, and step budget', () => {
        const prompt = buildToolLoopSystemPrompt(TOOLS, { maxSteps: 7 });
        expect(prompt).toContain('EXACTLY ONE JSON object');
        expect(prompt).toContain(`{"tool":"${FINISH_TOOL}","args":{"summary":"`);
        expect(prompt).toContain('### set_cell');
        expect(prompt).toContain('### get_state');
        expect(prompt).toContain('{"tool":"set_cell","args":{"row":1,"col":1,"text":"x"}}');
        expect(prompt).toContain('at most 7 tool calls');
    });

    test('defaults to the standard step budget', () => {
        expect(buildToolLoopSystemPrompt(TOOLS)).toContain(
            `at most ${TOOL_LOOP_LIMITS.MAX_STEPS_DEFAULT} tool calls`);
    });
});

describe('runToolLoop', () => {
    function makeLoop({ replies, execute } = {}) {
        const sent = [];
        const send = async (messages) => {
            sent.push(messages.map((m) => ({ role: m.role, content: m.content })));
            const reply = replies[Math.min(sent.length - 1, replies.length - 1)];
            if (reply instanceof Error) throw reply;
            return reply;
        };
        return { send, sent };
    }

    test('prior user and assistant messages precede the task exactly once on every send', async () => {
        const conversationHistory = Object.freeze([
            Object.freeze({ role: 'user', content: 'Use the second option.' }),
            Object.freeze({ role: 'assistant', content: 'The second option is blue. [TOOL-LOOP-HISTORY-NOTE]' }),
        ]);
        const { send, sent } = makeLoop({ replies: [
            '{"tool":"get_state","args":{}}',
            '{"tool":"finish","args":{"summary":"done"}}',
        ] });
        await runToolLoop({
            systemPrompt: 'SYS', taskPrompt: 'Apply it', conversationHistory, tools: TOOLS,
            execute: async () => ({ ok: true, result: { grid: 'current' } }), send,
        });
        const prefix = [
            { role: 'system', content: 'SYS' }, ...conversationHistory,
            { role: 'user', content: 'Apply it\n\nBegin.' },
        ];
        expect(sent[0]).toEqual(prefix);
        expect(sent[1].slice(0, 4)).toEqual(prefix);
        expect(sent[1]).toHaveLength(6);
        expect(sent[1][4].role).toBe('assistant');
        expect(JSON.parse(sent[1][5].content).result.grid).toBe('current');
    });

    test('initial budget eviction removes a whole prior turn but keeps the latest conversation', async () => {
        const conversationHistory = [
            { role: 'user', content: 'old question ' + 'q'.repeat(220000) },
            { role: 'assistant', content: 'old answer ' + 'a'.repeat(40000) },
            { role: 'user', content: 'new question' },
            { role: 'assistant', content: 'new answer' },
        ];
        const { send, sent } = makeLoop({ replies: ['{"tool":"finish","args":{"summary":"done"}}'] });
        await runToolLoop({
            systemPrompt: 'S'.repeat(65536), taskPrompt: 'T'.repeat(65536),
            conversationHistory, tools: TOOLS, execute: jest.fn(), send,
        });
        expect(sent[0][0].role).toBe('system');
        expect(sent[0].slice(1, 3)).toEqual(conversationHistory.slice(2));
        expect(sent[0][3].content).toBe('T'.repeat(65536) + '\n\nBegin.');
        expect(JSON.parse(sent[0][4].content).note).toContain('2 earlier message(s) dropped');
        expect(sent[0]).toHaveLength(5);
        expect(conversationHistory).toHaveLength(4);
    });

    test.each([false, true])('history eviction preserves bounds and the latest complete tool exchange (images=%s)', async (images) => {
        const conversationHistory = Array.from({ length: 3 }, (_, turn) => [
            { role: 'user', content: `question ${turn} ` + 'q'.repeat(10000) },
            { role: 'assistant', content: `answer ${turn} ` + 'a'.repeat(10000) },
        ]).flat();
        const replies = Array.from({ length: 5 }, (_, step) => JSON.stringify({
            tool: 'set_cell', args: { row: step + 1, text: 'r'.repeat(65000) },
        }));
        const { send, sent } = makeLoop({ replies });
        const dataUrl = 'data:image/png;base64,' + 'A'.repeat(TOOL_LOOP_LIMITS.MAX_ATTACHMENT_CHARS - 22);
        await runToolLoop({
            systemPrompt: 'S'.repeat(65536), taskPrompt: 'T'.repeat(65536),
            conversationHistory, tools: TOOLS, send, maxSteps: replies.length,
            execute: async (_name, args) => ({
                ok: true, result: { row: args.row, blob: 'z'.repeat(65000) },
                ...(images ? { attachments: [{ dataUrl }] } : {}),
            }),
        });
        sent.forEach((messages, step) => {
            let text = 0;
            let wire = 0;
            for (const message of messages) {
                if (typeof message.content === 'string') {
                    text += message.content.length;
                    wire += message.content.length;
                } else {
                    for (const part of message.content) {
                        text += (part.text || '').length;
                        wire += (part.text || '').length + (part.image_url?.url || '').length;
                    }
                }
            }
            expect(text).toBeLessThanOrEqual(TOOL_LOOP_LIMITS.MAX_TRANSCRIPT_CHARS);
            expect(wire).toBeLessThanOrEqual(TOOL_LOOP_LIMITS.MAX_REQUEST_CHARS);
            expect(messages[0]).toEqual({ role: 'system', content: 'S'.repeat(65536) });
            expect(messages.filter((m) => m.content === 'T'.repeat(65536) + '\n\nBegin.')).toHaveLength(1);
            if (step > 0) {
                expect(messages[messages.length - 2]).toEqual({ role: 'assistant', content: replies[step - 1] });
                const observation = messages[messages.length - 1].content;
                expect(JSON.parse(images ? observation[0].text : observation).result.row).toBe(step);
                expect(messages.filter((m) => typeof m.content === 'string'
                    && m.content.includes('[TOOL-LOOP-HISTORY-NOTE]'))).toHaveLength(1);
            }
            for (let turn = 0; turn < 3; turn++) {
                expect(messages.some((m) => m.content === conversationHistory[turn * 2].content))
                    .toBe(messages.some((m) => m.content === conversationHistory[turn * 2 + 1].content));
            }
        });
    });

    test('happy path: one tool call, then finish; observations appended', async () => {
        const { send, sent } = makeLoop({
            replies: [
                '{"tool":"set_cell","args":{"row":1,"col":1,"text":"x"}}',
                '{"tool":"finish","args":{"summary":"set one cell"}}',
            ],
        });
        const execute = jest.fn(async () => ({ ok: true, result: { set: 'R1C1' } }));

        const out = await runToolLoop({
            systemPrompt: 'SYS', taskPrompt: 'TASK', tools: TOOLS, execute, send,
        });

        expect(out.finished).toBe(true);
        expect(out.reason).toBe('finish');
        expect(out.steps).toBe(2);
        expect(out.summary).toBe('set one cell');
        expect(out.calls).toEqual([{ tool: 'set_cell', ok: true }]);
        expect(execute).toHaveBeenCalledWith('set_cell', { row: 1, col: 1, text: 'x' });

        // History alternates and carries the observation between the calls.
        expect(sent[1]).toEqual([
            { role: 'system', content: 'SYS' },
            { role: 'user', content: 'TASK\n\nBegin.' },
            { role: 'assistant', content: '{"tool":"set_cell","args":{"row":1,"col":1,"text":"x"}}' },
            { role: 'user', content: JSON.stringify({ ok: true, result: { set: 'R1C1' } }) },
        ]);
    });

    test('non-JSON reply becomes an error observation and the model recovers', async () => {
        const { send, sent } = makeLoop({
            replies: [
                'Sure! I will set the cell now.',  // protocol violation
                '{"tool":"set_cell","args":{"row":1,"col":1,"text":"x"}}',
                '{"tool":"finish","args":{"summary":"done"}}',
            ],
        });
        const out = await runToolLoop({
            systemPrompt: 'SYS', taskPrompt: 'TASK', tools: TOOLS,
            execute: async () => ({ ok: true, result: {} }), send,
        });

        expect(out.finished).toBe(true);
        expect(out.steps).toBe(3);
        const observation = JSON.parse(sent[1][3].content);
        expect(observation.ok).toBe(false);
        expect(observation.error).toMatch(/Protocol violation/);
    });

    test('unknown tool and bad args shape become error observations', async () => {
        const { send, sent } = makeLoop({
            replies: [
                '{"tool":"nope","args":{}}',
                '{"tool":"set_cell","args":"not an object"}',
                '{"tool":"finish","args":{"summary":"ok"}}',
            ],
        });
        const out = await runToolLoop({
            systemPrompt: 'SYS', taskPrompt: 'TASK', tools: TOOLS,
            execute: async () => ({ ok: true, result: {} }), send,
        });

        expect(out.finished).toBe(true);
        const unknownObs = JSON.parse(sent[1][3].content);
        expect(unknownObs.error).toMatch(/Unknown tool "nope"/);
        // Non-object args are coerced to {} — execute still ran.
        expect(out.calls).toEqual([{ tool: 'set_cell', ok: true }]);
    });

    test('execute throwing becomes an error observation, not a loop crash', async () => {
        const { send, sent } = makeLoop({
            replies: [
                '{"tool":"set_cell","args":{}}',
                '{"tool":"finish","args":{"summary":"recovered"}}',
            ],
        });
        const out = await runToolLoop({
            systemPrompt: 'SYS', taskPrompt: 'TASK', tools: TOOLS,
            execute: async () => { throw new Error('boom'); }, send,
        });

        expect(out.finished).toBe(true);
        expect(out.calls).toEqual([{ tool: 'set_cell', ok: false }]);
        const obs = JSON.parse(sent[1][3].content);
        expect(obs.error).toMatch(/boom/);
    });

    test('step limit stops the loop unfinished', async () => {
        const { send } = makeLoop({
            replies: ['{"tool":"get_state","args":{}}'],  // repeated forever
        });
        const onStep = jest.fn();
        const out = await runToolLoop({
            systemPrompt: 'SYS', taskPrompt: 'TASK', tools: TOOLS,
            execute: async () => ({ ok: true, result: {} }), send,
            maxSteps: 3, onStep,
        });

        expect(out.finished).toBe(false);
        expect(out.reason).toBe('step-limit');
        expect(out.steps).toBe(3);
        expect(onStep).toHaveBeenCalledTimes(6); // reply + observation per step
    });

    test('different tool objects in one reply are rejected before either can mutate the document', async () => {
        const { send, sent } = makeLoop({ replies: [
            '{"tool":"set_cell","args":{"text":"first"}}{"tool":"set_cell","args":{"text":"second"}}',
            '{"tool":"finish","args":{"summary":"no changes"}}',
        ] });
        const execute = jest.fn();
        const result = await runToolLoop({ systemPrompt: 'SYS', taskPrompt: 'TASK', tools: TOOLS, send, execute });
        expect(result.finished).toBe(true);
        expect(execute).not.toHaveBeenCalled();
        expect(sent[1][3].content).toContain('multiple different tool calls');
    });

    test('identical duplicate JSON tool objects execute once', async () => {
        const json = '{"tool":"set_cell","args":{"text":"same"}}';
        const { send } = makeLoop({ replies: [json + json, '{"tool":"finish","args":{"summary":"done"}}'] });
        const execute = jest.fn(async () => ({ ok: true }));
        await runToolLoop({ systemPrompt: 'SYS', taskPrompt: 'TASK', tools: TOOLS, send, execute });
        expect(execute).toHaveBeenCalledTimes(1);
    });

    test('pre-aborted signal rejects with AbortError', async () => {
        const controller = new AbortController();
        controller.abort();
        const { send } = makeLoop({ replies: ['{}'] });
        await expect(runToolLoop({
            systemPrompt: 'SYS', taskPrompt: 'TASK', tools: TOOLS,
            execute: async () => ({ ok: true }), send, signal: controller.signal,
        })).rejects.toMatchObject({ name: 'AbortError' });
    });

    test('transport errors propagate to the caller', async () => {
        const { send } = makeLoop({ replies: [new Error('HTTP 500: boom')] });
        await expect(runToolLoop({
            systemPrompt: 'SYS', taskPrompt: 'TASK', tools: TOOLS,
            execute: async () => ({ ok: true }), send,
        })).rejects.toThrow(/HTTP 500/);
    });

    test('markdown-fenced tool calls parse (small-model tolerance)', async () => {
        const { send } = makeLoop({
            replies: [
                '```json\n{"tool":"set_cell","args":{"row":2,"col":1,"text":"y"}}\n```',
                '{"tool":"finish","args":{"summary":"ok"}}',
            ],
        });
        const out = await runToolLoop({
            systemPrompt: 'SYS', taskPrompt: 'TASK', tools: TOOLS,
            execute: async () => ({ ok: true, result: {} }), send,
        });
        expect(out.calls).toEqual([{ tool: 'set_cell', ok: true }]);
    });

    test('observations with attachments become multimodal content arrays', async () => {
        const { send, sent } = makeLoop({
            replies: [
                '{"tool":"get_state","args":{}}',
                '{"tool":"finish","args":{"summary":"seen"}}',
            ],
        });
        const dataUrl = 'data:image/png;base64,iVBORw0KGgo=';
        const out = await runToolLoop({
            systemPrompt: 'SYS', taskPrompt: 'TASK', tools: TOOLS,
            execute: async () => ({
                ok: true,
                result: { seen: true },
                attachments: [{ dataUrl }, { dataUrl: '' }],  // empty entries dropped
            }),
            send,
        });

        expect(out.finished).toBe(true);
        const observation = sent[1][3];
        expect(Array.isArray(observation.content)).toBe(true);
        // Text part carries the JSON body WITHOUT the attachment bytes.
        const textPart = observation.content[0];
        expect(textPart.type).toBe('text');
        expect(JSON.parse(textPart.text)).toEqual({ ok: true, result: { seen: true } });
        // One image_url part per valid attachment.
        expect(observation.content[1]).toEqual({ type: 'image_url', image_url: { url: dataUrl } });
        expect(observation.content).toHaveLength(2);
    });

    test('one oversized image attachment is omitted before the next send', async () => {
        const { send, sent } = makeLoop({
            replies: [
                '{"tool":"get_state","args":{}}',
                '{"tool":"finish","args":{"summary":"continued without image"}}',
            ],
        });
        const oversized = 'data:image/png;base64,' + 'A'.repeat(
            TOOL_LOOP_LIMITS.MAX_ATTACHMENT_CHARS + 1);

        const out = await runToolLoop({
            systemPrompt: 'SYS', taskPrompt: 'TASK', tools: TOOLS,
            execute: async () => ({ ok: true, result: { seen: false }, attachments: [{ dataUrl: oversized }] }),
            send,
        });

        expect(out.reason).toBe('finish');
        const observation = sent[1][3];
        expect(typeof observation.content).toBe('string');
        const body = JSON.parse(observation.content);
        expect(body.attachmentWarning).toMatch(/omitted/);
        expect(observation.content.length).toBeLessThan(TOOL_LOOP_LIMITS.MAX_OBSERVATION_CHARS);
    });

    test('plain observations stay JSON strings (no behavior change)', async () => {
        const { send, sent } = makeLoop({
            replies: [
                '{"tool":"get_state","args":{}}',
                '{"tool":"finish","args":{"summary":"ok"}}',
            ],
        });
        await runToolLoop({
            systemPrompt: 'SYS', taskPrompt: 'TASK', tools: TOOLS,
            execute: async () => ({ ok: true, result: {}, attachments: [] }),
            send,
        });
        expect(typeof sent[1][3].content).toBe('string');
        expect(JSON.parse(sent[1][3].content).ok).toBe(true);
    });

    // A model stuck re-issuing one call (typically a failing one) otherwise
    // burns the whole step budget and reports 'step-limit', hiding the reason.
    describe('consecutive-repeat guard', () => {
        test('MAX_REPEATED_CALLS identical calls end the loop early with repeat-limit', async () => {
            const { send } = makeLoop({
                replies: ['{"tool":"get_state","args":{}}'],  // same call forever
            });
            const execute = jest.fn(async () => ({ ok: false, error: 'still failing' }));
            const maxSteps = 12;

            const out = await runToolLoop({
                systemPrompt: 'SYS', taskPrompt: 'TASK', tools: TOOLS,
                execute, send, maxSteps,
            });

            expect(out.finished).toBe(false);
            expect(out.reason).toBe('repeat-limit');
            expect(out.summary).toBeNull();
            // Stopping early is the whole point: the step budget is not spent.
            expect(out.steps).toBeLessThan(maxSteps);
            expect(execute.mock.calls.length).toBeLessThan(maxSteps);
        });

        test('argument key order does not defeat the fingerprint', async () => {
            // Same tool, same args, different key order — the fingerprint sorts
            // keys, so these count as repeats.
            const { send } = makeLoop({
                replies: [
                    '{"tool":"set_cell","args":{"row":1,"col":2,"text":"x"}}',
                    '{"tool":"set_cell","args":{"text":"x","row":1,"col":2}}',
                    '{"tool":"set_cell","args":{"col":2,"text":"x","row":1}}',
                    '{"tool":"set_cell","args":{"row":1,"col":2,"text":"x"}}',
                ],
            });

            const out = await runToolLoop({
                systemPrompt: 'SYS', taskPrompt: 'TASK', tools: TOOLS,
                execute: async () => ({ ok: true, result: {} }), send, maxSteps: 12,
            });

            expect(out.reason).toBe('repeat-limit');
            expect(out.steps).toBeLessThan(12);
        });

        test('the repeat is reported through onStep before the loop returns', async () => {
            const { send } = makeLoop({ replies: ['{"tool":"get_state","args":{}}'] });
            const onStep = jest.fn();

            await runToolLoop({
                systemPrompt: 'SYS', taskPrompt: 'TASK', tools: TOOLS,
                execute: async () => ({ ok: true, result: {} }), send,
                maxSteps: 12, onStep,
            });

            const failures = onStep.mock.calls
                .map(([event]) => event)
                .filter((event) => event.ok === false);
            expect(failures.length).toBeGreaterThan(0);
            expect(failures[failures.length - 1].text).toMatch(/identical call/i);
        });

        test('varying arguments never trip the guard', async () => {
            const { send } = makeLoop({
                replies: [
                    '{"tool":"set_cell","args":{"row":1,"col":1,"text":"a"}}',
                    '{"tool":"set_cell","args":{"row":2,"col":1,"text":"b"}}',
                    '{"tool":"set_cell","args":{"row":3,"col":1,"text":"c"}}',
                    '{"tool":"set_cell","args":{"row":4,"col":1,"text":"d"}}',
                    '{"tool":"finish","args":{"summary":"filled four cells"}}',
                ],
            });

            const out = await runToolLoop({
                systemPrompt: 'SYS', taskPrompt: 'TASK', tools: TOOLS,
                execute: async () => ({ ok: true, result: {} }), send, maxSteps: 12,
            });

            expect(out.reason).toBe('finish');
            expect(out.calls).toHaveLength(4);
        });

        test('different nested arguments are not collapsed into one fingerprint', async () => {
            const nestedTool = defineTool({
                name: 'set_style', description: 'Set nested style.', argsExample: {},
            });
            const replies = [1, 2, 3, 4].map((width) => JSON.stringify({
                tool: 'set_style',
                args: { borders: { top: { type: 'solid', width } } },
            }));
            replies.push('{"tool":"finish","args":{"summary":"four styles"}}');
            const { send } = makeLoop({ replies });

            const out = await runToolLoop({
                systemPrompt: 'SYS', taskPrompt: 'TASK', tools: [nestedTool],
                execute: async () => ({ ok: true, result: {} }), send, maxSteps: 8,
            });

            expect(out.reason).toBe('finish');
            expect(out.calls).toHaveLength(4);
        });

        test('a repeat broken by a different call resets the counter', async () => {
            const { send } = makeLoop({
                replies: [
                    '{"tool":"get_state","args":{}}',
                    '{"tool":"get_state","args":{}}',
                    '{"tool":"set_cell","args":{"row":1,"col":1,"text":"x"}}',  // breaks the run
                    '{"tool":"get_state","args":{}}',
                    '{"tool":"get_state","args":{}}',
                    '{"tool":"finish","args":{"summary":"done"}}',
                ],
            });

            const out = await runToolLoop({
                systemPrompt: 'SYS', taskPrompt: 'TASK', tools: TOOLS,
                execute: async () => ({ ok: true, result: {} }), send, maxSteps: 12,
            });

            // Neither run of two reaches MAX_REPEATED_CALLS, so the loop finishes.
            expect(out.reason).toBe('finish');
            expect(out.calls).toHaveLength(5);
        });
    });

    // The transcript is trimmed before each send so the request about to go out
    // stays within budget. System prompt and task are never evicted.
    describe('transcript eviction', () => {
        /** Total characters across a sent messages array. */
        function totalChars(messages) {
            return messages.reduce((sum, m) => sum + (typeof m.content === 'string'
                ? m.content.length
                : 0), 0);
        }

        /** An observation big enough that a few of them bust the budget. */
        function makeHugeExecute() {
            const filler = 'z'.repeat(Math.ceil(TOOL_LOOP_LIMITS.MAX_TRANSCRIPT_CHARS / 3));
            return async () => ({ ok: true, result: { blob: filler } });
        }

        function varyingReplies(count = 8) {
            return Array.from({ length: count }, (_, i) =>
                `{"tool":"set_cell","args":{"row":${i + 1},"col":1,"text":"x"}}`);
        }

        test('every send stays within the transcript budget despite huge observations', async () => {
            const { send, sent } = makeLoop({ replies: varyingReplies() });

            await runToolLoop({
                systemPrompt: 'SYS', taskPrompt: 'TASK', tools: TOOLS,
                execute: makeHugeExecute(), send, maxSteps: 8,
            });

            expect(sent.length).toBeGreaterThan(3);
            for (const messages of sent) {
                expect(totalChars(messages)).toBeLessThanOrEqual(TOOL_LOOP_LIMITS.MAX_TRANSCRIPT_CHARS);
            }
        });

        test('the system prompt and task survive every eviction', async () => {
            const { send, sent } = makeLoop({ replies: varyingReplies() });

            await runToolLoop({
                systemPrompt: 'SYS', taskPrompt: 'TASK', tools: TOOLS,
                execute: makeHugeExecute(), send, maxSteps: 8,
            });

            for (const messages of sent) {
                expect(messages[0]).toEqual({ role: 'system', content: 'SYS' });
                expect(messages[1]).toEqual({ role: 'user', content: 'TASK\n\nBegin.' });
            }
        });

        test('a placeholder tells the model its early history was dropped', async () => {
            const { send, sent } = makeLoop({ replies: varyingReplies() });

            await runToolLoop({
                systemPrompt: 'SYS', taskPrompt: 'TASK', tools: TOOLS,
                execute: makeHugeExecute(), send, maxSteps: 8,
            });

            const lastSent = sent[sent.length - 1];
            const placeholder = lastSent.find((m) => typeof m.content === 'string'
                && m.content.includes('dropped to stay within the context budget'));
            expect(placeholder).toBeDefined();
            expect(placeholder.role).toBe('user');
            // It sits right after the preserved head, where the old turns were.
            expect(lastSent.indexOf(placeholder)).toBe(2);
            // It must not imply the dropped calls never ran.
            const note = JSON.parse(placeholder.content).note;
            expect(note).toMatch(/DID run/);
        });

        test('a small transcript is never evicted and carries no placeholder', async () => {
            const { send, sent } = makeLoop({
                replies: [
                    '{"tool":"get_state","args":{}}',
                    '{"tool":"finish","args":{"summary":"done"}}',
                ],
            });

            await runToolLoop({
                systemPrompt: 'SYS', taskPrompt: 'TASK', tools: TOOLS,
                execute: async () => ({ ok: true, result: { small: true } }), send,
            });

            const lastSent = sent[sent.length - 1];
            expect(lastSent).toHaveLength(4);  // system, task, assistant, observation
            for (const m of lastSent) {
                expect(m.content).not.toContain('context budget');
            }
        });
    });

    describe('DSML normalization, protocol retries and superseded observations', () => {
        test('parses DeepSeek fullwidth and ASCII DSML tool calls with args JSON', async () => {
            const dsmlFullwidth = '<｜｜DSML｜｜ calls>\n'
                + '<｜｜DSML｜｜ invoke name="set_cell">\n'
                + '<｜｜DSML｜｜ parameter name="args" string="false">{"row": 2, "col": 3, "text": "hello"}</｜｜DSML｜｜ parameter>\n'
                + '</｜｜DSML｜｜ invoke>\n'
                + '</｜｜DSML｜｜ calls>';
            const dsmlNamedParams = '<|DSML|invoke name="set_cell">'
                + '<|DSML|parameter name="row" string="false">4</|DSML|parameter>'
                + '<|DSML|parameter name="text" string="true">world</|DSML|parameter>'
                + '</|DSML|invoke>';
            const { send } = makeLoop({
                replies: [dsmlFullwidth, dsmlNamedParams, '{"tool":"finish","args":{"summary":"ok"}}'],
            });
            const execute = jest.fn(async () => ({ ok: true, result: {} }));
            const out = await runToolLoop({
                systemPrompt: 'SYS', taskPrompt: 'TASK', tools: TOOLS, execute, send,
            });
            expect(out.finished).toBe(true);
            expect(execute).toHaveBeenNthCalledWith(1, 'set_cell', { row: 2, col: 3, text: 'hello' });
            expect(execute).toHaveBeenNthCalledWith(2, 'set_cell', { row: 4, text: 'world' });
        });

        test('rejects multiple different DSML calls in a single reply', async () => {
            const multiDsml = '<｜DSML｜invoke name="set_cell"><｜DSML｜parameter name="args" string="false">{"row":1}</｜DSML｜parameter></｜DSML｜invoke>'
                + '<｜DSML｜invoke name="set_cell"><｜DSML｜parameter name="args" string="false">{"row":2}</｜DSML｜parameter></｜DSML｜invoke>';
            const { send, sent } = makeLoop({
                replies: [multiDsml, '{"tool":"finish","args":{"summary":"ok"}}'],
            });
            const execute = jest.fn();
            const out = await runToolLoop({
                systemPrompt: 'SYS', taskPrompt: 'TASK', tools: TOOLS, execute, send,
            });
            expect(out.finished).toBe(true);
            expect(execute).not.toHaveBeenCalled();
            expect(sent[1][3].content).toContain('multiple different tool calls');
        });

        test('maxProtocolRetries keeps format hiccups from consuming execution steps while bounding consecutive failures', async () => {
            const { send, sent } = makeLoop({
                replies: [
                    'not json',
                    '{"tool":"unknown_tool","args":{}}',
                    '{"tool":"set_cell","args":{"row":1,"col":1,"text":"a"}}',
                    '{"tool":"finish","args":{"summary":"done"}}',
                ],
            });
            const execute = jest.fn(async () => ({ ok: true, result: {} }));
            const out = await runToolLoop({
                systemPrompt: 'SYS', taskPrompt: 'TASK', tools: TOOLS, execute, send,
                maxSteps: 2, maxProtocolRetries: 4,
            });
            expect(out.finished).toBe(true);
            expect(out.steps).toBe(4);
            expect(JSON.parse(sent[1][3].content).remainingSteps).toBe(2);

            // Three consecutive protocol failures still consume steps and terminate cleanly.
            const stuck = makeLoop({ replies: ['bad json'] });
            const aborted = await runToolLoop({
                systemPrompt: 'SYS', taskPrompt: 'TASK', tools: TOOLS,
                execute: jest.fn(), send: stuck.send, maxSteps: 1, maxProtocolRetries: 4,
            });
            expect(aborted.finished).toBe(false);
            expect(aborted.reason).toBe('step-limit');
            expect(aborted.steps).toBe(3);
        });

        test('supersedesKey collapses earlier observations with the same key', async () => {
            const { send, sent } = makeLoop({
                replies: [
                    '{"tool":"get_state","args":{"v":1}}',
                    '{"tool":"get_state","args":{"v":2}}',
                    '{"tool":"finish","args":{"summary":"done"}}',
                ],
            });
            const execute = jest.fn(async (_name, args) => ({
                ok: true, result: { version: args.v, payload: `DATA_${args.v}` }, supersedesKey: 'draft_snapshot',
            }));
            const out = await runToolLoop({
                systemPrompt: 'SYS', taskPrompt: 'TASK', tools: TOOLS, execute, send,
            });
            expect(out.finished).toBe(true);
            // Before the second call, the first observation is intact.
            expect(sent[1][3].content).toContain('DATA_1');
            // After the second call, the first observation is superseded and the second is kept in full.
            expect(sent[2][3].content).not.toContain('DATA_1');
            expect(JSON.parse(sent[2][3].content)).toMatchObject({ ok: true, superseded: true });
            expect(sent[2][5].content).toContain('DATA_2');
            expect(JSON.parse(sent[2][5].content).supersedesKey).toBeUndefined();
        });
    });
});
