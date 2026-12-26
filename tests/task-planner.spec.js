/**
 * Task planner tests: the JSON contract between the planner LLM and the
 * compound-turn executor. parsePlan must tolerate fences/prose and enforce
 * the task-type allowlist so only known pipelines get dispatched.
 */

const { buildPlanMessages, buildPlanReviewPrompt, parsePlan, parseCapabilityPlan, inspectPlanReview } = require('../src/lib/task-planner.js');

describe('parsePlan', () => {
  test('native page layout is executable in both planner and independent review', () => {
    expect(parsePlan('[{"type":"page_layout","scope":"document","instruction":"去掉文档中的行号"}]'))
      .toEqual([{ type: 'page_layout', scope: 'document', instruction: '去掉文档中的行号' }]);
    const [system] = buildPlanMessages('去掉文档中的行号', { hasSelection: true });
    expect(system.content).toContain('Do not route these to format or mark them unsupported');
    expect(buildPlanReviewPrompt()).toContain('WordApiDesktop 1.3');
  });
  test('parses a bare JSON task array', () => {
    const tasks = parsePlan('[{"type":"insert","instruction":"增加标题"},{"type":"edit","instruction":"深度润色"}]');
    expect(tasks).toEqual([
      { type: 'insert', instruction: '增加标题' },
      { type: 'edit', instruction: '深度润色' },
    ]);
  });

  test('accepts the table task type', () => {
    const tasks = parsePlan('[{"type":"table","instruction":"在文档末尾插入一个三行三列的表格"}]');
    expect(tasks).toEqual([{ type: 'table', instruction: '在文档末尾插入一个三行三列的表格' }]);
  });

  test('includes native comment deletion in the executable capability catalog', () => {
    expect(parsePlan('[{"type":"comment_management","instruction":"delete all comments"}]'))
      .toEqual([{ type: 'comment_management', instruction: 'delete all comments' }]);
    const [system] = buildPlanMessages('delete all comments', { hasSelection: true, hasTextSelection: true });
    expect(system.content).toContain('Never substitute a prose rewrite for a comment action');
    expect(system.content).toContain('A text selection is context, not permission to rewrite it');
  });

  test('accepts the document-scope image/table management task types', () => {
    const tasks = parsePlan('[{"type":"image_management","instruction":"给所有图片加上标题"},{"type":"table_management","instruction":"把表格改成三线表样式"}]');
    expect(tasks).toEqual([
      { type: 'image_management', instruction: '给所有图片加上标题' },
      { type: 'table_management', instruction: '把表格改成三线表样式' },
    ]);
  });

  test('strips code fences and tolerates surrounding prose', () => {
    const tasks = parsePlan('Sure:\n```json\n[{"type":"qa","instruction":"总结全文"}]\n```\nDone.');
    expect(tasks).toEqual([{ type: 'qa', instruction: '总结全文' }]);
  });

  test('invalid JSON returns null with a warning', () => {
    const log = jest.fn();
    expect(parsePlan('[{oops}]', log)).toBeNull();
    expect(log).toHaveBeenCalledWith(expect.stringContaining('not valid JSON'), 'warning');
  });

  test('no JSON array returns null with a warning', () => {
    const log = jest.fn();
    expect(parsePlan('I cannot decompose that.', log)).toBeNull();
    expect(log).toHaveBeenCalledWith(expect.stringContaining('no JSON array'), 'warning');
  });

  test('empty / nullish input returns null', () => {
    expect(parsePlan('')).toBeNull();
    expect(parsePlan(null)).toBeNull();
    expect(parsePlan(undefined)).toBeNull();
  });

  test('an empty task array returns null (caller falls back)', () => {
    const log = jest.fn();
    expect(parsePlan('[]', log)).toBeNull();
    expect(log).toHaveBeenCalledWith(expect.stringContaining('no valid tasks'), 'warning');
  });

  test('unknown task types reject the entire plan rather than dropping a requirement', () => {
    const log = jest.fn();
    const tasks = parsePlan('[{"type":"delete","instruction":"删掉全文"},{"type":"format","instruction":"全文居中"}]', log);
    expect(tasks).toBeNull();
    expect(log).toHaveBeenCalledWith(expect.stringContaining('unknown type'), 'warning');
  });

  test('tasks with empty instructions reject the plan', () => {
    const log = jest.fn();
    const tasks = parsePlan('[{"type":"edit","instruction":"  "},{"type":"append","instruction":"续写结尾"}]', log);
    expect(tasks).toBeNull();
    expect(log).toHaveBeenCalledWith(expect.stringContaining('empty instruction'), 'warning');
  });

  test('malformed entries reject the plan without coercing instructions', () => {
    const tasks = parsePlan('[null,"x",{"type":"edit","instruction":42}]');
    expect(tasks).toBeNull();
  });

  test('too many tasks reject the plan without truncating it', () => {
    const log = jest.fn();
    const many = Array.from({ length: 8 }, (_, i) => ({ type: 'format', instruction: `task ${i}` }));
    const tasks = parsePlan(JSON.stringify(many), log);
    expect(tasks).toBeNull();
    expect(log).toHaveBeenCalledWith(expect.stringContaining('exceeds 6'), 'warning');
  });

  test('long instructions retain constraints and over-limit instructions are rejected', () => {
    const log = jest.fn();
    const tasks = parsePlan(JSON.stringify([{ type: 'edit', instruction: 'x'.repeat(600) }]), log);
    expect(tasks[0].instruction).toHaveLength(600);
    expect(parsePlan(JSON.stringify([{ type: 'edit', instruction: 'x'.repeat(4001) }]), log)).toBeNull();
    expect(log).toHaveBeenCalledWith(expect.stringContaining('exceeds 4000'), 'warning');
  });
});

describe('buildPlanMessages', () => {
  test('sends the instruction as user data and lists capabilities in the system contract', () => {
    const instruction = '增加标题，并深度润色修改';
    const [system, user] = buildPlanMessages(instruction, { hasSelection: false });
    expect(system.role).toBe('system');
    expect(user.role).toBe('user');
    expect(JSON.parse(user.content)).toEqual({ originalRequest: instruction, requestContext: [] });
    const p = system.content;
    for (const type of ['"insert"', '"format"', '"edit"', '"append"', '"table"', '"illustration"', '"qa"']) {
      expect(p).toContain(type);
    }
    // Document-scope image/table management are planner-recognizable too.
    for (const type of ['"image_management"', '"table_management"']) {
      expect(p).toContain(type);
    }
    expect(p).toContain('Return ONLY one JSON object');
    expect(p).toContain('"requirements"');
    expect(p).toContain('"unsupported"');
  });

  test('states the selection context both ways', () => {
    const [selected] = buildPlanMessages('x', { hasSelection: true, hasTextSelection: true });
    const [unselected] = buildPlanMessages('x', { hasSelection: false });
    expect(selected.content).toContain('has a text selection');
    expect(unselected.content).toContain('NO text selection');
  });

  test('the OUTPUT CONTRACT enum accepts every TASK_TYPE the parser allows', () => {
    // Regression: the contract enum used to omit image_management /
    // table_management while the CAPABILITIES section taught them, so a
    // contract-obeying model could never emit those two task types and the
    // corresponding compound sub-tasks misrouted.
    const [{ content }] = buildPlanMessages('x', { hasSelection: false });
    const contract = content.slice(content.indexOf('OUTPUT CONTRACT'));
    expect(contract).toContain('document_edit|insert|format|page_layout|header_footer|edit|append|table|illustration|image_management|table_management|qa');
    // And no type known to the parser is missing from the enum.
    for (const type of [
      'insert', 'format', 'edit', 'append', 'table', 'illustration', 'qa',
      'image_management', 'table_management',
    ]) {
      expect(contract).toContain(type);
    }
  });
});

test('document editing plans preserve dependency, resource and artifact references', () => {
  expect(parsePlan(JSON.stringify([
    { taskId: 'draft', type: 'document_edit', instruction: 'Integrate discussion', resources: ['body'] },
    { id: 'explain', type: 'qa', instruction: 'Explain the proposal', dependsOn: ['draft'], inputRefs: ['draft:0'] },
  ]))).toEqual([
    { taskId: 'draft', type: 'document_edit', instruction: 'Integrate discussion', resources: ['body'] },
    { taskId: 'explain', type: 'qa', instruction: 'Explain the proposal', dependsOn: ['draft'], inputRefs: ['draft:0'] },
  ]);
});

test.each([
  [{ taskId: 'a', type: 'edit', instruction: 'x', dependsOn: ['missing'] }],
  [{ taskId: 'a', type: 'edit', instruction: 'x', dependsOn: ['a'] }],
  [{ taskId: 'a', type: 'edit', instruction: 'x' }, { taskId: 'a', type: 'qa', instruction: 'y' }],
  [{ taskId: 'bad id', type: 'edit', instruction: 'x' }],
  [{ type: 'edit', instruction: 'x', resources: 'body' }],
  [{ type: 'edit', instruction: 'x', inputRefs: [42] }],
])('invalid graph metadata rejects the complete plan', (tasks) => {
  expect(parsePlan(JSON.stringify(tasks))).toBeNull();
});

describe('auditable capability plans', () => {
  const valid = () => ({
    requirements: [
      { id: 'r1', kind: 'action', outcome: 'document', text: 'Insert a discussion' },
      { id: 'r2', kind: 'action', outcome: 'document', text: 'Bold the new paragraph' },
      { id: 'r3', kind: 'constraint', text: 'Keep existing headings' },
    ],
    tasks: [{ taskId: 'draft', type: 'document_edit', instruction: 'Insert and bold the new discussion while keeping headings',
      covers: ['r1', 'r2', 'r3'], dependsOn: [] }], unsupported: [],
  });

  test('one shared draft accounts for prose, new-paragraph formatting and constraints', () => {
    expect(parseCapabilityPlan(JSON.stringify(valid()))).toMatchObject({
      requirements: expect.arrayContaining([{ id: 'r1', kind: 'action', outcome: 'document', text: 'Insert a discussion' }]),
      tasks: [{ taskId: 'draft', type: 'document_edit', covers: ['r1', 'r2', 'r3'] }], unsupported: [],
    });
  });

  test('an unsupported action is explicit and prevents a false covered task', () => {
    const plan = valid();
    plan.requirements.push({ id: 'r4', kind: 'action', outcome: 'document', text: 'Delete all footnotes' });
    plan.unsupported.push({ requirementId: 'r4', reason: 'No footnote deletion operation' });
    expect(parseCapabilityPlan(JSON.stringify(plan)).unsupported).toEqual(plan.unsupported);
    plan.unsupported = [];
    expect(parseCapabilityPlan(JSON.stringify(plan))).toBeNull();
  });

  test.each(['missing', 'duplicate-reference', 'wrong-effect', 'unknown', 'unsupported-cover'])('%s coverage is rejected', (kind) => {
    const plan = valid();
    if (kind === 'missing') plan.tasks[0].covers = ['r1', 'r3'];
    if (kind === 'duplicate-reference') plan.tasks[0].covers.push('r2');
    if (kind === 'wrong-effect') { plan.tasks[0].type = 'qa'; }
    if (kind === 'unknown') plan.tasks[0].type = 'footnotes';
    if (kind === 'unsupported-cover') { plan.unsupported = [{ requirementId: 'r2', reason: 'No support' }]; }
    expect(parseCapabilityPlan(JSON.stringify(plan))).toBeNull();
  });

  test('body and table tasks can jointly cover whole-document whitespace cleanup', () => {
    const plan = {
      requirements: [{ id: 'spaces', kind: 'action', outcome: 'document', text: '清理多余的空格' },
        { id: 'borders', kind: 'action', outcome: 'document', text: '表格修改为三线格' },
        { id: 'scope', kind: 'constraint', text: '处理范围为全文' }],
      tasks: [{ taskId: 'body', type: 'edit', scope: 'document', instruction: '清理全文正文的多余空格', covers: ['spaces', 'scope'] },
        { taskId: 'tables', type: 'table_management', scope: 'document', instruction: '清理表格单元格多余空格并改为三线表',
          covers: ['spaces', 'borders', 'scope'], dependsOn: ['body'] }], unsupported: [],
    };
    expect(parseCapabilityPlan(JSON.stringify(plan))).toMatchObject({ tasks: plan.tasks });
    // Shared coverage still cannot disguise an answer as a document write.
    plan.tasks[1].type = 'qa';
    expect(parseCapabilityPlan(JSON.stringify(plan))).toBeNull();
  });

  test('two tasks of the same capability cannot both cover one action', () => {
    const plan = valid();
    plan.tasks.push({ ...plan.tasks[0], taskId: 'copy', covers: ['r1'] });
    expect(parseCapabilityPlan(JSON.stringify(plan))).toBeNull();
    // A constraint may still bind several tasks of one capability.
    plan.requirements.push({ id: 'r4', kind: 'action', outcome: 'document', text: 'Add a closing paragraph' });
    plan.tasks[1].covers = ['r3', 'r4'];
    expect(parseCapabilityPlan(JSON.stringify(plan))).toMatchObject({ tasks: [{ covers: ['r1', 'r2', 'r3'] }, { covers: ['r3', 'r4'] }] });
  });

  test('scope survives parsing and invalid scope values reject the plan', () => {
    const plan = valid();
    plan.tasks[0].scope = 'document';
    expect(parseCapabilityPlan(JSON.stringify(plan)).tasks[0].scope).toBe('document');
    plan.tasks[0].scope = 'whatever';
    expect(parseCapabilityPlan(JSON.stringify(plan))).toBeNull();
  });

  test('a rejection retains actionable review feedback for plan repair', () => {
    const review = { complete: false, unsupportedAccurate: true,
      checks: ['r1', 'r2', 'r3'].map((requirementId) => ({ requirementId, represented: requirementId !== 'r2' })),
      missing: ['Include table cells in whitespace cleanup'], invented: ['Do not delete blank paragraphs'], summary: 'Repair the object coverage' };
    const result = inspectPlanReview(JSON.stringify(review), ['r1', 'r2', 'r3']);
    expect(result.accepted).toBe(false);
    expect(result.feedback).toEqual(review);
    expect(result.reason).toContain(review.missing[0]);
  });

  test('an approving reviewer still must account for all IDs and unsupported accuracy', () => {
    const review = { complete: true, unsupportedAccurate: true,
      checks: [{ requirementId: 'r1', represented: true }], missing: [], invented: [] };
    expect(inspectPlanReview(JSON.stringify(review), ['r1', 'r2']).accepted).toBe(false);
    review.checks.push({ requirementId: 'r1', represented: true });
    expect(inspectPlanReview(JSON.stringify(review), ['r1']).accepted).toBe(false);
    review.checks = [{ requirementId: 'r1', represented: true }];
    review.unsupportedAccurate = false;
    expect(inspectPlanReview(JSON.stringify(review), ['r1']).accepted).toBe(false);
    expect(inspectPlanReview('not JSON', ['r1']).accepted).toBe(false);
  });

  test('planner and independent reviewer receive the same native capability catalog', () => {
    const [system] = buildPlanMessages('全文优化格式，多余的空格，表格修改为三线格', { hasSelection: true });
    for (const prompt of [system.content, buildPlanReviewPrompt()]) {
      expect(prompt).toContain('academic three-line tables');
      expect(prompt).toContain('redundant spaces in body text');
      expect(prompt).toContain('separate proposal');
    }
    expect(system.content).toContain('Tasks of different capabilities may jointly cover one action');
    expect(system.content).toContain('Never cover one action with two tasks of the same capability');
    expect(buildPlanReviewPrompt()).not.toContain('Any doubt means');
  });

  test('accepts a complete review and preserves its summary', () => {
    const review = { complete: true, unsupportedAccurate: true,
      checks: ['r1', 'r2', 'r3'].map((requirementId) => ({ requirementId, represented: true })),
      missing: [], invented: [], summary: 'Covered' };
    expect(inspectPlanReview(JSON.stringify(review), ['r1', 'r2', 'r3'])).toEqual({
      accepted: true,
      review: { complete: true, summary: 'Covered' },
    });
  });

  test('planner prompt routes whole-document enrichment to edit and forbids inventing optional formatting', () => {
    const [system] = buildPlanMessages('深度丰富本文', { hasSelection: false });
    expect(system.content).toContain('Use edit (not document_edit) for broad whole-document polishing, rewriting, expanding, or enriching');
    expect(system.content).toContain('Never copy optional capability features (such as bold/italic formatting)');
  });
});
