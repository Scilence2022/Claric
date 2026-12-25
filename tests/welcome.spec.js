/** @jest-environment jsdom */
const { renderWelcomeExamples, WELCOME_EXAMPLES } = require('../src/taskpane/ui/welcome.js');
const { initInputBar } = require('../src/taskpane/ui/input-bar.js');
const { setConnectionStatus } = require('../src/taskpane/ui/status-bar.js');
const { routeTurn, TURN_TYPE } = require('../src/taskpane/conversation.js');
const fs = require('fs');
const path = require('path');

function setup() {
    const html = fs.readFileSync(path.join(__dirname, '../src/taskpane/taskpane.html'), 'utf8');
    document.body.innerHTML = html.slice(html.indexOf('<body>') + 6, html.indexOf('</body>'));
    const onSubmit = jest.fn();
    const bar = initInputBar({ onSubmit, onCancel: jest.fn(), getSkills: () => [
        { name: 'polish', slash: '/polish', category: 'amendment', description: 'Improve prose' },
        { name: 'contract', slash: '/contract', category: 'summary', description: 'Key commercial terms' },
        { name: 'custom', slash: '/custom', custom: true, description: 'Custom instruction' },
        { name: 'imported', slash: '/imported', imported: true, description: 'Imported package' },
    ] });
    renderWelcomeExamples((prompt) => bar.prefillExample(prompt, WELCOME_EXAMPLES.map((e) => e.prompt)));
    return { onSubmit, bar, textarea: document.getElementById('chatInput') };
}

test('five compact examples prefill only, format prompt is explicit, and existing draft survives', () => {
    const { onSubmit, textarea } = setup();
    const buttons = document.querySelectorAll('#welcomeExamples button');
    expect(buttons).toHaveLength(5);
    expect(buttons[0].textContent).toContain('Polish writing');
    buttons[0].click();
    expect(textarea.value).toContain('entire document');
    buttons[4].click();
    expect(textarea.value).toMatch(/all tables in the entire document.*three-line tables.*alignment of all body paragraphs to justified/);
    expect(onSubmit).not.toHaveBeenCalled();
    textarea.value = 'My unfinished manuscript request';
    buttons[1].click();
    expect(textarea.value).toBe('My unfinished manuscript request');
    expect(document.getElementById('inputError').hidden).toBe(false);
    textarea.value = '';
    textarea.dispatchEvent(new Event('input', { bubbles: true }));
    buttons[4].click();
    document.getElementById('sendBtn').click();
    expect(onSubmit).toHaveBeenCalledWith(WELCOME_EXAMPLES[4].prompt, []);
});

test('full live command browser is searchable by description, categories and custom/imported names', () => {
    const { onSubmit, textarea } = setup();
    textarea.value = 'Unsent draft';
    const browse = document.getElementById('welcomeCommands');
    browse.click();
    const menu = document.getElementById('skillsMenu');
    expect(menu.hidden).toBe(false);
    expect(textarea.value).toBe('Unsent draft');
    expect(menu.querySelectorAll('.skill-picker-item')).toHaveLength(4);
    expect(menu.textContent).toContain('Custom & imported');
    const search = menu.querySelector('input');
    expect(document.activeElement).toBe(search);
    search.value = 'commercial';
    search.dispatchEvent(new Event('input', { bubbles: true }));
    expect(menu.querySelectorAll('.skill-picker-item')).toHaveLength(1);
    search.value = 'no matching results';
    search.dispatchEvent(new Event('input', { bubbles: true }));
    expect(menu.textContent).toContain('No matching');
    search.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
    expect(menu.hidden).toBe(true);
    expect(document.activeElement).toBe(browse);
    document.getElementById('addSkillBtn').click();
    menu.querySelector('.skill-picker-item').click();
    expect(textarea.value).toBe('/polish ');
    expect(onSubmit).not.toHaveBeenCalled();
});

test('connection and live scope hints are independent from editing preferences', () => {
    const { bar } = setup();
    setConnectionStatus('error', 'Disconnected');
    expect(document.getElementById('welcomeConnectModel').hidden).toBe(false);
    setConnectionStatus('connected', 'Connected');
    expect(document.getElementById('welcomeConnectModel').hidden).toBe(true);
    bar.setSelectionPreview({ text: 'A paragraph' });
    expect(document.getElementById('welcomeScope').textContent).toBe('Selection available');
    bar.setSelectionPreview('');
    expect(document.getElementById('welcomeScope').textContent).toBe('Current document');
});

test.each(WELCOME_EXAMPLES.filter((example) => ['polish', 'proofread', 'translate'].includes(example.id)))(
    '$label edits the whole document and never needs a text selection',
    ({ prompt }) => {
        expect(prompt).not.toMatch(/selected/i);
        for (const ctx of [{ hasSelection: false }, { hasSelection: true }, { hasSelection: true, hasImageSelection: true, hasTextSelection: false }]) {
            const turn = routeTurn(prompt, ctx);
            expect([TURN_TYPE.DOC_EDIT, TURN_TYPE.COMPOUND]).toContain(turn.type);
            expect(turn.scope).not.toBe('selection');
        }
    },
);

test('summarize is chat-only and formatting requests a compound workflow even with incidental selection', () => {
    expect(routeTurn(WELCOME_EXAMPLES[2].prompt, { hasSelection: true }).type).toBe(TURN_TYPE.DOC_QA);
    for (const ctx of [{ hasSelection: true }, { hasSelection: false }, { hasSelection: true, hasMultiCellTableRegion: true }]) {
        expect(routeTurn(WELCOME_EXAMPLES[4].prompt, ctx).type).toBe(TURN_TYPE.COMPOUND);
    }
});
