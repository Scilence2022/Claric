/**
 * Compact, chat-first welcome state. Examples only fill the composer; users
 * can edit the text and explicitly send it through the normal turn pipeline.
 * The full, live command registry belongs in the composer command browser.
 */
export const WELCOME_EXAMPLES = Object.freeze([
    { id: 'polish', label: 'Polish writing', detail: 'Improve clarity and flow', icon: '✎',
        prompt: 'Polish the entire document for clarity and flow without changing its meaning.' },
    { id: 'proofread', label: 'Proofread', detail: 'Fix grammar and spelling', icon: '✓',
        prompt: 'Copy-edit the entire document to fix spelling, grammar and punctuation.' },
    { id: 'summarize', label: 'Summarize', detail: 'Get the key points', icon: '≡',
        prompt: 'What are the key points of the entire document? Summarize them in chat.' },
    { id: 'translate', label: 'Translate', detail: 'Choose a target language', icon: '文',
        prompt: 'Translate the entire document into English, preserving its meaning and terminology.' },
    { id: 'format', label: 'Format document', detail: 'Three-line tables and justified paragraphs', icon: '▤',
        prompt: 'Convert all tables in the entire document to three-line tables and set the alignment of all body paragraphs to justified. Preserve the wording and data.' },
].map(Object.freeze));

export function renderWelcomeExamples(onPick) {
    const container = document.getElementById('welcomeExamples');
    if (!container) return;
    container.replaceChildren();
    for (const example of WELCOME_EXAMPLES) {
        const button = document.createElement('button');
        button.type = 'button';
        button.className = 'welcome-example';
        button.dataset.example = example.id;
        button.title = example.detail;
        const icon = document.createElement('span');
        icon.className = 'welcome-example-icon';
        icon.setAttribute('aria-hidden', 'true');
        icon.textContent = example.icon;
        const copy = document.createElement('span');
        copy.className = 'welcome-example-copy';
        const name = document.createElement('span');
        name.className = 'welcome-example-name';
        name.textContent = example.label;
        const detail = document.createElement('span');
        detail.className = 'welcome-example-detail';
        detail.textContent = example.detail;
        copy.append(name, detail);
        button.append(icon, copy);
        button.addEventListener('click', () => onPick(example.prompt));
        container.append(button);
    }
}
