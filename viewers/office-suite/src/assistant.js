/**
 * The assistant pane beside the workspace. It is the same chat as the chat page, scoped to the
 * open document: the document is attached when the pane opens, and the suggestions follow its app.
 */
import { $, escape, task } from './ui.js';
import { icon } from './icons.js';
import { createChat } from './ai/chat.js';
import { effectiveSettings } from './ai/preferences.js';
import { followSelection } from './ai/selection.js';
import { deepActive, holds } from './focus-place.js';

const suggestions = {
	docx: [
		'Summarize this document in five bullet points',
		'Suggest a clearer title and opening paragraph',
		'Turn this document into a short presentation',
	],
	xlsx: [
		'Explain what this workbook calculates',
		'Check the formulas for mistakes',
		'Write a one-page report of these numbers as a Word document',
	],
	pptx: [
		'Summarize this deck',
		'Tighten the wording on every slide',
		'Draft a one-page brief from this deck as a Word document',
	],
	vsdx: ['Explain this diagram step by step', 'List the shapes that have no label'],
	none: [
		'What can you help me with?',
		'Create a presentation about our quarterly results',
		'Make a project tracker workbook',
	],
};

export function mountAssistant({ deps, getActive, openChat }) {
	const { store } = deps;
	const intro = document.createElement('div');
	intro.className = 'assistant-intro';
	let follow;
	/** What is selected in the open document, for the question about to be asked. */
	const selected = () => {
		const id = getActive();
		const session = id && deps.sessions.shown(id);
		const part = session && !session.preview && session.editor?.selected?.();
		return part ? { id, kind: session.doc.kind, ...part } : null;
	};
	const chat = createChat({
		selection: {
			get current() {
				return follow?.current;
			},
			draw: () => follow?.draw(),
		},
		root: $('assistant-chat'),
		prefix: 'ai',
		deps,
		empty: intro,
		placeholder: 'Ask about your work...',
	});
	const about = document.createElement('div');
	about.id = 'ai-selection';
	about.className = 'chat-attachments';
	about.hidden = true;
	$('ai-scope').before(about);
	follow = followSelection({
		host: about,
		pane: $('assistant'),
		read: selected,
		attached: (id) => chat.isAttached(id),
	});
	async function renderIntro() {
		const active = getActive() && (await store.get(getActive()));
		intro.innerHTML = `<span class="chat-hero-mark" aria-hidden="true">${icon('spark')}</span><h3>${active ? `Working on ${escape(active.name)}` : 'Work across your files'}</h3><p>${
			active
				? 'Ask about this file, have it rewritten, or turn it into something new. Attach more files to compare them.'
				: 'Ask a question, draft something new, or attach files from your library to work across them.'
		}</p><div class="assistant-suggestions">${(suggestions[active?.kind] ?? suggestions.none)
			.map((s) => `<button type="button" data-suggest>${escape(s)}</button>`)
			.join('')}</div>`;
	}
	intro.addEventListener('click', (event) => {
		const b = event.target.closest('[data-suggest]');
		if (b) chat.send(b.textContent);
	});
	$('ai-new').innerHTML = icon('add');
	$('ai-expand').innerHTML = icon('expand');
	$('ai-close').innerHTML = icon('close');
	$('ai-new').onclick = () =>
		task(async () => {
			chat.reset();
			await opened();
		});
	$('ai-expand').onclick = () => openChat(chat.id);
	/**
	 * Called whenever the pane opens, and for a new chat, whose composer starts empty: attaches the
	 * open document and refreshes the suggestions.
	 */
	async function opened() {
		const active = getActive();
		if (active && effectiveSettings().attachOpenDocument && !chat.id) await chat.attach([active]);
		await renderIntro();
		follow.sync();
		chat.render();
		chat.focus();
	}
	let opener;
	/** Shows or hides the pane. Closing it from inside hands the keyboard back. */
	async function toggle(show) {
		const pane = $('assistant');
		const entry = $('assistant-toggle');
		const focused = deepActive();
		if (show && pane.hidden) opener = focused;
		const leaving = holds(pane, focused) || focused === entry;
		pane.hidden = !show;
		entry.setAttribute('aria-expanded', String(show));
		if (show) await opened();
		else if (leaving) focusOutside(opener, entry);
	}
	return { toggle };
}

/**
 * Focus after the pane closes: where the user opened it from, else the way back into the assistant
 * (Home and Chat hide the title bar's button and have a composer of their own), else the bar.
 */
function focusOutside(...from) {
	const composers = matchMedia('(pointer: coarse)').matches
		? [$('home-title')]
		: [$('home-ask-input'), document.querySelector('#chat textarea')];
	for (const target of [...from, ...composers, $('actions-more'), $('launcher-toggle')]) {
		if (!target || target === document.body) continue;
		if (!target.checkVisibility({ visibilityProperty: true })) continue;
		target.focus({ preventScroll: true });
		if (deepActive() === target) return;
	}
}
