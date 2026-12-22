// @vitest-environment jsdom
// The OK of Phonetic Guide and of Text Effects is one undo step of its own, in a room too.
import {
	createCollabSession,
	createMemoryHub,
	transportProvider,
	type CollabSession,
} from 'ooxml-core/collab';
import type { Paragraph } from 'ooxml-core/docx';
import { afterEach, expect, it, vi } from 'vitest';
import { mount, p, select, viewOf, setUpLimitedEditors } from './__fixtures__/limited-editor';
import { editorBindings } from './editor-commands';
import type { DocxEditorElement } from './index';

setUpLimitedEditors();

const sessions: CollabSession[] = [];
const editors: DocxEditorElement[] = [];
afterEach(() => {
	for (const editor of editors.splice(0)) editor.stopCollaboration(true);
	for (const session of sessions.splice(0)) session.destroy();
});

const dialogs = {
	'Phonetic guide': {
		selector: '.dve-phonetic-dialog',
		change(dialog: HTMLElement) {
			const input = dialog.querySelector<HTMLInputElement>('input[aria-label^="Reading for"]')!;
			input.value = 'r';
			input.dispatchEvent(new Event('input', { bubbles: true }));
		},
		done: (paragraph: Paragraph) => paragraph.runs.some((run) => run.ruby),
	},
	'Text effects and typography': {
		selector: '.dve-effects-dialog',
		change: (dialog: HTMLElement) =>
			dialog.querySelector<HTMLButtonElement>('[data-preset="shadow"]')!.click(),
		done: (paragraph: Paragraph) =>
			paragraph.runs.some(
				(run) => run.textShadow || run.textOutline || run.textFill || run.textGlow,
			),
	},
} as const;

it.each(
	(Object.keys(dialogs) as (keyof typeof dialogs)[]).flatMap((name) =>
		[false, true].map((room) => [name, room ? 'a room' : 'one editor'] as const),
	),
)('%s is undone apart from the typing around it, in %s', async (name, where) => {
	const { selector, change, done } = dialogs[name];
	const editor = mount([p('a', [{ text: 'word' }])], {}, false);
	editors.push(editor);
	if (where === 'a room') {
		const hub = createMemoryHub();
		for (const user of ['Ada', 'Bob'])
			sessions.push(
				createCollabSession({
					roomId: 'dialogs',
					provider: transportProvider({ transport: hub.createTransport('dialogs') }),
					user: { name: user },
					heartbeatMs: 0,
					teardown: false,
				}),
			);
		editor.startYjsCollaboration(sessions[0]!, { documentId: 'source', initializeIfEmpty: true });
	}
	const view = viewOf(editor);
	const state = () => {
		const paragraph = editor.documentModel!.blocks[0] as Paragraph;
		return [view.state.doc.textContent, done(paragraph)];
	};
	const press = (key: 'Mod-z' | 'Mod-y') => editorBindings[key]!(view.state, view.dispatch, view);
	// Opened first, so that loading the dialog does not take longer than an undo step lasts.
	const open = async () => {
		select(view, 1, 5);
		editor
			.shadowRoot!.querySelector<HTMLButtonElement>(`.dve-ribbon [aria-label="${name}"]`)!
			.click();
		return vi.waitFor(() => {
			const dialog = editor.shadowRoot!.querySelector<HTMLElement & { open: boolean }>(selector)!;
			expect(dialog?.open).toBe(true);
			return dialog;
		});
	};
	const button = (dialog: HTMLElement, text: string) =>
		[...dialog.querySelectorAll('button')].find((item) => item.textContent === text)!;
	button(await open(), 'Cancel').click();
	vi.spyOn(Date, 'now').mockReturnValue(Date.now());
	const type = (text: string) =>
		view.dispatch(view.state.tr.insertText(text, view.state.doc.content.size - 1));
	type(' one');
	const dialog = await open();
	change(dialog);
	button(dialog, 'OK').click();
	type(' two');
	const after = state();
	expect(after[1]).toBe(true);
	press('Mod-z');
	expect(state()).toEqual([String(after[0]).replace(' two', ''), true]);
	press('Mod-z');
	expect(state()).toEqual(['word one', false]);
	press('Mod-z');
	expect(state()).toEqual(['word', false]);
	for (let step = 0; step < 3; step++) press('Mod-y');
	expect(state()).toEqual(after);
	vi.mocked(Date.now).mockRestore();
});
