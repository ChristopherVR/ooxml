// @vitest-environment jsdom
import { ribbonFile } from './test-support';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { createDocument, sectionsOf, type TextRun } from 'ooxml-core/docx';
import { undo } from 'prosemirror-history';
import type { EditorView } from 'prosemirror-view';
import { DocxEditorElement, registerDocxEditor } from './index';

registerDocxEditor();
afterEach(() => {
	document.body.replaceChildren();
	vi.useRealTimers();
});

const field = (instr: string, cached: string): TextRun[] => [
	{ text: '', fieldChar: 'begin' },
	{ text: '', fieldCode: ` ${instr} ` },
	{ text: '', fieldChar: 'separate' },
	{ text: cached, field: { instr } },
	{ text: '', fieldChar: 'end' },
];

function mount(): DocxEditorElement {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	const model = createDocument();
	model.blocks[0] = {
		type: 'paragraph',
		id: 'p1',
		runs: [
			...field('FILENAME', 'old.docx'),
			{ text: ' ' },
			...field('NUMWORDS', '99'),
			{ text: ' ' },
			...field('DATE \\@ "yyyy"', '1999'),
		],
	};
	editor.documentModel = model;
	editor.fileName = 'Report.docx';
	document.body.append(editor);
	return editor;
}

type Core = { updateFieldsBeforePrint(): Promise<void> };
const text = (editor: DocxEditorElement) =>
	(editor as unknown as { view: EditorView }).view.state.doc.textContent;

it('keeps host clock pictures in sync across the page without changing the saved field results', async () => {
	vi.useFakeTimers({ toFake: ['Date'] });
	vi.setSystemTime(new Date(2026, 1, 3, 16, 5));
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.surfaceOnly = true;
	editor.clockDefaults = { date: 'yyyy-MM-dd', time: 'HH.mm' };
	const model = createDocument();
	model.blocks = [
		{
			type: 'paragraph',
			id: 'body',
			runs: [...field('DATE', 'cached'), { text: ' ' }, ...field('TIME \\@ "HH:mm"', 'fixed')],
		},
	];
	const story = (id: string) => ({
		blocks: [{ type: 'paragraph' as const, id, runs: field('TIME', 'saved') }],
	});
	model.sections = sectionsOf(model).map((section) => ({
		...section,
		headers: { default: story('header') },
		footers: { default: story('footer') },
	}));
	editor.documentModel = model;
	document.body.append(editor);
	expect(editor.getNavigationProps().onViewModeChange('print')).toBe(true);
	const page = () => editor.shadowRoot!.querySelector('.dve-print-page')!;
	const stories = () =>
		['header', 'footer'].map((kind) => page().querySelector('.dve-print-' + kind)?.textContent);
	expect(page().textContent).toContain('2026-02-03 16:05');
	expect(stories()).toEqual(['16.05', '16.05']);
	editor.clockDefaults = { date: 'dd/MM/yyyy', time: 'HH:mm' };
	await expect.poll(() => page().textContent).toContain('03/02/2026 16:05');
	expect(stories()).toEqual(['16:05', '16:05']);
	editor.clockDefaults = undefined;
	await expect.poll(stories).toEqual(['4:05 PM', '4:05 PM']);
	expect(text(editor)).toBe('cached fixed');
	expect(editor.dirty).toBe(false);
});

it('updates USERNAME to the review author, not to the placeholder name', async () => {
	const editor = mount();
	const { core } = editor as unknown as {
		core: { inserts: { updateFields(view: EditorView): Promise<void> } };
	};
	const model = createDocument();
	model.blocks[0] = { type: 'paragraph', id: 'p1', runs: field('USERNAME', 'Saved name') };
	editor.documentModel = model;
	const current = () => (editor as unknown as { view: EditorView }).view;
	await core.inserts.updateFields(current());
	expect(text(editor)).toBe('Saved name');
	editor.reviewAuthor = 'Ada Lovelace';
	expect(text(editor)).toBe('Saved name');
	await core.inserts.updateFields(current());
	expect(text(editor)).toBe('Ada Lovelace');
	undo(current().state, current().dispatch);
	expect(text(editor)).toBe('Saved name');
});

describe('File > Options > Display: Update fields before printing', () => {
	it('updates the fields before printing and PDF export only when it is on', async () => {
		const editor = mount();
		const core = (editor as unknown as { core: Core }).core;
		await core.updateFieldsBeforePrint();
		expect(text(editor)).toBe('old.docx 99 1999');
		(await ribbonFile(editor.shadowRoot!)).click();
		const backstage = editor.shadowRoot!.querySelector<
			HTMLElement & { updateComplete: Promise<unknown> }
		>('office-ui-backstage')!;
		await backstage.updateComplete;
		backstage
			.shadowRoot!.querySelector<HTMLButtonElement>('[data-backstage-item="options"]')!
			.click();
		const dialog = editor.shadowRoot!.querySelector<
			HTMLElement & { category: string; updateComplete: Promise<unknown> }
		>('office-ui-options-dialog')!;
		dialog.category = 'display';
		await dialog.updateComplete;
		dialog
			.shadowRoot!.querySelector<HTMLInputElement>('[data-key="updateFieldsBeforePrint"] input')!
			.click();
		dialog.shadowRoot!.querySelector<HTMLButtonElement>('[data-action="ok"]')!.click();
		await core.updateFieldsBeforePrint();
		const year = String(new Date().getFullYear());
		// FILENAME takes the host's file name; NUMWORDS counts the words as they read.
		expect(text(editor)).toBe(`Report.docx 3 ${year}`);
	});
});
