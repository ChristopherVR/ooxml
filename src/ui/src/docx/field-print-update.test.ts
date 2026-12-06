// @vitest-environment jsdom
import { ribbonFile } from './test-support';
import { afterEach, describe, expect, it } from 'vitest';
import { createDocument, type TextRun } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
import { DocxEditorElement, registerDocxEditor } from './index';

registerDocxEditor();
afterEach(() => document.body.replaceChildren());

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
