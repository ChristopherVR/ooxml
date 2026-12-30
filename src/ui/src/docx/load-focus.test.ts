// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { createDocument, saveDocx } from 'ooxml-core/docx';
import { registerDocxEditor } from './index';
import type { DocxEditorElement } from './component';
import type { DocumentView } from './document-views';

registerDocxEditor();
afterEach(() => document.body.replaceChildren());

function documentBytes(): Promise<Uint8Array> {
	const model = createDocument();
	model.blocks = [{ type: 'paragraph', id: 'p1', runs: [{ text: 'A preview' }] }];
	return saveDocx(model);
}

/** A host page with its own focused control next to a surface, as a file list beside a preview. */
function hostPage(readOnly: boolean) {
	const button = document.createElement('button');
	document.body.append(button);
	button.focus();
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.surfaceOnly = true;
	editor.readOnly = readOnly;
	document.body.append(editor);
	return { button, editor };
}

const flush = () => new Promise((resolve) => setTimeout(resolve, 20));

it.each([false, true])(
	'blocks edits to the temporary page during a load (surface only: %s)',
	async (surfaceOnly) => {
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		editor.surfaceOnly = surfaceOnly;
		document.body.append(editor);
		const frame = editor.shadowRoot!.querySelector('.dve-frame')!;
		const reading = editor.load(await documentBytes());
		expect(frame.hasAttribute('inert')).toBe(true);
		await reading;
		expect(frame.hasAttribute('inert')).toBe(false);
		expect(frame.querySelector('.ProseMirror')!.textContent).toContain('A preview');

		const failed = editor.load(new Uint8Array([0, 1]));
		expect(frame.hasAttribute('inert')).toBe(true);
		await expect(failed).rejects.toThrow();
		expect(frame.hasAttribute('inert')).toBe(false);
		expect(frame.querySelector('.ProseMirror')!.textContent).toContain('A preview');
	},
);

it('protects a page mounted while the file is loading', async () => {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	const reading = editor.load(await documentBytes());
	document.body.append(editor);
	const frame = editor.shadowRoot!.querySelector('.dve-frame')!;
	expect(frame.hasAttribute('inert')).toBe(true);
	await reading;
	expect(frame.hasAttribute('inert')).toBe(false);
});

it.each<[DocumentView, boolean]>([
	['print', true],
	['print', false],
	['draft', true],
	['web', true],
	['read', true],
])(
	'keeps the host focus when a %s view is set and a document loads (read-only %s, #380)',
	async (mode, readOnly) => {
		const { button, editor } = hostPage(readOnly);
		expect(editor.getNavigationProps().onViewModeChange(mode)).toBe(true);
		await flush();
		await editor.load(await documentBytes());
		await vi.waitFor(() => expect(editor.getNavigationProps().viewMode).toBe(mode));
		expect(document.activeElement).toBe(button);
	},
);

it('still hands the focus to the document after a switch made on its own ribbon', async () => {
	const button = document.createElement('button');
	document.body.append(button);
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.readOnly = true;
	document.body.append(editor);
	await editor.load(await documentBytes());
	button.focus();
	const root = editor.shadowRoot!;
	const select = root.querySelector<HTMLSelectElement>('[aria-label="Layout view"]')!;
	// The View tab is open, as when the user picks the view there.
	select.closest<HTMLElement>('[hidden]')!.hidden = false;
	select.focus();
	expect(root.activeElement).toBe(select);
	select.value = 'print';
	select.dispatchEvent(new Event('change'));
	await flush();
	// A read-only document has no editable surface, so its canvas takes the focus.
	expect(root.activeElement).toBe(root.querySelector('.dve-canvas'));
});

it('keeps the open page in reach while an edited copy of it is read', async () => {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	await editor.load(await documentBytes());
	const frame = editor.shadowRoot!.querySelector('.dve-frame')!;
	const replacing = editor.replaceContent(await documentBytes());
	await vi.waitFor(() => expect(editor.loading).toBe(true), { interval: 1 });
	expect(frame.hasAttribute('inert')).toBe(false);
	await replacing;
	expect(frame.hasAttribute('inert')).toBe(false);
});

it('refuses to start collaboration on the page a load is about to replace', async () => {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	const reading = editor.load(await documentBytes());
	expect(() => editor.startCollaboration({ sessionId: 'early', clientId: 'a' })).toThrow(
		'Wait for the document to finish loading.',
	);
	await reading;
	const frame = editor.shadowRoot!.querySelector('.dve-frame')!;
	expect(frame.hasAttribute('inert')).toBe(false);
	expect(frame.textContent).toContain('A preview');
});
