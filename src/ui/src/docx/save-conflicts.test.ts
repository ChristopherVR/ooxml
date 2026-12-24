// @vitest-environment jsdom
// Saving a file somebody else changed meanwhile, with the real merger and a real storage session.
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { loadDocx } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
import { conflictDialog, sharedFile } from '../files/__fixtures__/shared-file';
import type { EditorChrome } from './editor-chrome';
import { DocxEditorElement, registerDocxEditor } from './index';
import { docxOf } from './__fixtures__/plain-docx';

registerDocxEditor();

type Internals = { core: { view: EditorView; shell: { chrome: EditorChrome } } };
const core = (editor: DocxEditorElement) => (editor as unknown as Internals).core;
const text = (editor: DocxEditorElement) =>
	core(editor).view.state.doc.textBetween(0, core(editor).view.state.doc.content.size, '|');
/** Types after `at`, or in its place. */
const type = (editor: DocxEditorElement, at: string, added: string, isReplacing = false) => {
	const { view } = core(editor);
	let position = -1;
	view.state.doc.descendants((node, pos) => {
		const found = node.isText ? node.text!.indexOf(at) : -1;
		if (found >= 0) position = pos + found + at.length;
	});
	expect(position, at).toBeGreaterThan(0);
	view.dispatch(
		view.state.tr.insertText(added, position - (isReplacing ? at.length : 0), position),
	);
};
const save = (editor: DocxEditorElement) => core(editor).shell.chrome.run('save');
const storedText = async (bytes: Uint8Array) =>
	(await loadDocx(bytes)).model.blocks
		.map(
			(block) =>
				JSON.stringify(block)
					.match(/"text":"[^"]*"/gu)
					?.join('') ?? '',
		)
		.join('|');

async function open() {
	const file = sharedFile('Plan.docx', 'docx', await docxOf('First.', 'Middle.', 'Last.'));
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	await core(editor).shell.chrome.openCloudFile(file.opened);
	const errors: unknown[] = [];
	editor.addEventListener('document-error', (event) => errors.push((event as CustomEvent).detail));
	return { file, editor, errors };
}

beforeEach(() => {
	vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
});
afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

describe('<docx-editor> saving over a newer version', () => {
	it('shows the edits of others with its own, saved and without an undo of theirs', async () => {
		const { file, editor, errors } = await open();
		type(editor, 'First.', ' Mine.');
		file.changeRemotely(await docxOf('First.', 'Middle.', 'Last. Theirs.'));
		await save(editor);
		expect(errors).toEqual([]);
		expect(text(editor)).toBe('First. Mine.|Middle.|Last. Theirs.');
		expect(editor.dirty).toBe(false);
		expect(editor.fileName).toBe('Plan.docx');
		await core(editor).shell.chrome.run('save');
		const notice = editor.shadowRoot!.querySelector('[data-save-notice]');
		expect(notice).toBeNull();
		// What the others wrote can be edited and removed like anything else now.
		type(editor, 'Middle.', ' More.');
		await save(editor);
		expect(await storedText(file.stored())).toContain('Last. Theirs.');
		expect(await storedText(file.stored())).toContain('Middle. More.');
		expect(editor.dirty).toBe(false);
	});

	it('keeps later edits, stays unsaved, and combines right the next time', async () => {
		const { file, editor } = await open();
		type(editor, 'First.', ' Mine.');
		file.changeRemotely(await docxOf('First.', 'Middle.', 'Last. Theirs.'));
		const { storage } = file.opened;
		const { save: store } = storage;
		storage.save = async (bytes, meta) => {
			const result = await store(bytes, meta);
			type(editor, 'Middle.', ' Later.');
			return result;
		};
		await save(editor);
		storage.save = store;
		expect(text(editor)).toBe('First. Mine.|Middle. Later.|Last.');
		expect(editor.dirty).toBe(true);
		await vi.waitFor(() =>
			expect(editor.shadowRoot!.querySelector('[data-save-notice]')).not.toBeNull(),
		);
		await save(editor);
		expect(text(editor)).toBe('First. Mine.|Middle. Later.|Last. Theirs.');
		expect(editor.dirty).toBe(false);
	});

	it('asks for a version where both changed the same text', async () => {
		const { file, editor, errors } = await open();
		type(editor, 'Middle.', 'My middle.', true);
		file.changeRemotely(await docxOf('First.', 'Their centre.', 'Last. Theirs.'));
		const saving = save(editor);
		(await conflictDialog(editor.shadowRoot)).choose('mine');
		await saving;
		expect(errors).toEqual([]);
		expect(text(editor)).toBe('First.|My middle.|Last. Theirs.');
		expect(editor.dirty).toBe(false);
	});

	it('leaves everything as it was when the user keeps editing', async () => {
		const { file, editor, errors } = await open();
		type(editor, 'Middle.', 'My middle.', true);
		const remote = await docxOf('First.', 'Their centre.', 'Last.');
		file.changeRemotely(remote);
		const saving = save(editor);
		(await conflictDialog(editor.shadowRoot)).click('.cancel');
		await saving;
		expect(errors).toEqual([]);
		expect(text(editor)).toBe('First.|My middle.|Last.');
		expect(editor.dirty).toBe(true);
		expect(file.stored()).toEqual(remote);
	});

	it('goes on in the copy, or in the latest version', async () => {
		const first = await open();
		type(first.editor, 'Middle.', 'My middle.', true);
		first.file.changeRemotely(await docxOf('First.', 'Their centre.', 'Last.'));
		let saving = save(first.editor);
		(await conflictDialog(first.editor.shadowRoot)).click('[data-action="copy"]');
		await saving;
		expect(first.file.copies.map(({ name }) => name)).toEqual(['Plan (copy).docx']);
		expect(first.editor.fileName).toBe('Plan (copy).docx');
		expect(first.editor.dirty).toBe(false);

		const second = await open();
		type(second.editor, 'Middle.', 'My middle.', true);
		second.file.changeRemotely(await docxOf('First.', 'Their centre.', 'Last.'));
		saving = save(second.editor);
		(await conflictDialog(second.editor.shadowRoot)).click('[data-action="latest"]');
		await saving;
		expect(text(second.editor)).toBe('First.|Their centre.|Last.');
		expect(second.editor.dirty).toBe(false);
		// Still the same file: the next save goes to it.
		type(second.editor, 'Last.', ' Again.');
		await save(second.editor);
		expect(await storedText(second.file.stored())).toContain('Last. Again.');
	});
});
