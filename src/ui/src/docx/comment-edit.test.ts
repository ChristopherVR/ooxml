// @vitest-environment jsdom
import { createDocument, loadDocx, type DocumentModel } from 'ooxml-core/docx';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { DocxEditorElement, registerDocxEditor } from './index';

registerDocxEditor();

/** "Ann's note" carries Ann's comment a1, "Ben's note" Ben's comment b1. */
function commented(): DocumentModel {
	const model = createDocument();
	model.blocks = [
		{
			type: 'paragraph',
			id: 'p',
			runs: [
				{ text: "Ann's note", commentIds: ['a1'] },
				{ text: ' plain ' },
				{ text: "Ben's note", commentIds: ['b1'] },
			],
		},
	];
	model.comments = [
		{ id: 'a1', author: 'Ann', text: 'Mine' },
		{ id: 'b1', author: 'Ben', text: 'Theirs' },
	];
	return model;
}

function mount(): DocxEditorElement {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.reviewAuthor = 'Ann';
	editor.documentModel = commented();
	document.body.append(editor);
	editor
		.shadowRoot!.querySelector('office-ui-ribbon-actions')!
		.shadowRoot!.querySelector<HTMLButtonElement>('[part="comments"]')!
		.click();
	return editor;
}

const pane = (editor: DocxEditorElement) =>
	editor.shadowRoot!.querySelector('.dve-comments-panel')!.shadowRoot!;

describe('editing an existing comment in the Word comments pane', () => {
	afterEach(() => document.body.replaceChildren());

	it('offers Edit on the author’s own comment only, and saves the new text', async () => {
		const editor = mount();
		const edits = pane(editor).querySelectorAll<HTMLButtonElement>('[data-action="edit"]');
		expect(edits).toHaveLength(1);
		edits[0]!.click();
		const box = pane(editor).querySelector<HTMLTextAreaElement>('textarea.edit-box')!;
		expect(box.value).toBe('Mine');
		box.value = 'Mine, revised';
		pane(editor).querySelector<HTMLButtonElement>('[data-action="save"]')!.click();
		expect(editor.documentModel!.comments).toMatchObject([
			{ id: 'a1', author: 'Ann', text: 'Mine, revised' },
			{ id: 'b1', author: 'Ben', text: 'Theirs' },
		]);
		expect(pane(editor).textContent).toContain('Mine, revised');

		const reopened = (await loadDocx(await editor.saveBytes())).model;
		expect(reopened.comments!.map(({ author, text }) => ({ author, text }))).toEqual([
			{ author: 'Ann', text: 'Mine, revised' },
			{ author: 'Ben', text: 'Theirs' },
		]);
		expect(reopened.blocks[0]).toMatchObject({
			runs: [{ text: "Ann's note" }, { text: ' plain ' }, { text: "Ben's note" }],
		});
	});

	it('saves a new comment and a reply with the formatting they were written with', async () => {
		const editor = mount();
		const root = pane(editor);
		for (const name of ['new', 'reply-box']) {
			const box = root.querySelector<HTMLTextAreaElement>(`textarea.${name}`)!;
			box.focus();
			box.value = `${name} bold`;
			box.dispatchEvent(new InputEvent('input'));
			await vi.waitFor(() =>
				expect(box.parentElement!.querySelector('[data-format="bold"]')).toBeTruthy(),
			);
			box.setSelectionRange(name.length + 1, box.value.length);
			box.dispatchEvent(new KeyboardEvent('keydown', { key: 'b', ctrlKey: true }));
			box.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', ctrlKey: true }));
		}
		const reopened = (await loadDocx(await editor.saveBytes())).model;
		for (const name of ['new', 'reply-box'])
			expect(reopened.comments!.find(({ text }) => text === `${name} bold`)).toMatchObject({
				displayRuns: [{ text: `${name} ` }, { text: 'bold', bold: true }],
			});
	});

	it('leaves the comment unchanged when the edit is cancelled', () => {
		const editor = mount();
		pane(editor).querySelector<HTMLButtonElement>('[data-action="edit"]')!.click();
		pane(editor).querySelector<HTMLTextAreaElement>('textarea.edit-box')!.value = 'Dropped';
		pane(editor).querySelector<HTMLButtonElement>('[data-action="cancel"]')!.click();
		expect(editor.documentModel!.comments![0]!.text).toBe('Mine');
		expect(pane(editor).querySelector('textarea.edit-box')).toBeNull();
	});
});
