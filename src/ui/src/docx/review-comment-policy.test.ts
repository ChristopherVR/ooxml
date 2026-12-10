// @vitest-environment jsdom
import { createDocument, type DocumentModel } from 'ooxml-core/docx';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { afterEach, describe, expect, it } from 'vitest';
import { DocxEditorElement, registerDocxEditor, type WordCustomization } from './index';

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
function mount(customization: WordCustomization): DocxEditorElement {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.reviewAuthor = 'Ann';
	editor.customization = customization;
	editor.documentModel = commented();
	document.body.append(editor);
	return editor;
}
const view = (editor: DocxEditorElement) => (editor as unknown as { view: EditorView }).view;
const deleteButton = (editor: DocxEditorElement) =>
	editor.shadowRoot!.querySelector<HTMLButtonElement>('button[aria-label="Delete comment"]')!;
function caretIn(editor: DocxEditorElement, text: string): void {
	const v = view(editor);
	let caret = -1;
	v.state.doc.descendants((node, pos) => {
		if (caret < 0 && node.isText && node.text?.includes(text)) caret = pos + 2;
	});
	v.dispatch(v.state.tr.setSelection(TextSelection.create(v.state.doc, caret)));
}
const ids = (editor: DocxEditorElement) =>
	(editor.documentModel!.comments ?? []).map((comment) => comment.id);

describe('customization.comments on the ribbon', () => {
	afterEach(() => document.body.replaceChildren());

	it('own: Delete Comment is disabled on someone else’s comment and enabled on one’s own', () => {
		const editor = mount({ comments: { delete: 'own' } });
		caretIn(editor, "Ben's");
		expect(deleteButton(editor).disabled).toBe(true);
		caretIn(editor, "Ann's");
		expect(deleteButton(editor).disabled).toBe(false);
		deleteButton(editor).click();
		expect(ids(editor)).toEqual(['b1']);
	});

	it('none: Delete Comment stays disabled on every comment', () => {
		const editor = mount({ comments: { delete: 'none' } });
		for (const text of ["Ann's", "Ben's"]) {
			caretIn(editor, text);
			expect(deleteButton(editor).disabled).toBe(true);
		}
	});

	it('follows a customisation changed at runtime, and is enabled without a policy', () => {
		const editor = mount({ comments: { delete: 'none' } });
		caretIn(editor, "Ben's");
		expect(deleteButton(editor).disabled).toBe(true);
		editor.customization = {};
		expect(deleteButton(editor).disabled).toBe(false);
	});

	it('resolve own or none: the editor refuses a resolve event the policy forbids', () => {
		const pane = (editor: DocxEditorElement) =>
			editor.shadowRoot!.querySelector<HTMLElement>('.dve-comments-panel')!;
		const resolve = (editor: DocxEditorElement, threadId: string) =>
			pane(editor).dispatchEvent(new CustomEvent('thread-resolve', { detail: { threadId } }));
		const resolved = (editor: DocxEditorElement) =>
			(editor.documentModel!.comments ?? []).filter((c) => c.resolved).map((c) => c.id);

		const own = mount({ comments: { resolve: 'own' } });
		resolve(own, 'b1');
		expect(resolved(own)).toEqual([]);
		resolve(own, 'a1');
		expect(resolved(own)).toEqual(['a1']);
		document.body.replaceChildren();

		const none = mount({ comments: { resolve: 'none' } });
		resolve(none, 'a1');
		resolve(none, 'b1');
		expect(resolved(none)).toEqual([]);
	});
});
