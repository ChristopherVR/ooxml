// @vitest-environment jsdom
import { listRevisions, loadDocx, type DocumentModel } from 'ooxml-core/docx';
import { undo } from 'prosemirror-history';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { afterEach, describe, expect, it } from 'vitest';
import { docx } from '../../../core/docx/test-support/compare-docs';
import { DocxEditorElement, registerDocxEditor, type WordCustomization } from './index';
import { resolveWordCustomization } from './customization';

registerDocxEditor();

/** A document saved with Track Changes off and formatting tracking off. */
async function untracked(): Promise<DocumentModel> {
	const model = (await loadDocx(await docx('<w:p><w:r><w:t>Agreement text.</w:t></w:r></w:p>')))
		.model;
	return { ...model, trackChanges: false, trackFormatting: false };
}
async function mount(customization: WordCustomization): Promise<DocxEditorElement> {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.reviewAuthor = 'Ann';
	editor.customization = customization;
	editor.documentModel = await untracked();
	document.body.append(editor);
	return editor;
}
const view = (editor: DocxEditorElement) => (editor as unknown as { view: EditorView }).view;
const button = (editor: DocxEditorElement, label: string) =>
	editor.shadowRoot!.querySelector<HTMLButtonElement>(`button[aria-label="${label}"]`)!;
function type(editor: DocxEditorElement, text: string): void {
	const v = view(editor);
	v.dispatch(v.state.tr.setSelection(TextSelection.create(v.state.doc, 1)));
	v.dispatch(v.state.tr.insertText(text));
}
const authors = (editor: DocxEditorElement) =>
	listRevisions(editor.documentModel!).map((revision) => revision.author);

describe('customization.forceTrackChanges', () => {
	afterEach(() => document.body.replaceChildren());

	it('resolves to false unless the host sets it', () => {
		expect(resolveWordCustomization().forceTrackChanges).toBe(false);
		expect(resolveWordCustomization({ forceTrackChanges: true }).forceTrackChanges).toBe(true);
	});

	it('opens with Track Changes and formatting tracking on, and records typing', async () => {
		const editor = await mount({ forceTrackChanges: true });
		expect(editor.documentModel!.trackChanges).toBe(true);
		expect(editor.documentModel!.trackFormatting).toBe(true);
		type(editor, 'New ');
		expect(authors(editor)).toEqual(['Ann']);
	});

	it('keeps Track Changes on whatever tries to turn it off', async () => {
		const editor = await mount({ forceTrackChanges: true });
		const track = button(editor, 'Track changes');
		expect(track.disabled).toBe(true);
		expect(track.getAttribute('aria-pressed')).toBe('true');
		expect(button(editor, 'Tracking options').disabled).toBe(true);
		track.disabled = false;
		track.click();
		const v = view(editor);
		v.dispatch(v.state.tr.setDocAttribute('trackChanges', false));
		v.dispatch(v.state.tr.setDocAttribute('trackFormatting', false));
		undo(v.state, v.dispatch);
		expect(v.state.doc.attrs.trackChanges).toBe(true);
		expect(v.state.doc.attrs.trackFormatting).toBe(true);
		type(editor, 'Still tracked ');
		expect(authors(editor)).toEqual(['Ann']);
	});

	it('still lets changes be accepted and rejected', async () => {
		const editor = await mount({ forceTrackChanges: true });
		type(editor, 'Draft ');
		const v = view(editor);
		v.dispatch(v.state.tr.setSelection(TextSelection.create(v.state.doc, 2)));
		expect(button(editor, 'Reject').disabled).toBe(false);
		button(editor, 'Reject').click();
		expect(authors(editor)).toEqual([]);
		expect(JSON.stringify(editor.documentModel!.blocks)).not.toContain('Draft');
	});

	it('disables Design, whose changes are not tracked', async () => {
		const editor = await mount({ forceTrackChanges: true });
		const design = [
			...editor.shadowRoot!.querySelectorAll<HTMLButtonElement>('button[data-design]'),
		];
		expect(design.length).toBeGreaterThan(0);
		expect(design.every((control) => control.disabled)).toBe(true);
	});

	it('turns Track Changes on when the customisation starts forcing it', async () => {
		const editor = await mount({});
		expect(view(editor).state.doc.attrs.trackChanges).toBeFalsy();
		expect(button(editor, 'Track changes').disabled).toBe(false);
		editor.customization = { forceTrackChanges: true };
		expect(view(editor).state.doc.attrs.trackChanges).toBe(true);
		expect(button(editor, 'Track changes').disabled).toBe(true);
		type(editor, 'Late ');
		expect(authors(editor)).toEqual(['Ann']);
	});
});
