// @vitest-environment jsdom
import { listRevisions, loadDocx, type DocumentModel } from 'ooxml-core/docx';
import { undo } from 'prosemirror-history';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import JSZip from 'jszip';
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

/** A Word file saved with Track Changes off, formatting tracking off and no protection. */
async function untrackedFile(): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(await docx('<w:p><w:r><w:t>Agreement text.</w:t></w:r></w:p>'));
	zip.file(
		'word/settings.xml',
		'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:zoom w:percent="100"/><w:doNotTrackFormatting/><w:defaultTabStop w:val="720"/></w:settings>',
	);
	return zip.generateAsync({ type: 'uint8array' });
}
async function saved(editor: DocxEditorElement, part: string): Promise<string> {
	return (await JSZip.loadAsync(await editor.saveBytes())).file(part)!.async('string');
}

describe('customization.forceTrackChanges', () => {
	afterEach(() => document.body.replaceChildren());

	it('resolves to false unless the host sets it', () => {
		expect(resolveWordCustomization().forceTrackChanges).toBe(false);
		expect(resolveWordCustomization({ forceTrackChanges: true }).forceTrackChanges).toBe(true);
		expect(resolveWordCustomization({ forceTrackChanges: {} }).forceTrackChanges).toBe(true);
		expect(resolveWordCustomization({ forceTrackChanges: true }).restoreTrackingOnSave).toBe(false);
		expect(
			resolveWordCustomization({ forceTrackChanges: { restoreOnSave: true } })
				.restoreTrackingOnSave,
		).toBe(true);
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

	it('saves no protection, and the opened tracking settings when the host asks', async () => {
		for (const restoreOnSave of [false, true]) {
			const editor = document.createElement('docx-editor') as DocxEditorElement;
			editor.reviewAuthor = 'Ann';
			editor.customization = { forceTrackChanges: restoreOnSave ? { restoreOnSave } : true };
			document.body.append(editor);
			const source = await untrackedFile();
			await editor.load(source);
			type(editor, 'New ');
			const settings = await saved(editor, 'word/settings.xml');
			expect(settings).not.toContain('documentProtection');
			expect(await saved(editor, 'word/document.xml')).toMatch(/<w:ins [^>]*w:author="Ann"/);
			if (restoreOnSave)
				expect(settings).toBe(
					await (await JSZip.loadAsync(source)).file('word/settings.xml')!.async('string'),
				);
			else expect(settings).toContain('<w:trackRevisions');
			expect(editor.documentModel!.trackChanges).toBe(true);
			editor.remove();
		}
	});

	it('saves the settings of the document shown, not of one opened before it', async () => {
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		editor.reviewAuthor = 'Ann';
		editor.customization = { forceTrackChanges: { restoreOnSave: true } };
		document.body.append(editor);
		await editor.load(await untrackedFile());
		// A document set through the property after the file, saved with tracking on.
		editor.documentModel = { ...(await untracked()), trackChanges: true, trackFormatting: true };
		type(editor, 'New ');
		expect(await saved(editor, 'word/settings.xml')).toContain('<w:trackRevisions');
		// And a new blank document, whose settings leave tracking off.
		editor.documentModel = null;
		type(editor, 'Blank ');
		expect(await saved(editor, 'word/settings.xml')).not.toContain('<w:trackRevisions');
		expect(authors(editor)).toEqual(['Ann']);
		editor.remove();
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
