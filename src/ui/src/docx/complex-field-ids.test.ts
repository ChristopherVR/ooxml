// @vitest-environment jsdom
import { afterEach, expect, it } from 'vitest';
import JSZip from 'jszip';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { loadDocx, type Paragraph } from 'ooxml-core/docx';
import type { FieldSelection } from 'ooxml-core/docx/ui';
import { registerDocxEditor, type DocxEditorElement } from './index';

registerDocxEditor();
afterEach(() => document.body.replaceChildren());

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const viewOf = (editor: DocxEditorElement) => (editor as unknown as { view: EditorView }).view;

/** `Name: «FirstName» lives here.`, the merge field a complex one as Word writes it. */
async function mount() {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body><w:p><w:r><w:t xml:space="preserve">Name: </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> MERGEFIELD FirstName </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Ann</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t xml:space="preserve"> lives here.</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.documentModel = model;
	document.body.append(editor);
	return editor;
}

/** The editor position of character `index` of the text `Ann`. */
function inResult(editor: DocxEditorElement, index: number): number {
	let at = -1;
	viewOf(editor).state.doc.descendants((node, pos) => {
		if (at < 0 && node.isText && node.text === 'Ann') at = pos + index;
		return at < 0;
	});
	return at;
}

const fieldRuns = (editor: DocxEditorElement) =>
	(editor.documentModel!.blocks[0] as Paragraph).runs.filter(
		(run) => run.field || run.fieldChar || run.fieldCode !== undefined,
	);

it('reports a complex field with its id on field-select, and reveals it by that id', async () => {
	const editor = await mount();
	editor.atomicFields = true;
	const selected: FieldSelection[] = [];
	editor.addEventListener('field-select', (event) => selected.push(event.detail));
	const view = viewOf(editor);
	view.dispatch(
		view.state.tr.setSelection(TextSelection.create(view.state.doc, inResult(editor, 1))),
	);
	expect(selected).toEqual([
		{
			instruction: 'MERGEFIELD FirstName',
			paragraphId: 'p0',
			runIndex: 1,
			fieldInstanceId: 'p0:field-0',
		},
	]);
	expect(editor.reveal({ fieldInstanceId: 'p0:field-0' })).toBe(true);
	expect(editor.reveal({ fieldInstanceId: 'p0:field-1' })).toBe(false);
});

it('keeps the id on every run of the field as its result is edited and the model applied again', async () => {
	const editor = await mount();
	const view = viewOf(editor);
	view.dispatch(view.state.tr.insertText('X', inResult(editor, 1)));
	expect(fieldRuns(editor).map((run) => [run.text, run.fieldInstanceId])).toEqual([
		['', 'p0:field-0'],
		['', 'p0:field-0'],
		['', 'p0:field-0'],
		['AXnn', 'p0:field-0'],
		['', 'p0:field-0'],
	]);
	editor.documentModel = structuredClone(editor.documentModel!);
	expect(fieldRuns(editor).every((run) => run.fieldInstanceId === 'p0:field-0')).toBe(true);
	expect(editor.reveal({ fieldInstanceId: 'p0:field-0' })).toBe(true);
	// The id is the model's own: the saved file does not hold it.
	const xml = await (
		await JSZip.loadAsync(await editor.saveBytes())
	)
		.file('word/document.xml')!
		.async('string');
	expect(xml).toContain('MERGEFIELD FirstName');
	expect(xml).not.toContain('field-0');
});
