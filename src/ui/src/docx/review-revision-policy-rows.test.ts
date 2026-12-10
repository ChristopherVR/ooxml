// @vitest-environment jsdom
import { listRevisions, loadDocx, type Table } from 'ooxml-core/docx';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { afterEach, describe, expect, it } from 'vitest';
import { docx } from '../../../core/docx/test-support/compare-docs';
import { DocxEditorElement, registerDocxEditor, type WordCustomization } from './index';
import { acceptRevisionRange, collectRevisionRanges } from './review-commands';
import { executeTableCommand } from './table-commands';

registerDocxEditor();

const cell = (text: string) =>
	`<w:tc><w:tcPr><w:tcW w:w="3120" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const body =
	'<w:p><w:r><w:t>Before</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3120"/><w:gridCol w:w="3120"/></w:tblGrid>' +
	`<w:tr>${cell('Head1')}${cell('Head2')}</w:tr></w:tbl><w:p/>`;

const viewOf = (editor: DocxEditorElement) => (editor as unknown as { view: EditorView }).view;
function caretIn(editor: DocxEditorElement, text: string): void {
	const view = viewOf(editor);
	let at = -1;
	view.state.doc.descendants((node, pos) => {
		if (at < 0 && node.isText && node.text?.includes(text)) at = pos + 1;
	});
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at)));
}
/** Types `text` at the start of the first cell of the table's last row. */
function typeInLastRow(editor: DocxEditorElement, text: string): void {
	const view = viewOf(editor);
	let at = -1;
	view.state.doc.descendants((node, pos) => {
		if (node.type.name === 'tableRow') at = pos + 3;
	});
	view.dispatch(view.state.tr.insertText(text, at));
}

/**
 * A table to which Ann, with Track Changes on, added a row; with `nested`, Ben then typed in that
 * row, a change of his own inside Ann's row. Ann is the current reviewer.
 */
async function mount(customization: WordCustomization, nested = true) {
	const model = (await loadDocx(await docx(body))).model;
	model.trackChanges = true;
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.reviewAuthor = 'Ann';
	editor.documentModel = model;
	document.body.append(editor);
	caretIn(editor, 'Head1');
	expect(executeTableCommand(viewOf(editor), 'rowAfter')).toBe(true);
	typeInLastRow(editor, 'Ann1');
	if (nested) {
		editor.reviewAuthor = 'Ben';
		typeInLastRow(editor, 'Ben ');
		editor.reviewAuthor = 'Ann';
	}
	editor.customization = customization;
	return editor;
}
const button = (editor: DocxEditorElement, label: string) =>
	editor.shadowRoot!.querySelector<HTMLButtonElement>(`button[aria-label="${label}"]`)!;
function force(editor: DocxEditorElement, label: string): void {
	button(editor, label).disabled = false;
	button(editor, label).click();
}
const rows = (editor: DocxEditorElement) =>
	editor.documentModel!.blocks.find((block): block is Table => block.type === 'table')!.rows.length;
const authors = (editor: DocxEditorElement) =>
	[...new Set(listRevisions(editor.documentModel!).map((entry) => entry.author))].sort();

describe('customization.revisions on a tracked row holding another reviewer’s change', () => {
	afterEach(() => document.body.replaceChildren());

	it('sets up Ann’s row with Ben’s insertion inside it', async () => {
		const editor = await mount({});
		expect(rows(editor)).toBe(2);
		expect(authors(editor)).toEqual(['Ann', 'Ben']);
		const ranges = collectRevisionRanges(viewOf(editor).state.doc);
		expect(ranges.find((range) => range.rowPos !== undefined)?.author).toBe('Ann');
		expect(ranges.some((range) => range.author === 'Ben' && range.kind === 'insert')).toBe(true);
	});

	it('own: Accept and Reject refuse Ann’s row while Ben’s change is inside it', async () => {
		const editor = await mount({ revisions: { accept: 'own', reject: 'own' } });
		caretIn(editor, 'Ann1');
		expect(button(editor, 'Reject').disabled).toBe(true);
		expect(button(editor, 'Accept').disabled).toBe(true);
		force(editor, 'Reject');
		force(editor, 'Accept');
		expect(rows(editor)).toBe(2);
		expect(authors(editor)).toEqual(['Ann', 'Ben']);
	});

	it('own: Reject all and Accept all leave that row and Ben’s change pending', async () => {
		const editor = await mount({ revisions: { accept: 'own', reject: 'own' } });
		button(editor, 'Reject all').click();
		expect(rows(editor)).toBe(2);
		button(editor, 'Accept all').click();
		expect(rows(editor)).toBe(2);
		expect(authors(editor)).toEqual(['Ann', 'Ben']);
	});

	it('own: a row with only Ann’s changes is still hers to reject', async () => {
		const editor = await mount({ revisions: { reject: 'own' } }, false);
		caretIn(editor, 'Ann1');
		expect(button(editor, 'Reject').disabled).toBe(false);
		button(editor, 'Reject').click();
		expect(rows(editor)).toBe(1);
		document.body.replaceChildren();
		const all = await mount({ revisions: { reject: 'own' } }, false);
		button(all, 'Reject all').click();
		expect(rows(all)).toBe(1);
	});

	it('accepting Ann’s row keeps Ben’s change inside it pending', async () => {
		const editor = await mount({});
		const view = viewOf(editor);
		const row = collectRevisionRanges(view.state.doc).find((range) => range.rowPos !== undefined)!;
		acceptRevisionRange(view, row);
		expect(rows(editor)).toBe(2);
		expect(authors(editor)).toEqual(['Ben']);
	});
});
