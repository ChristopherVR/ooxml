// @vitest-environment jsdom
import JSZip from 'jszip';
import { loadDocx, listRevisions, type DocumentModel, type Table } from 'ooxml-core/docx';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { afterEach, describe, expect, it } from 'vitest';
import { docx } from '../../../core/docx/test-support/compare-docs';
import { DocxEditorElement, registerDocxEditor } from './index';
import { executeTableCommand } from './table-commands';

registerDocxEditor();

const cell = (text: string) =>
	`<w:tc><w:tcPr><w:tcW w:w="3120" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const row = (r: number) => `<w:tr>${cell(`R${r}C1`)}${cell(`R${r}C2`)}${cell(`R${r}C3`)}</w:tr>`;
const body =
	'<w:p><w:r><w:t>Before</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3120"/><w:gridCol w:w="3120"/><w:gridCol w:w="3120"/></w:tblGrid>' +
	`${row(1)}${row(2)}${row(3)}</w:tbl><w:p/>`;

/** The same table with R1C1 merged across the first two columns. */
const mergedBody = body.replace(
	`${cell('R1C1')}${cell('R1C2')}`,
	'<w:tc><w:tcPr><w:tcW w:w="6240" w:type="dxa"/><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>R1C1</w:t></w:r></w:p></w:tc>',
);

async function mount(xml = body): Promise<DocxEditorElement> {
	const model: DocumentModel = (await loadDocx(await docx(xml))).model;
	model.trackChanges = true;
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.documentModel = model;
	document.body.append(editor);
	return editor;
}
const viewOf = (editor: DocxEditorElement) => (editor as unknown as { view: EditorView }).view;
function caretIn(editor: DocxEditorElement, text: string): void {
	const view = viewOf(editor);
	let at = -1;
	view.state.doc.descendants((node, pos) => {
		if (node.isText && node.text === text) at = pos + 1;
	});
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at)));
}
const table = (editor: DocxEditorElement) =>
	editor.documentModel!.blocks.find((block): block is Table => block.type === 'table')!;
const texts = (editor: DocxEditorElement) =>
	table(editor).rows.map((cells) =>
		cells.map((item) => item.paragraphs.map((p) => p.runs.map((r) => r.text).join('')).join('')),
	);
const rowKinds = (editor: DocxEditorElement) =>
	table(editor).rows.map((_, index) => table(editor).rowProperties?.[index]?.revision?.kind ?? '');
const shadow = (editor: DocxEditorElement) => editor.shadowRoot!;
function click(editor: DocxEditorElement, label: string): void {
	shadow(editor).querySelector<HTMLButtonElement>(`button[aria-label="${label}"]`)!.click();
}
async function documentXml(editor: DocxEditorElement): Promise<string> {
	const zip = await JSZip.loadAsync(await editor.saveBytes());
	return zip.file('word/document.xml')!.async('string');
}

describe('tracked table rows, as Word 16 records them', () => {
	afterEach(() => document.body.replaceChildren());

	it('records an inserted row as one insertion with its cells’ paragraph marks', async () => {
		const editor = await mount();
		caretIn(editor, 'R1C2');
		expect(executeTableCommand(viewOf(editor), 'rowAfter')).toBe(true);
		expect(rowKinds(editor)).toEqual(['', 'insert', '', '']);
		const inserted = table(editor).rows[1]!;
		expect(inserted.every((item) => item.paragraphs[0]?.markRevision?.kind === 'insert')).toBe(
			true,
		);
		const xml = await documentXml(editor);
		expect(xml).toMatch(/<w:trPr>\s*<w:ins w:id="\d+" w:author="[^"]+"/);
		expect(xml.match(/<w:pPr><w:rPr><w:ins /g)).toHaveLength(3);
		// The Reviewing pane lists one change for the row.
		const view = viewOf(editor);
		const { collectRevisionRanges } = await import('ooxml-core/docx/ui');
		expect(collectRevisionRanges(view.state.doc).map((range) => range.kind)).toEqual(['insert']);
		click(editor, 'Reject all');
		expect(texts(editor)).toEqual([
			['R1C1', 'R1C2', 'R1C3'],
			['R2C1', 'R2C2', 'R2C3'],
			['R3C1', 'R3C2', 'R3C3'],
		]);
	});

	it('keeps a deleted row marked deleted, text included, until it is accepted', async () => {
		const editor = await mount();
		caretIn(editor, 'R2C2');
		expect(executeTableCommand(viewOf(editor), 'deleteRow')).toBe(true);
		expect(texts(editor)).toHaveLength(3);
		expect(rowKinds(editor)).toEqual(['', 'delete', '']);
		expect(table(editor).rows[1]![0]!.paragraphs[0]!.runs[0]!.revision?.kind).toBe('delete');
		const xml = await documentXml(editor);
		expect(xml).toMatch(/<w:trPr>\s*<w:del /);
		expect(xml).toMatch(/<w:del [^>]*><w:r>(?:<w:rPr>.*?<\/w:rPr>)?<w:delText>R2C1<\/w:delText>/);
		const hidden = () =>
			shadow(editor).querySelectorAll('.ProseMirror tr.dve-revision-hidden').length;
		expect(hidden()).toBe(0);
		const mode = shadow(editor).querySelector<HTMLSelectElement>(
			'select[aria-label="Display for review"]',
		)!;
		mode.value = 'final';
		mode.dispatchEvent(new Event('change', { bubbles: true }));
		expect(hidden()).toBe(1);
		mode.value = 'all';
		mode.dispatchEvent(new Event('change', { bubbles: true }));
		caretIn(editor, 'R2C1');
		click(editor, 'Accept');
		expect(texts(editor)).toEqual([
			['R1C1', 'R1C2', 'R1C3'],
			['R3C1', 'R3C2', 'R3C3'],
		]);
		expect(listRevisions(editor.documentModel!)).toEqual([]);
	});

	it('rejecting a deleted row restores it with no marks left', async () => {
		const editor = await mount();
		caretIn(editor, 'R2C2');
		executeTableCommand(viewOf(editor), 'deleteRow');
		click(editor, 'Reject all');
		expect(rowKinds(editor)).toEqual(['', '', '']);
		expect(listRevisions(editor.documentModel!)).toEqual([]);
		expect(await documentXml(editor)).not.toMatch(/<w:(?:ins|del)\b/);
	});

	it('deleting a row inserted while tracking removes it, as Word does', async () => {
		const editor = await mount();
		caretIn(editor, 'R1C2');
		executeTableCommand(viewOf(editor), 'rowAfter');
		const view = viewOf(editor);
		let at = -1;
		view.state.doc.descendants((node, pos) => {
			if (at < 0 && node.type.name === 'tableRow' && node.attrs.properties?.revision) at = pos + 3;
		});
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at)));
		executeTableCommand(view, 'deleteRow');
		expect(rowKinds(editor)).toEqual(['', '', '']);
		expect(listRevisions(editor.documentModel!)).toEqual([]);
	});

	it('records an inserted column as Formatted Table and leaves a deleted one untracked', async () => {
		const editor = await mount();
		caretIn(editor, 'R1C2');
		executeTableCommand(viewOf(editor), 'columnAfter');
		expect(texts(editor)[0]).toHaveLength(4);
		expect(listRevisions(editor.documentModel!).map((entry) => entry.kind)).toEqual([
			'tableChange',
		]);
		// Rejecting it leaves the column, as in Word.
		click(editor, 'Reject all');
		expect(texts(editor)[0]).toHaveLength(4);
		expect(listRevisions(editor.documentModel!)).toEqual([]);
		caretIn(editor, 'R1C2');
		executeTableCommand(viewOf(editor), 'deleteColumn');
		expect(texts(editor)[0]).toHaveLength(3);
		expect(listRevisions(editor.documentModel!)).toEqual([]);
	});

	it('records a column inserted through a merged cell as Formatted Table too', async () => {
		const editor = await mount(mergedBody);
		caretIn(editor, 'R2C2');
		expect(executeTableCommand(viewOf(editor), 'columnBefore')).toBe(true);
		expect(texts(editor).map((cells) => cells.length)).toEqual([3, 4, 4]);
		expect(table(editor).rowProperties?.[1]?.gridAfter).toBeUndefined();
		expect(listRevisions(editor.documentModel!).map((entry) => entry.kind)).toEqual([
			'tableChange',
		]);
	});
});
