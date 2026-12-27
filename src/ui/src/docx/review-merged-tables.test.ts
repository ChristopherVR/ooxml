// @vitest-environment jsdom
// Tracked edits of tables with merged cells and of tables in cells: recorded, saved, and accepted
// or rejected whole.
import JSZip from 'jszip';
import { loadDocx } from 'ooxml-core/docx';
import { acceptAllChanges, loadWordTableTools, rejectAllChanges } from 'ooxml-core/docx/ui';
import type { Node } from 'prosemirror-model';
import { TextSelection } from 'prosemirror-state';
import { afterEach, describe, expect, it } from 'vitest';
import { docx } from '../../../core/docx/test-support/compare-docs';
import type { EditorCore } from './editor-core';
import { DocxEditorElement, registerDocxEditor } from './index';
import { executeTableCommand } from './table-commands';
import { applyColumnMove, applyRowHeight, type TableAt } from './table-resize-edit';

registerDocxEditor();

const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const tc = (content: string, props = '') =>
	`<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${props}</w:tcPr>${content}</w:tc>`;
const tr = (cells: string, props = '') => `<w:tr>${props}${cells}</w:tr>`;
const tbl = (rows: string) =>
	`<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>`;
const START = '<w:vMerge w:val="restart"/>';
const ON = '<w:vMerge/>';
/** B runs through the first two rows. */
const MERGED = tbl(
	tr(tc(p('A')) + tc(p('B'), START)) +
		tr(tc(p('C')) + tc('<w:p/>', ON)) +
		tr(tc(p('E')) + tc(p('F'))),
);
const NESTED = tbl(tr(tc(tbl(tr(tc(p('A')) + tc(p('B')))) + p('C')) + tc(p('D'))));

async function open(body: string | Uint8Array) {
	const element = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(element);
	await element.load(typeof body === 'string' ? await docx(p('Before') + body + p('After')) : body);
	const view = (element as unknown as { core: EditorCore }).core.view!;
	view.dispatch(view.state.tr.setDocAttribute('trackChanges', true));
	return element;
}
const coreOf = (element: DocxEditorElement) => (element as unknown as { core: EditorCore }).core;
const viewOf = (element: DocxEditorElement) => coreOf(element).view!;
/** The innermost table, which holds the text `A`. */
function tableIn(element: DocxEditorElement): TableAt {
	let found: TableAt | undefined;
	viewOf(element).state.doc.descendants((table, tablePos, parent) => {
		if (table.type.name === 'table')
			found = { table, tablePos, nested: parent?.type.name === 'tableCell' };
	});
	return found!;
}
/** Each row as its cells: the text, with `|n` for a cell merged through n rows. */
const cells = (element: DocxEditorElement) =>
	tableIn(element).table.children.map((row) =>
		row.children.map((cell: Node) =>
			cell.attrs.rowspan > 1 ? `${cell.textContent}|${cell.attrs.rowspan}` : cell.textContent,
		),
	);
function caretIn(element: DocxEditorElement, text: string): void {
	const view = viewOf(element);
	let at = -1;
	view.state.doc.descendants((node, pos) => {
		if (node.isText && node.text === text) at = pos + 1;
	});
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at)));
}
const rowKinds = (element: DocxEditorElement) =>
	tableIn(element).table.children.map((row) => row.attrs.properties?.revision?.kind ?? '');
const xmlOf = async (element: DocxEditorElement) =>
	(await JSZip.loadAsync(await element.saveBytes())).file('word/document.xml')!.async('string');
const ORIGINAL = [['A', 'B|2'], ['C'], ['E', 'F']];

describe('tracked edits of tables with merged cells', () => {
	afterEach(() => document.body.replaceChildren());

	it('keeps a deleted row that starts a merge until the deletion is resolved', async () => {
		const element = await open(MERGED);
		caretIn(element, 'A');
		expect(executeTableCommand(viewOf(element), 'deleteRow')).toBe(true);
		expect(rowKinds(element)).toEqual(['delete', '', '']);
		expect(cells(element)).toEqual(ORIGINAL);
		rejectAllChanges(viewOf(element));
		expect(cells(element)).toEqual(ORIGINAL);
		expect(rowKinds(element)).toEqual(['', '', '']);
		expect(await xmlOf(element)).not.toMatch(/<w:(?:ins|del)\b/);
	});

	it('leaves an empty cell under a merge whose first row is accepted as deleted', async () => {
		const element = await open(MERGED);
		caretIn(element, 'A');
		executeTableCommand(viewOf(element), 'deleteRow');
		acceptAllChanges(viewOf(element));
		expect(cells(element)).toEqual([
			['C', ''],
			['E', 'F'],
		]);
		const saved = (await loadDocx(await element.saveBytes())).model;
		const table = saved.blocks.find((block) => block.type === 'table')!;
		expect(table.rows.map((row) => row.length)).toEqual([2, 2]);
	});

	it('takes an inserted row out of a merge again when it is rejected', async () => {
		const element = await open(MERGED);
		caretIn(element, 'A');
		executeTableCommand(viewOf(element), 'rowAfter');
		expect(cells(element)).toEqual([['A', 'B|3'], [''], ['C'], ['E', 'F']]);
		expect(rowKinds(element)).toEqual(['', 'insert', '', '']);
		rejectAllChanges(viewOf(element));
		expect(cells(element)).toEqual(ORIGINAL);
	});

	it('marks each of several rows put into the same merge', async () => {
		const element = await open(MERGED);
		for (let round = 0; round < 3; round++) {
			caretIn(element, 'A');
			executeTableCommand(viewOf(element), 'rowAfter');
		}
		expect(rowKinds(element)).toEqual(['', 'insert', 'insert', 'insert', '', '']);
		rejectAllChanges(viewOf(element));
		expect(cells(element)).toEqual(ORIGINAL);
	});

	it('records paragraphs pasted into a cell beside a merge', async () => {
		const element = await open(MERGED);
		caretIn(element, 'A');
		viewOf(element).pasteHTML('<p>one</p><p>two</p>', new Event('paste') as ClipboardEvent);
		const xml = await xmlOf(element);
		expect(xml.match(/<w:ins [^>]*><w:r>/g)?.length).toBeGreaterThanOrEqual(2);
		rejectAllChanges(viewOf(element));
		expect(cells(element)[0]).toEqual(['A', 'B|2']);
	});

	it('takes a pasted table and the break before it away again', async () => {
		const element = await open('');
		const view = viewOf(element);
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 3)));
		const enter = new KeyboardEvent('keydown', { key: 'Enter', cancelable: true });
		view.someProp('handleKeyDown', (handle) => handle(view, enter));
		view.pasteHTML(
			'<table><tr><td>x</td><td>y</td></tr></table>',
			new Event('paste') as ClipboardEvent,
		);
		expect(view.state.doc.children.map((node) => node.textContent)).toEqual([
			'Be',
			'xy',
			'fore',
			'After',
		]);
		rejectAllChanges(view);
		expect(view.state.doc.children.map((node) => node.textContent)).toEqual(['Before', 'After']);
	});

	it('puts the height of each row back when rows came since', async () => {
		const element = await open(MERGED);
		const tools = await loadWordTableTools();
		applyRowHeight(coreOf(element), tools, tableIn(element), 1, 900);
		caretIn(element, 'A');
		executeTableCommand(viewOf(element), 'rowBefore');
		const heights = () =>
			tableIn(element).table.children.map((row) => row.attrs.properties?.heightTwips ?? null);
		expect(heights()).toEqual([null, null, 900, null]);
		rejectAllChanges(viewOf(element));
		expect(cells(element)).toEqual(ORIGINAL);
		expect(heights()).toEqual([null, null, null]);
	});

	it('records and saves dragged columns of a table in a cell', async () => {
		const element = await open(NESTED);
		const tools = await loadWordTableTools();
		const move = { edge: 1, deltaTwips: 500, mode: 'neighbour' as const };
		expect(applyColumnMove(coreOf(element), tools, tableIn(element), move)).toBe(true);
		const grid = (from: DocxEditorElement) => tableIn(from).table.attrs.grid;
		expect(grid(element)).toBe('[2500,1500]');
		expect(await xmlOf(element)).toContain('<w:tblGridChange');
		const reopened = await open(await element.saveBytes());
		for (const each of [element, reopened]) {
			rejectAllChanges(viewOf(each));
			expect(grid(each)).toBe('[2000,2000]');
			expect(await xmlOf(each)).not.toMatch(/PrChange|tblGridChange/);
		}
	});
});
