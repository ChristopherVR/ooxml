// @vitest-environment jsdom
// Keys at the edges of table cells and over text selected across them: the cells stay, in tables
// with merged cells too, and what is typed in them is saved.
import JSZip from 'jszip';
import { loadDocx, type Block } from 'ooxml-core/docx';
import { undo } from 'prosemirror-history';
import type { Node } from 'prosemirror-model';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { afterEach, describe, expect, it } from 'vitest';
import { docx } from '../../../core/docx/test-support/compare-docs';
import { openBlocksEditor } from './header-footer-editor';
import { DocxEditorElement, registerDocxEditor } from './index';

registerDocxEditor();

const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const tc = (content: string, props = '') =>
	`<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${props}</w:tcPr>${content}</w:tc>`;
/** A1 and A2 | B1 and B2, over C | D; A runs through both rows when `merged`. */
const table = (merged: boolean) =>
	`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${tc(
		p('A1') + p('A2'),
		merged ? '<w:vMerge w:val="restart"/>' : '',
	)}${tc(p('B1') + p('B2'), '<w:noWrap/>')}</w:tr><w:tr>${
		merged ? tc('<w:p/>', '<w:vMerge/>') : tc(p('C'))
	}${tc(p('D'))}</w:tr></w:tbl>`;

async function open(merged: boolean) {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	await editor.load(await docx(p('Before') + table(merged) + p('After')));
	return { editor, view: (editor as unknown as { view: EditorView }).view };
}
/** Puts the caret `offset` characters into `text`, or selects from there to `end` in `to`. */
function select(view: EditorView, text: string, offset: number, to?: string, end = 1): void {
	const at = (wanted: string) => {
		let found = -1;
		view.state.doc.descendants((node, pos) => {
			if (node.text === wanted) found = pos;
		});
		return found;
	};
	const { doc, tr } = view.state;
	const from = at(text) + offset;
	view.dispatch(tr.setSelection(TextSelection.create(doc, from, to ? at(to) + end : from)));
}
function press(view: EditorView, key: string): void {
	const event = new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true });
	view.someProp('handleKeyDown', (handle) => handle(view, event));
}
/** The paragraphs around the table, and each row as its cells' paragraphs. */
const shape = ({ state }: EditorView): unknown[] =>
	state.doc.children.map((block) =>
		block.type.name === 'table'
			? block.children.map((row) =>
					row.children.map((cell) => cell.children.map((node: Node) => node.textContent).join('/')),
				)
			: block.textContent,
	);
const saved = async (editor: DocxEditorElement) => {
	const bytes = await editor.saveBytes();
	const { blocks } = (await loadDocx(bytes)).model;
	const rows = blocks.find((block) => block.type === 'table')!.rows;
	const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
	return {
		xml,
		cells: rows.map((row) =>
			row.map((cell) =>
				cell.paragraphs.map(({ runs }) => runs.map(({ text }) => text).join('')).join('/'),
			),
		),
	};
};

afterEach(() => document.body.replaceChildren());

describe.each([false, true])('the cells of a table (merged: %s)', (merged) => {
	const rest = merged ? [['D']] : [['C', 'D']];
	const whole = ['Before', [['A1/A2', 'B1/B2'], ...rest], 'After'];

	it.each([
		['Backspace', 'A1', 0],
		['Backspace', 'B1', 0],
		['Delete', 'A2', 2],
		['Delete', 'D', 1],
		['Backspace', 'After', 0],
		['Delete', 'Before', 6],
	] as const)('stay apart for %s at %s, %i', async (key, text, offset) => {
		const { view } = await open(merged);
		select(view, text, offset);
		press(view, key);
		expect(shape(view)).toEqual(whole);
	});

	it('take and lose paragraphs, which are saved', async () => {
		const { editor, view } = await open(merged);
		select(view, 'B1', 0);
		press(view, 'Enter');
		view.dispatch(view.state.tr.insertText('new', view.state.selection.from));
		select(view, 'A2', 0);
		press(view, 'Backspace');
		expect(shape(view)).toEqual(['Before', [['A1A2', '/newB1/B2'], ...rest], 'After']);
		const { cells, xml } = await saved(editor);
		expect(cells[0]).toEqual(['A1A2', '/newB1/B2']);
		expect(xml).toContain('<w:noWrap/>');
	});

	it('take one empty paragraph after another at their end', async () => {
		const { editor, view } = await open(merged);
		select(view, 'A2', 2);
		for (let times = 0; times < 3; times++) press(view, 'Enter');
		view.dispatch(view.state.tr.insertText('new'));
		expect(shape(view)).toEqual(['Before', [['A1/A2///new', 'B1/B2'], ...rest], 'After']);
		expect((await saved(editor)).cells[0]).toEqual(['A1/A2///new', 'B1/B2']);
	});

	it('are emptied by Delete over several of them, in one undo step', async () => {
		const { editor, view } = await open(merged);
		select(view, 'A1', 1, 'B1');
		press(view, 'Delete');
		expect(shape(view)).toEqual(['Before', [['', ''], ...rest], 'After']);
		expect((await saved(editor)).cells[0]).toEqual(['', '']);
		undo(view.state, view.dispatch);
		expect(shape(view)).toEqual(whole);
	});

	it('take what is typed or pasted over several of them in the first', async () => {
		const { editor, view } = await open(merged);
		select(view, 'B1', 1, 'D');
		view.dispatch(view.state.tr.insertText('typed'));
		expect(shape(view)).toEqual(['Before', [['A1/A2', 'typed'], ...rest], 'After']);
		select(view, 'typed', 1, 'D');
		view.pasteHTML('<p>one</p><p>two</p>', new Event('paste') as ClipboardEvent);
		expect(shape(view)).toEqual(['Before', [['A1/A2', 'one/two'], ...rest], 'After']);
		expect((await saved(editor)).cells[0]).toEqual(['A1/A2', 'one/two']);
	});

	it('stay when the selection starts or ends outside of the table', async () => {
		const { editor, view } = await open(merged);
		select(view, 'Before', 1, 'B1');
		press(view, 'Delete');
		expect(shape(view)).toEqual(['B', [['', ''], ...rest], 'After']);
		select(view, 'D', 0, 'After');
		press(view, 'Backspace');
		expect(shape(view)).toEqual([
			'B',
			[
				['', ''],
				[...rest[0]!.slice(0, -1), ''],
			],
			'fter',
		]);
		expect((await saved(editor)).cells).toHaveLength(2);
	});

	it('keep their text when the selection ends where they start', async () => {
		const { view } = await open(merged);
		// What Shift+Down or a triple click selects: the line before the table and its mark.
		select(view, 'Before', 0, 'A1', 0);
		press(view, 'Delete');
		expect(shape(view)).toEqual(['', ...whole.slice(1)]);
		select(view, 'A1', 0, 'B1', 0);
		press(view, 'Delete');
		expect(shape(view)).toEqual(['', [['', 'B1/B2'], ...rest], 'After']);
	});

	it('are left alone when an empty paragraph before the table is deleted', async () => {
		const { view } = await open(merged);
		const { tr } = view.state;
		view.dispatch(tr.delete(1, 1 + 'Before'.length));
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 1)));
		press(view, 'Delete');
		expect(shape(view)).toEqual(whole.slice(1));
		expect(view.state.selection.$from.parent.textContent).toBe('A1');
	});
});

it('keeps the cells in a header too, whose text goes on being stored', () => {
	const [slot, body] = [document.createElement('div'), document.createElement('div')];
	slot.append(body);
	document.body.append(slot);
	let view!: EditorView;
	let stored: Block[] = [];
	openBlocksEditor(
		slot,
		body,
		[{ type: 'paragraph', id: 'h', runs: [{ text: 'Head' }] }],
		(blocks) => (stored = blocks),
		{ activate: (active) => (view = active) },
	);
	select(view, 'Head', 4);
	view.pasteHTML(
		'<table><tr><td>a1</td><td>b1</td></tr><tr><td>a2</td><td>b2</td></tr></table>',
		new Event('paste') as ClipboardEvent,
	);
	select(view, 'a1', 1, 'b2');
	press(view, 'Delete');
	select(view, 'Head', 4);
	view.dispatch(view.state.tr.insertText(' later'));
	const [first, table] = stored;
	expect(first).toMatchObject({ runs: [{ text: 'Head later' }] });
	expect(table?.type === 'table' && table.rows.map((row) => row.length)).toEqual([2, 2]);
});
