// @vitest-environment jsdom
// Tables pasted into the editor and saved: from this editor, a page, Excel and Word.
import JSZip from 'jszip';
import { loadDocx, type Table } from 'ooxml-core/docx';
import { rejectAllChanges } from 'ooxml-core/docx/ui';
import type { Node } from 'prosemirror-model';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { afterEach, describe, expect, it } from 'vitest';
import { docx } from '../../../core/docx/test-support/compare-docs';
import { DocxEditorElement, registerDocxEditor } from './index';
import { readBytes } from './picture-commands';
import { executeTableCommand } from './table-commands';

registerDocxEditor();
afterEach(() => document.body.replaceChildren());

const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const cell = (content: string, props = '') =>
	`<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${props}</w:tcPr>${content}</w:tc>`;
const TABLE =
	'<w:tbl><w:tblPr><w:tblStyle w:val="Report"/><w:tblW w:w="0" w:type="auto"/><w:jc w:val="center"/>' +
	'<w:tblCellSpacing w:w="40" w:type="dxa"/><w:tblBorders><w:top w:val="double" w:sz="6" w:space="0" w:color="00AA55"/></w:tblBorders>' +
	'<w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="200" w:type="dxa"/></w:tblCellMar></w:tblPr>' +
	'<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
	`<w:tr><w:trPr><w:trHeight w:val="700" w:hRule="exact"/><w:tblHeader/></w:trPr>${cell(p('one'), '<w:vMerge w:val="restart"/><w:shd w:val="clear" w:color="auto" w:fill="FFEEAA"/>')}${cell(p('two'), '<w:vAlign w:val="bottom"/>')}</w:tr>` +
	`<w:tr>${cell('<w:p/>', '<w:vMerge/>')}${cell(p('three'))}</w:tr></w:tbl>`;
const REPORT =
	'<w:style w:type="table" w:styleId="Report"><w:name w:val="Report"/><w:tblPr><w:tblBorders>' +
	'<w:bottom w:val="single" w:sz="12" w:space="0" w:color="0000FF"/></w:tblBorders></w:tblPr></w:style>';

async function open(body: string, { styles = '', track = false } = {}) {
	const zip = await JSZip.loadAsync(await docx(body));
	if (styles)
		zip.file(
			'word/styles.xml',
			`<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${styles}</w:styles>`,
		);
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	editor.documentModel = track ? { ...model, trackChanges: true } : model;
	document.body.append(editor);
	const { view } = editor as unknown as { view: EditorView };
	return { editor, view };
}
/** Selects from the start of the text `first` to the end of `last`. */
function select(view: EditorView, first: string, last: string, from = 0, to = last.length) {
	let start = -1;
	let end = -1;
	view.state.doc.descendants((node, pos) => {
		if (node.text === first && start < 0) start = pos + from;
		if (node.text === last) end = pos + to;
	});
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, start, end)));
}
const paste = (view: EditorView, html: string) =>
	view.pasteHTML(html, new Event('paste') as ClipboardEvent);
const copy = (view: EditorView) =>
	view.serializeForClipboard(view.state.selection.content()).dom.innerHTML;
/** Paragraphs as their text, tables as rows of cells, a cell of one paragraph as that. */
const shape = (node: Node): unknown => {
	if (node.type.name === 'paragraph') return node.textContent;
	const parts = node.children.map(shape);
	return node.type.name === 'tableCell' && parts.length === 1 ? parts[0] : parts;
};
async function saved(editor: DocxEditorElement) {
	const bytes = await readBytes(await editor.save());
	const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
	const { blocks } = (await loadDocx(bytes)).model;
	return { xml, table: blocks.find((block): block is Table => block.type === 'table')! };
}
const PLAIN = '<table border="1"><tr><td>1</td><td>2</td></tr></table>';

describe('where a pasted table goes', () => {
	it.each([
		['in the middle', 2, 2, ['ab', [['1', '2']], 'cd', 'zz']],
		['at the start', 0, 0, [[['1', '2']], 'abcd', 'zz']],
		['at the end', 4, 4, ['abcd', [['1', '2']], '', 'zz']],
		['over text', 1, 3, ['a', [['1', '2']], 'd', 'zz']],
	])('%s of a paragraph', async (_name, from, to, expected) => {
		const { editor, view } = await open(p('abcd') + p('zz'));
		select(view, 'abcd', 'abcd', from, to);
		paste(view, PLAIN);
		expect(shape(view.state.doc)).toEqual(expected);
		expect((await saved(editor)).table.rows[0]).toHaveLength(2);
	});

	it('goes whole into a cell', async () => {
		const { view, editor } = await open(TABLE + p('end'));
		select(view, 'three', 'three', 5);
		paste(view, PLAIN);
		const [, row] = view.state.doc.firstChild!.children;
		expect(shape(row!.lastChild!)).toEqual(['three', [['1', '2']], '']);
		expect((await saved(editor)).xml.match(/<w:tbl>/g)).toHaveLength(2);
	});

	it('stays in the first of the cells it is pasted over', async () => {
		const plain = TABLE.replaceAll(/<w:vMerge[^>]*>/g, '');
		for (const html of [PLAIN, `<p>x</p>${PLAIN}`]) {
			const { view, editor } = await open(plain + p('end'));
			select(view, 'one', 'two', 0, 1);
			paste(view, html);
			const [row, next] = view.state.doc.firstChild!.children;
			const before = html === PLAIN ? [] : ['x'];
			expect(shape(row!.firstChild!)).toEqual([...before, [['1', '2']], '']);
			expect(shape(row!.lastChild!)).toBe('two');
			expect(shape(next!)).toEqual(['', 'three']);
			expect((await saved(editor)).table.rows.map((cells) => cells.length)).toEqual([2, 2]);
		}
	});

	it('and so do paragraphs, into a cell of a table with merged cells', async () => {
		const { view, editor } = await open(TABLE + p('end'));
		select(view, 'three', 'three', 2, 2);
		paste(view, '<p>x</p><p>y</p>');
		expect(shape(view.state.doc.firstChild!)).toEqual([['one', 'two'], [['thx', 'yree']]]);
		expect((await saved(editor)).table.rows[1]![1]!.paragraphs).toHaveLength(2);
	});

	it('fills an empty cell with text and a table, without a line before them', async () => {
		const target = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell('<w:p/>')}</w:tr></w:tbl>`;
		const { view } = await open(p('text') + TABLE + p('end') + target + p('last'));
		select(view, 'text', 'end');
		const html = copy(view);
		const { doc } = view.state;
		const at = doc.content.size - doc.lastChild!.nodeSize - doc.child(3).nodeSize + 4;
		view.dispatch(view.state.tr.setSelection(TextSelection.create(doc, at)));
		paste(view, html);
		expect(shape(view.state.doc.child(3))).toEqual([
			[['text', [['one', 'two'], ['three']], 'end']],
		]);
	});

	it.each([
		['a plain table', TABLE.replaceAll(/<w:vMerge[^>]*>/g, ''), 'one'],
		['a table with merged cells', TABLE, 'one'],
	])('stays in the cell at the start of the first one of %s', async (_name, table, first) => {
		const { view, editor } = await open(table + p('end'));
		select(view, first, first, 0, 0);
		paste(view, PLAIN);
		expect(view.state.doc.childCount).toBe(2);
		const [row] = view.state.doc.firstChild!.children;
		expect(shape(row!.firstChild!)).toEqual([[['1', '2']], 'one']);
		expect(view.state.selection.$from.parent.textContent).toBe('one');
		expect((await saved(editor)).xml.match(/<w:tbl>/g)).toHaveLength(2);
	});

	it('pastes text cut from within one cell as text', async () => {
		const { view } = await open(TABLE + p('abcd'));
		select(view, 'three', 'three', 1, 3);
		const html = copy(view);
		select(view, 'abcd', 'abcd', 2, 2);
		paste(view, html);
		expect(view.state.doc.lastChild!.textContent).toBe('abhrcd');
		expect(view.state.doc.childCount).toBe(2);
	});
});

describe('a table copied in this editor', () => {
	const copied = async () => {
		const { view } = await open(TABLE + p('end'), { styles: REPORT });
		select(view, 'one', 'three');
		return copy(view);
	};

	it('keeps its style and formatting where the style is known', async () => {
		const { editor, view } = await open(p('end'), { styles: REPORT });
		select(view, 'end', 'end', 0, 0);
		paste(view, await copied());
		const { table, xml } = await saved(editor);
		expect(table).toMatchObject({ style: 'Report', alignment: 'center', grid: [2000, 3000] });
		expect(table.borders).toEqual({
			top: { style: 'double', sizeEighthPoints: 6, color: '#00AA55' },
		});
		expect(xml).toContain('<w:tblCellSpacing w:w="40" w:type="dxa"/>');
		expect(xml).toContain('<w:trHeight w:val="700" w:hRule="exact"/>');
		expect(table.rows[0]!.map((each) => each.verticalMerge)).toEqual(['restart', undefined]);
		expect(table.rows[1]![0]!.verticalMerge).toBe('continue');
		expect(table.rows[0]![0]!.shadingFill).toBe('#FFEEAA');
		expect(table.rows[0]![1]!.verticalAlign).toBe('bottom');
	});

	it('takes the look of a style that is not there along', async () => {
		const { editor, view } = await open(p('end'));
		select(view, 'end', 'end', 0, 0);
		paste(view, await copied());
		const { table } = await saved(editor);
		expect(table.style).toBeUndefined();
		expect(table.borders?.top?.style).toBe('double');
		expect(table.rows[0]![0]!.shadingFill).toBe('#FFEEAA');
	});
});

it('copies a pattern as the colour it shows', async () => {
	const { view } = await open(
		TABLE.replace('w:val="clear" w:color="auto" w:fill="FFEEAA"', 'w:val="pct20" w:fill="FFFF00"') +
			p('end'),
	);
	select(view, 'one', 'three');
	const html = copy(view);
	const { editor, view: other } = await open(p('end'));
	select(other, 'end', 'end', 0, 0);
	paste(other, html);
	expect((await saved(editor)).table.rows[0]![0]!.shadingFill?.toLowerCase()).toBe('#cccc00');
});

it('keeps the cells and lines of an Excel range', async () => {
	const { editor, view } = await open(p('end'));
	select(view, 'end', 'end', 0, 0);
	paste(
		view,
		"<html><head><style><!--td {padding:0px;border:none;} .a {border:.5pt solid windowtext;background:yellow;}--></style></head><body><table border=0 cellpadding=0 cellspacing=0 width=192 style='border-collapse:collapse;width:144pt'><col width=64 style='width:48pt'><col width=128 style='width:96pt'><!--StartFragment--><tr height=20 style='height:15.0pt'><td class=a>1</td><td class=a>2</td></tr><!--EndFragment--></table></body></html>",
	);
	const { table } = await saved(editor);
	expect(table.grid).toEqual([960, 1920]);
	const [first] = table.rows[0]!;
	expect(first!.shadingFill).toBe('#FFFF00');
	expect(first!.borders?.left).toEqual({ style: 'single', sizeEighthPoints: 4 });
	expect(table.rowProperties?.[0]).toMatchObject({ heightTwips: 300, heightRule: 'atLeast' });
});

it('saves a table with cells merged down in both columns', async () => {
	const { editor, view } = await open(p('end'));
	select(view, 'end', 'end', 0, 0);
	paste(
		view,
		'<table><tr><td rowspan=2>a</td><td>b</td><td rowspan=2>c</td></tr><tr><td>d</td></tr></table>',
	);
	const { table } = await saved(editor);
	expect(table.rows.map((row) => row.map((each) => each.verticalMerge))).toEqual([
		['restart', undefined, 'restart'],
		['continue', undefined, 'continue'],
	]);
});

it.each(['a', 'd'])(
	'saves what is typed into cell %s of a table with merged cells',
	async (text) => {
		const { editor, view } = await open(p('end'));
		select(view, 'end', 'end', 0, 0);
		paste(view, '<table><tr><td rowspan=2>a</td><td>b</td></tr><tr><td>d</td></tr></table>');
		for (const typed of ['1', '2']) {
			select(view, text, text, text.length);
			view.dispatch(view.state.tr.insertText(typed));
			text += typed;
			const { table } = await saved(editor);
			expect(
				table.rows.flat().flatMap((each) => each.paragraphs[0]!.runs.map((run) => run.text)),
			).toContain(text);
		}
	},
);

it('keeps the text of tables too deep in others, without those tables', async () => {
	const { view } = await open(p('end'));
	select(view, 'end', 'end', 0, 0);
	const levels = Array.from({ length: 30 }, (_, level) => `[${level}]`);
	paste(
		view,
		levels.map((text) => `<table><tr><td>${text}`).join('') + '</td></tr></table>'.repeat(30),
	);
	let tables = 0;
	view.state.doc.descendants(({ type }) => void (tables += Number(type.name === 'table')));
	expect(tables).toBe(20);
	expect(view.state.doc.textContent).toBe(`${levels.join('')}end`);
});

it('keeps the look of a cell that Enter starts with a new paragraph', async () => {
	const { editor, view } = await open(p('end'));
	select(view, 'end', 'end', 0, 0);
	paste(
		view,
		'<table><tr><td rowspan=2 style="background:#ffff00">a</td><td>b</td></tr><tr><td>d</td></tr></table>',
	);
	select(view, 'a', 'a', 0, 0);
	const enter = new KeyboardEvent('keydown', { key: 'Enter', cancelable: true });
	view.someProp('handleKeyDown', (handle) => handle(view, enter));
	// The next edit starts from what the first one left.
	view.dispatch(view.state.tr.insertText('1'));
	const [first] = (await saved(editor)).table.rows[0]!;
	expect(first!.paragraphs.map(({ runs }) => runs.map(({ text }) => text).join(''))).toEqual([
		'',
		'1a',
	]);
	expect(first!.shadingFill).toBe('#FFFF00');
	expect(first!.verticalMerge).toBe('restart');
});

it('ends every cell with a paragraph, also one that ends with a table on the page', async () => {
	const { editor, view } = await open(p('end'));
	select(view, 'end', 'end', 0, 0);
	paste(
		view,
		'<table><tr><td>a<table><tr><td>in</td></tr></table></td><td rowspan=2>b</td></tr><tr><td>c</td></tr></table>',
	);
	select(view, 'c', 'c', 1);
	expect(executeTableCommand(view, 'rowAfter')).toBe(true);
	const { xml, table } = await saved(editor);
	expect(xml).not.toContain('</w:tbl></w:tc>');
	expect(table.rows).toHaveLength(3);
});

it('takes only known properties from the slice a page says to be ours', async () => {
	const { editor, view } = await open(p('end'));
	select(view, 'end', 'end', 0, 0);
	const context = JSON.stringify([
		'table',
		{
			id: 'p0',
			widthTwips: 1e9,
			tableStyleId: 'x"/><w:evil/>',
			borders: '{"top":{"style":"url(x)","color":"red;x"}}',
			sourceXml: '<w:evil/>',
		},
		'tableRow',
		{ properties: { gridBefore: 1e9, contentControl: { id: '1' }, revision: { id: '1' } } },
	]).replaceAll('"', '&quot;');
	paste(view, `<td data-pm-slice="0 0 ${context}" colspan="100000" rowspan="1e9">x</td>`);
	const { xml, table } = await saved(editor);
	expect(xml).not.toMatch(/evil|url|red|w:sdt|w:ins/);
	expect(table.rows).toHaveLength(1);
	expect(table.rows[0]![0]!.gridSpan ?? 1).toBeLessThanOrEqual(63);
});

it('marks the rows of a pasted table inserted while changes are tracked', async () => {
	const { editor, view } = await open(p('abcd') + p('zz'), { track: true });
	select(view, 'abcd', 'abcd', 2, 2);
	paste(view, PLAIN);
	expect((await saved(editor)).table.rowProperties?.[0]?.revision?.kind).toBe('insert');
	rejectAllChanges(view);
	expect(shape(view.state.doc)).toEqual(['ab', 'cd', 'zz']);
});

it('gives the text of a cell the colour and weight its cell has', async () => {
	const { editor, view } = await open(p('end'));
	select(view, 'end', 'end', 0, 0);
	paste(view, '<table><tr><th style="background:#1f4e79;color:white">Plan</th></tr></table>');
	const [run] = (await saved(editor)).table.rows[0]![0]!.paragraphs[0]!.runs;
	expect(run).toMatchObject({ text: 'Plan', bold: true, color: '#ffffff' });
});
