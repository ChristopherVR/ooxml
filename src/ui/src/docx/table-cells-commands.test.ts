// @vitest-environment jsdom
// Delete Cells and Insert Cells (shift up and down), Split Cells on several cells and Distribute
// Rows on a merged table, through the editor and saved, as Word 16 makes them.
import { afterEach, describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx, type Table } from 'ooxml-core/docx';
import { loadWordTableTools, tableStructureGuardPlugin } from 'ooxml-core/docx/ui';
import { history } from 'prosemirror-history';
import { EditorState, SelectionRange, TextSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { createCellsDialog } from './cells-dialog';
import { docToModel, modelToDoc } from './model-adapter';
import { schema } from './schema';
import { canExecuteTableCommand, executeTableCommand } from './table-commands';
import { fromRanges } from './table-cell-selection';
import { cellTab } from './table-navigation';
import { restructureWith } from './table-restructure-commands';
import { tableAt } from './test-support';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const p = (text: string) => (text ? `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>` : '<w:p/>');
const tc = (text: string, props = '') =>
	`<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${props}</w:tcPr>${p(text)}</w:tc>`;
const doc = (rows: string[][], props: Record<string, string> = {}) =>
	`<w:document xmlns:w="${ns}"><w:body><w:tbl><w:tblPr/><w:tblGrid>` +
	`${rows[0]!.map(() => '<w:gridCol w:w="2000"/>').join('')}</w:tblGrid>` +
	rows.map((row) => `<w:tr>${row.map((t) => tc(t, props[t] ?? '')).join('')}</w:tr>`).join('') +
	`</w:tbl><w:sectPr/></w:body></w:document>`;
const PLAIN = doc([
	['r1c1', 'r1c2', 'r1c3'],
	['r2c1', 'r2c2', 'r2c3'],
	['r3c1', 'r3c2', 'r3c3'],
]);
const MERGED = doc(
	[
		['r1c1', 'r1c2', 'r1c3'],
		['', 'r2c2', 'r2c3'],
		['r3c1', 'r3c2', 'r3c3'],
	],
	{ r1c1: '<w:vMerge w:val="restart"/>', '': '<w:vMerge/>' },
);

const views: EditorView[] = [];
afterEach(() => {
	for (const view of views.splice(0)) view.destroy();
	document.body.replaceChildren();
});

async function setup(xml: string, from: string, to = from) {
	const zip = new JSZip();
	zip.file('word/document.xml', xml);
	const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const node = modelToDoc(loaded.model);
	const at = (text: string) => {
		let found = -1;
		node.descendants((child, pos) => {
			if (found < 0 && child.type === schema.nodes.paragraph && child.textContent === text)
				found = pos + 1;
			return found < 0;
		});
		return found;
	};
	const state = EditorState.create({
		doc: node,
		selection: TextSelection.create(node, at(from), at(to)),
		plugins: [history(), tableStructureGuardPlugin()],
	});
	const host = document.createElement('div');
	document.body.append(host);
	const view = new EditorView(host, { state });
	views.push(view);
	const save = async () => {
		const model = docToModel(view.state.doc, loaded.model);
		const bytes = await loaded.save(model);
		const xml =
			(await (await JSZip.loadAsync(bytes)).file('word/document.xml')?.async('string')) ?? '';
		return { table: tableAt((await loadDocx(bytes)).model.blocks, 0), xml };
	};
	return { view, save };
}

const texts = (table: Table) =>
	table.rows.map((row) =>
		row.map((cell) => cell.paragraphs.map((q) => q.runs.map((r) => r.text).join('')).join('/')),
	);

describe('Delete Cells and Insert Cells', () => {
	it('shifts cells up in a plain table', async () => {
		const ctx = await setup(PLAIN, 'r1c2', 'r2c2');
		expect(executeTableCommand(ctx.view, 'deleteCellsUp')).toBe(true);
		expect(texts((await ctx.save()).table)).toEqual([
			['r1c1', 'r3c2', 'r1c3'],
			['r2c1', '', 'r2c3'],
			['r3c1', '', 'r3c3'],
		]);
	});

	it('shifts cells down beside a vertical merge, adding a row', async () => {
		const ctx = await setup(MERGED, 'r1c2');
		expect(executeTableCommand(ctx.view, 'insertCellsDown')).toBe(true);
		const { table } = await ctx.save();
		expect(texts(table)).toEqual([
			['r1c1', '', 'r1c3'],
			['', 'r1c2', 'r2c3'],
			['r3c1', 'r2c2', 'r3c3'],
			['', 'r3c2', ''],
		]);
		expect(table.rows[1]![0]!.verticalMerge).toBe('continue');
	});

	it('refuses to shift cells through a vertical merge', async () => {
		const ctx = await setup(MERGED, 'r1c1');
		expect(canExecuteTableCommand(ctx.view, 'deleteCellsUp')).toBe(false);
		expect(canExecuteTableCommand(ctx.view, 'deleteRow')).toBe(true);
	});

	it('offers the dialog choices the table allows', async () => {
		const ctx = await setup(MERGED, 'r1c1');
		const dialog = createCellsDialog('delete', () => ctx.view);
		document.body.append(dialog.element);
		dialog.open();
		const radios = [...dialog.element.querySelectorAll<HTMLInputElement>('input[type=radio]')];
		// Shifting the cells of a vertical merge sideways or up is refused, as in Word.
		expect(radios.map((radio) => radio.disabled)).toEqual([true, true, false, false]);
		expect(radios[2]!.checked).toBe(true);
		dialog.element.querySelector<HTMLButtonElement>('.dve-dialog-primary')!.click();
		// The caret's cell spans two rows; Delete entire row takes the first of them.
		expect(texts((await ctx.save()).table)).toEqual([
			['', 'r2c2', 'r2c3'],
			['r3c1', 'r3c2', 'r3c3'],
		]);
	});

	it('takes all the rows of a merged cell that is selected as a whole', async () => {
		const ctx = await setup(MERGED, 'r1c1');
		const { $from } = ctx.view.state.selection;
		const cell = new SelectionRange($from, ctx.view.state.doc.resolve($from.end()));
		ctx.view.dispatch(ctx.view.state.tr.setSelection(fromRanges([cell], ctx.view.state.doc)));
		expect(executeTableCommand(ctx.view, 'deleteRow')).toBe(true);
		expect(texts((await ctx.save()).table)).toEqual([['r3c1', 'r3c2', 'r3c3']]);
	});
});

describe('Split Cells and Distribute on several cells', () => {
	it('merges a block before splitting it, dealing the paragraphs out', async () => {
		const ctx = await setup(PLAIN, 'r1c1', 'r2c2');
		expect(executeTableCommand(ctx.view, 'splitCell', { rows: 2, columns: 2, merge: true })).toBe(
			true,
		);
		expect(texts((await ctx.save()).table).map((row) => row.slice(0, 2))).toEqual([
			['r1c1/r1c2', 'r2c1/r2c2'],
			['', ''],
			['r3c1', 'r3c2'],
		]);
	});

	it('splits each selected cell when they are not merged first', async () => {
		const ctx = await setup(PLAIN, 'r1c1', 'r1c2');
		expect(executeTableCommand(ctx.view, 'splitCell', { rows: 1, columns: 2, merge: false })).toBe(
			true,
		);
		const { table } = await ctx.save();
		expect(texts(table)[0]).toEqual(['r1c1', '', 'r1c2', '', 'r1c3']);
		expect(table.grid).toHaveLength(5);
	});

	it('distributes the rows of a merged table', async () => {
		const ctx = await setup(MERGED, 'r2c2');
		const tools = await loadWordTableTools();
		let serial = 0;
		expect(
			restructureWith(
				ctx.view,
				({ skeleton }) => tools.resizeTableRows(skeleton, 0, 2, [1200, 300, 600]),
				() => `d${++serial}`,
			),
		).toBe(true);
		const { table, xml } = await ctx.save();
		expect(table.rowProperties?.map((row) => row.heightTwips)).toEqual([700, 700, 700]);
		expect(table.rows[1]![0]!.verticalMerge).toBe('continue');
		expect(xml.match(/<w:trHeight w:val="700"/g)).toHaveLength(3);
	});

	it('adds a row with Tab in the last cell of a merged table and goes to it', async () => {
		const ctx = await setup(MERGED, 'r3c3');
		expect(cellTab(1)(ctx.view.state, ctx.view.dispatch, ctx.view)).toBe(true);
		const { $from } = ctx.view.state.selection;
		const table = $from.node($from.depth - 3);
		expect(table.childCount).toBe(4);
		expect($from.node($from.depth - 2)).toBe(table.lastChild);
		expect($from.index($from.depth - 2)).toBe(0);
	});
});
