// @vitest-environment jsdom
// Structure commands on tables whose rows start or end short of the grid, with legacy hMerge
// cells, and the edits that make such rows (Shift cells left and right, deleting a column through
// a merged cell, Distribute Columns over spans), through the editor and saved as Word 16 does.
import { afterEach, describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx, type Table } from 'ooxml-core/docx';
import { loadWordTableTools, tableStructureGuardPlugin } from 'ooxml-core/docx/ui';
import { history } from 'prosemirror-history';
import { EditorState, TextSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { createCellsDialog } from './cells-dialog';
import { docToModel, modelToDoc } from './model-adapter';
import { schema } from './schema';
import { canExecuteTableCommand, executeTableCommand } from './table-commands';
import { restructureWith } from './table-restructure-commands';
import { tableAt } from './test-support';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const p = (text: string) => (text ? `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>` : '<w:p/>');
const tc = (text: string, props = '', width = 2000) =>
	`<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${props}</w:tcPr>${p(text)}</w:tc>`;
const row = (n: number, trPr = '', cols = [1, 2, 3]) =>
	`<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${cols.map((c) => tc(`r${n}c${c}`)).join('')}</w:tr>`;
const doc = (rows: string) =>
	`<w:document xmlns:w="${ns}"><w:body><w:tbl><w:tblPr/><w:tblGrid>` +
	`<w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>` +
	`${rows}</w:tbl><w:sectPr/></w:body></w:document>`;
const PLAIN = doc(row(1) + row(2) + row(3));
/** Word's `span` probe: the first two cells of row 1 merged. */
const SPAN = doc(
	`<w:tr>${tc('r1c1', '<w:gridSpan w:val="2"/>', 4000)}${tc('r1c3')}</w:tr>` + row(2) + row(3),
);
/** Word's `gridbefore` probe: row 2 starts one column in, row 3 ends one column short. */
const OFFSETS = doc(
	row(1) +
		row(2, '<w:gridBefore w:val="1"/><w:wBefore w:w="2000" w:type="dxa"/>', [2, 3]) +
		row(3, '<w:gridAfter w:val="1"/><w:wAfter w:w="2000" w:type="dxa"/>', [1, 2]),
);
const HMERGE = doc(
	`<w:tr>${tc('r1c1', '<w:hMerge w:val="restart"/>')}${tc('', '<w:hMerge/>')}${tc('r1c3')}</w:tr>` +
		row(2) +
		row(3),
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
		const bytes = await loaded.save(docToModel(view.state.doc, loaded.model));
		const xml =
			(await (await JSZip.loadAsync(bytes)).file('word/document.xml')?.async('string')) ?? '';
		return { table: tableAt((await loadDocx(bytes)).model.blocks, 0), xml };
	};
	return { view, save, warnings: loaded.model.warnings };
}

const texts = (table: Table) =>
	table.rows.map((cells) =>
		cells.map((cell) => cell.paragraphs.map((q) => q.runs.map((r) => r.text).join('')).join('/')),
	);
const gaps = (table: Table) =>
	table.rows.map((_, r) => [
		table.rowProperties?.[r]?.gridBefore ?? 0,
		table.rowProperties?.[r]?.gridAfter ?? 0,
	]);

describe('Shift cells left and right', () => {
	it('deletes a cell with Shift cells left from the dialog, ending the row short', async () => {
		const ctx = await setup(PLAIN, 'r2c2');
		const dialog = createCellsDialog('delete', () => ctx.view);
		document.body.append(dialog.element);
		dialog.open();
		const radios = [...dialog.element.querySelectorAll<HTMLInputElement>('input[type=radio]')];
		expect(radios.map((radio) => radio.disabled)).toEqual([false, false, false, false]);
		expect(radios[0]!.checked).toBe(true);
		dialog.element.querySelector<HTMLButtonElement>('.dve-dialog-primary')!.click();
		const { table, xml } = await ctx.save();
		expect(texts(table)[1]).toEqual(['r2c1', 'r2c3']);
		expect(xml).toContain('<w:gridAfter w:val="1"/><w:wAfter w:w="2000" w:type="dxa"/>');
	});

	it('inserts a cell with Shift cells right, growing the grid', async () => {
		const ctx = await setup(PLAIN, 'r2c2');
		expect(executeTableCommand(ctx.view, 'insertCellsRight')).toBe(true);
		const { table } = await ctx.save();
		expect(texts(table)[1]).toEqual(['r2c1', '', 'r2c2', 'r2c3']);
		expect(gaps(table)).toEqual([
			[0, 1],
			[0, 0],
			[0, 1],
		]);
		expect(table.grid).toHaveLength(4);
	});
});

describe('rows short of the grid and merged cells', () => {
	it('deletes a column through a merged cell like Word: the whole cell goes', async () => {
		const ctx = await setup(SPAN, 'r2c1');
		expect(executeTableCommand(ctx.view, 'deleteColumn')).toBe(true);
		const { table } = await ctx.save();
		expect(texts(table)).toEqual([['r1c3'], ['r2c2', 'r2c3'], ['r3c2', 'r3c3']]);
		expect(gaps(table)[0]).toEqual([0, 1]);
	});

	it('inserts rows and columns in a table with gridBefore and gridAfter, with no load notice', async () => {
		const ctx = await setup(OFFSETS, 'r2c2');
		expect(ctx.warnings.join(' ')).not.toContain('row and column structure');
		expect(executeTableCommand(ctx.view, 'columnAfter')).toBe(true);
		expect(executeTableCommand(ctx.view, 'rowAfter')).toBe(true);
		const { table } = await ctx.save();
		expect(texts(table)).toEqual([
			['r1c1', 'r1c2', '', 'r1c3'],
			['r2c2', '', 'r2c3'],
			['', '', ''],
			['r3c1', 'r3c2', ''],
		]);
		expect(gaps(table)).toEqual([
			[0, 0],
			[1, 0],
			[1, 0],
			[0, 1],
		]);
	});

	it('edits a table with legacy hMerge cells, saving them as one gridSpan cell', async () => {
		const ctx = await setup(HMERGE, 'r1c1');
		expect(canExecuteTableCommand(ctx.view, 'rowAfter')).toBe(true);
		expect(executeTableCommand(ctx.view, 'rowAfter')).toBe(true);
		const { table, xml } = await ctx.save();
		expect(texts(table).slice(0, 2)).toEqual([
			['r1c1', 'r1c3'],
			['', ''],
		]);
		expect(xml).not.toContain('hMerge');
	});

	it("distributes the columns of a table with merged cells by evening each row's cells", async () => {
		const ctx = await setup(SPAN, 'r2c2');
		const tools = await loadWordTableTools();
		let serial = 0;
		const whole = { firstRow: 0, lastRow: 2, firstCol: 0, lastCol: 2 };
		expect(
			restructureWith(
				ctx.view,
				({ skeleton }) => tools.distributeRowCells(skeleton, whole),
				() => `d${++serial}`,
			),
		).toBe(true);
		const { table } = await ctx.save();
		expect(table.grid?.map(Number)).toEqual([2000, 1000, 1000, 2000]);
		expect(table.rows.map((cells) => cells.map((cell) => cell.widthTwips))).toEqual([
			[3000, 3000],
			[2000, 2000, 2000],
			[2000, 2000, 2000],
		]);
	});
});
