import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import {
	effectiveCellSpacing,
	readCellSpacing,
	spacingAdditions,
	tableCellSpacing,
} from './cell-spacing';
import { setTableCellSpacing, tableCellGap } from './cell-spacing-edit';
import { fixedTableGrid } from './fixed-grid';
import { loadDocx, twips, type Table } from './index';
import { setTableGridWidths } from './table-properties-edit';
import { resizeTableColumns } from './table-layout-edit';
import { layOutCase, wordTableBytes, wordTableCases } from './test-support/word-tables';

const cases = wordTableCases(
	new URL('./__fixtures__/table-cell-spacing/word-tables.json', import.meta.url),
);
const dxa = (w: string) => ({ w, type: 'dxa' });
const partsOf = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
/** The cell spacing elements of a document with the rows and property lists they are in. */
const spacingMarkup = async (bytes: Uint8Array) =>
	(await partsOf(bytes)).match(/<w:tblCellSpacing[^>]*>|<w:tr[ >]|<w:trPr>|<w:tblPrEx>/g);

async function opened(name: string) {
	const document = await loadDocx(await wordTableBytes(cases[name]!));
	const index = document.model.blocks.findIndex((block) => block.type === 'table');
	const table = document.model.blocks[index] as Table;
	const save = (next: Table) => {
		const model = structuredClone(document.model);
		model.blocks[index] = next;
		return document.save(model);
	};
	return { ...document, table, save };
}

describe('w:tblCellSpacing', () => {
	it('is a width in twips only: any other type is no spacing', () => {
		expect(readCellSpacing(undefined)).toBeUndefined();
		expect(readCellSpacing(dxa('120'))).toBe(120);
		expect(readCellSpacing({ w: '120' })).toBe(120);
		expect(readCellSpacing(dxa('0'))).toBe(0);
		// Word draws a table with a negative value as one without spacing.
		expect(readCellSpacing(dxa('-20'))).toBe('none');
		expect(readCellSpacing(dxa('9999999'))).toBe(31680);
		for (const type of ['nil', 'auto', 'pct'])
			expect(readCellSpacing({ w: '120', type })).toBe('none');
	});

	it('takes the row, then its table exceptions, the table, and the style', () => {
		const row = {
			writtenProperties: { tblCellSpacing: dxa('30') },
			tableOverrides: { cellSpacing: dxa('40') },
		};
		const style = { table: twips(60), row: twips(70) };
		expect(effectiveCellSpacing(row, twips(50), style)).toBe(30);
		expect(effectiveCellSpacing({ tableOverrides: row.tableOverrides }, twips(50), style)).toBe(40);
		expect(effectiveCellSpacing({}, twips(50), style)).toBe(50);
		expect(effectiveCellSpacing({}, undefined, style)).toBe(70);
		expect(effectiveCellSpacing({}, undefined, { table: twips(60) })).toBe(60);
		expect(effectiveCellSpacing({}, 'none', style)).toBeUndefined();
	});

	it('adds twice the value at the edges of a table and once at each side of an inner edge', () => {
		expect(spacingAdditions(3, 120)).toEqual([360, 240, 360]);
		expect(spacingAdditions(1, 120)).toEqual([480]);
	});

	it('is read from table exceptions and from table styles', async () => {
		const exceptions = await opened('ex-mid');
		expect(tableCellSpacing(exceptions.table, exceptions.model.tableStyles)).toEqual([60, 120, 60]);
		const styled = await opened('sty');
		expect(styled.model.tableStyles!.styles.S!.cellSpacing).toEqual({ table: 120 });
		expect(tableCellSpacing(styled.table, styled.model.tableStyles)).toEqual([120, 120, 120]);
		const styledRow = await opened('styledtr');
		expect(tableCellSpacing(styledRow.table, styledRow.model.tableStyles)).toEqual([120, 120]);
		const plain = await opened('plain');
		expect(tableCellSpacing(plain.table, plain.model.tableStyles)).toBeUndefined();
	});
});

describe('saving cell spacing', () => {
	it.each(['tbl120', 'ex-mid', 'ex-vs-tr', 'sty', 'sty-nil'])(
		'keeps the elements of %s when text changes',
		async (name) => {
			const { table, save } = await opened(name);
			const next = structuredClone(table);
			next.rows[0]![0]!.paragraphs[0]!.runs[0]!.text = 'changed';
			const saved = await save(next);
			expect(await partsOf(saved)).toContain('changed');
			expect(await spacingMarkup(saved)).toEqual(
				await spacingMarkup(await wordTableBytes(cases[name]!)),
			);
		},
	);

	it('sets the gap on the table and on every row, as Word writes it', async () => {
		const { table, model, save } = await opened('plain');
		const next = setTableCellSpacing(table, 288, model.tableStyles);
		expect(tableCellGap(next)).toBe(288);
		const element = '<w:tblCellSpacing w:w="144" w:type="dxa"/>';
		const saved = await save(next);
		expect(await spacingMarkup(saved)).toEqual([
			element,
			...table.rows.flatMap(() => ['<w:tr>', '<w:trPr>', element]),
		]);
		// The schema has it between w:jc and w:tblInd.
		expect(await partsOf(saved)).toMatch(
			/<w:tblW [^>]*\/><w:tblCellSpacing [^>]*\/><w:tblBorders>/,
		);
	});

	it.each(['tbl120', 'ex-mid', 'sty', 'ex-vs-tr'])('clears every spacing of %s', async (name) => {
		const { table, model, save } = await opened(name);
		expect(tableCellGap(table, model.tableStyles)).toBeGreaterThan(0);
		const cleared = await loadDocx(
			await save(setTableCellSpacing(table, undefined, model.tableStyles)),
		);
		const again = cleared.model.blocks.find((block): block is Table => block.type === 'table')!;
		expect(tableCellGap(again, cleared.model.tableStyles)).toBeUndefined();
	});

	it('leaves no element behind where nothing else gave spacing', async () => {
		const { table, save } = await opened('row120');
		const xml = await partsOf(await save(setTableCellSpacing(table, undefined)));
		expect(xml).not.toContain('tblCellSpacing');
		expect(xml).not.toContain('<w:trPr');
	});

	it('refuses a gap that is no length', () => {
		const table: Table = { type: 'table', id: 't', rows: [[{ paragraphs: [] }]] };
		expect(() => setTableCellSpacing(table, -1)).toThrow(RangeError);
		expect(() => setTableCellSpacing(table, Number.NaN)).toThrow(RangeError);
	});
});

describe('column widths of a table with cell spacing', () => {
	const fixed = (widths: number[], widthTwips?: number): Table => ({
		type: 'table',
		id: 't',
		layout: 'fixed',
		grid: widths.map(twips),
		...(widthTwips ? { widthTwips: twips(widthTwips) } : {}),
		writtenProperties: { tblCellSpacing: dxa('120') },
		rows: [widths.map((width) => ({ paragraphs: [], widthTwips: twips(width) }))],
	});

	it('takes the preferred width of a cell as the width of its box', () => {
		expect(fixedTableGrid(fixed([2000, 2000, 2000]), undefined, 120)).toEqual([2360, 2240, 2360]);
		// Without spacing the same table keeps its grid object.
		const plain = fixed([2000, 2000, 2000]);
		expect(fixedTableGrid(plain)).toEqual(plain.grid);
	});

	it('writes box widths to the cells and the space around them to the grid', () => {
		const table = setTableGridWidths(fixed([2000, 2000, 2000]), [2360, 2240, 2360]);
		expect(table.rows[0]!.map((cell) => cell.widthTwips)).toEqual([2000, 2000, 2000]);
	});

	it('gives the cells of a column the chosen width, whatever the spacing', async () => {
		const { table } = await layOutCase(cases.tbl120!);
		const wider = resizeTableColumns(table, 1, 1, 9360, 2160);
		expect(wider.rows[0]!.map((cell) => cell.widthTwips)).toEqual([1680, 2160, 1680]);
		expect(wider.grid).toEqual([2040, 2400, 2040]);
		expect(wider.widthTwips).toBe(6480);
		const even = resizeTableColumns(wider, 0, 2, 9360);
		expect(even.rows[0]!.map((cell) => cell.widthTwips)).toEqual([1840, 1840, 1840]);
	});
});
