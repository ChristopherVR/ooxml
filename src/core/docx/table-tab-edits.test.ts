import { describe, expect, it } from 'vitest';
import { createDocument, loadDocx, saveDocx, twips, type Table } from './index';
import { fixedTableGrid } from './fixed-grid';
import { repeatTableRows, resizeTableColumns } from './table-layout-edit';
import {
	evaluateTableFormula,
	sortTableRows,
	tableFormulaRuns,
	tableToText,
} from './table-data-edit';
import { TABLE_STYLE_PRESETS, installTableStylePreset } from './table-style-presets';
import { expectTable } from './test-support/access';
import { adaptDocumentModel } from './layout/adapter';
import { tableCellViews } from './ui/table-cell-views';
import { loadWordTableTools } from './ui';

function makeTable(): Table {
	return {
		type: 'table',
		id: 'table',
		grid: [twips(1800), twips(2700), twips(3900)],
		rows: [
			['12', '6', '50'],
			['2', 'result', '3'],
			['8', '4', '70'],
		].map((values, ri) =>
			values.map((text, ci) => ({
				widthPercent: 1 / values.length,
				paragraphs: [
					{ type: 'paragraph', id: `cell-${ri}-${ci}`, runs: [{ text, bold: ci === 1 }] },
				],
			})),
		),
	};
}

describe('Word table contextual operations', () => {
	it('round trips sizing and each AutoFit mode through new and existing package writes', async () => {
		const { autoFitTable, resizeTableColumns, resizeTableRows } = await loadWordTableTools();
		const model = createDocument();
		const resized = resizeTableColumns(makeTable(), 0, 1, 8400);
		model.blocks = [resizeTableRows(resized, 0, 1, [250, 370, 200])];
		let document = await loadDocx(await saveDocx(model));
		let table = expectTable(document.model.blocks[0]);
		expect(table.layout).toBe('fixed');
		expect(table.grid).toEqual([2250, 2250, 3900]);
		expect(table.rows[1]?.map((cell) => cell.widthTwips)).toEqual([2250, 2250, 3900]);
		expect(table.rows[1]?.[2]?.widthPercent).toBeUndefined();
		expect(table.rowProperties?.map((row) => row.heightTwips)).toEqual([310, 310, undefined]);
		for (const mode of ['window', 'contents', 'fixed'] as const) {
			document.model.blocks[0] = autoFitTable(table, mode);
			document = await loadDocx(await document.save());
			table = expectTable(document.model.blocks[0]);
			expect(table.layout).toBe(mode === 'fixed' ? 'fixed' : 'autofit');
			expect(table.widthPercent).toBe(mode === 'window' ? 1 : undefined);
			expect(
				table.rows[0]?.every(
					(cell) => cell.widthTwips === undefined && cell.widthPercent === undefined,
				),
			).toBe(true);
		}
	});

	it('resizes one grid column without mutating its source or moving the other columns', () => {
		const table = makeTable();
		const resized = resizeTableColumns(table, 1, 1, 8400, 1440);
		expect(table.grid).toEqual([1800, 2700, 3900]);
		expect(resized.grid).toEqual([1800, 1440, 3900]);
		expect(resized.widthTwips).toBe(7140);
		expect(table.rows[0]?.[0]?.widthPercent).toBeCloseTo(1 / 3);
		for (const row of resized.rows) {
			expect(row.map((cell) => cell.widthTwips)).toEqual([1800, 1440, 3900]);
			expect(row.some((cell) => cell.widthPercent !== undefined)).toBe(false);
		}
	});

	const width = (value: number) => ({ widthTwips: twips(value) });
	const share = (widthPercent: number) => ({ widthPercent });
	it.each<[string, number[], object[], Partial<Table>, number[]]>([
		// The cells disagree with the grid: the columns on the page are those of the cells.
		['narrow cells', [2500, 2500], [width(1000), width(1000)], width(5000), [3000, 2500]],
		['wide cells', [2000, 2000], [width(3000), width(3000)], width(4000), [3000, 2000]],
		['halves', [4680, 4680], [share(0.5), share(0.5)], share(1), [3000, 4680]],
		['small shares', [4680, 4680], [share(0.2), share(0.2)], { layout: 'autofit' }, [3000, 4680]],
	])('lays a column out at the width typed for it: %s', (_name, grid, cells, own, expected) => {
		const row = cells.map((cell) => ({ ...cell, paragraphs: [] }));
		const table: Table = {
			type: 'table',
			id: 'table',
			layout: 'fixed',
			grid: grid.map(twips),
			rows: [row, structuredClone(row)],
			...own,
		};
		const resized = resizeTableColumns(table, 0, 0, 9360, 3000);
		expect(resized.grid).toEqual(expected);
		expect(fixedTableGrid(resized)).toEqual(expected);
	});

	// Word 16 saves the columns 2373, 1280, 3273 and 2445 after `Column.Width = 64`.
	it('keeps the other columns of a percentage table where they are drawn', () => {
		const grid = [1320, 700, 1820, 1360];
		const row = grid.map((value) => ({ ...width(value), paragraphs: [] }));
		const table: Table = {
			type: 'table',
			id: 'table',
			widthPercent: 1,
			grid: grid.map(twips),
			rows: [row, structuredClone(row)],
		};
		const drawn = [2380, 1263, 3283, 2454];
		const resized = resizeTableColumns(table, 1, 1, 9360, 1280, undefined, drawn);
		expect(resized.grid).toEqual([2380, 1280, 3283, 2454]);
		expect(resized.rows[1]?.map((cell) => cell.widthTwips)).toEqual(resized.grid);
		// Without a page the saved grid is fitted to the width of the table.
		const headless = resizeTableColumns(table, 1, 1, 9360, 1280);
		expect(headless.grid).toEqual([2374, 1280, 3273, 2446]);
		const { widthPercent: _share, ...rest } = table;
		const absolute: Table = { ...rest, widthTwips: twips(9000) };
		expect(resizeTableColumns(absolute, 1, 1, 9360, 1280).grid).toEqual([2285, 1280, 3150, 2354]);
		// A share of a text column nobody knows is not guessed: the saved grid stays.
		expect(resizeTableColumns(table, 1, 1, undefined, 1280).grid).toEqual([1320, 1280, 1820, 1360]);
		expect(resizeTableColumns(absolute, 1, 1, undefined, 1280).grid).toEqual([
			2285, 1280, 3150, 2354,
		]);
		// Columns of another table do not count.
		expect(resizeTableColumns(table, 1, 1, 9360, 1280, undefined, [1, 2]).grid).toEqual(
			headless.grid,
		);
	});

	it('leaves the other columns alone when a width is typed again, and even ones even', () => {
		const row = [2337, 2338, 2337, 2338].map((value) => ({ ...width(value), paragraphs: [] }));
		const grid = row.map((cell) => cell.widthTwips);
		const table: Table = {
			type: 'table',
			id: 'table',
			widthPercent: 1,
			grid,
			rows: [row, structuredClone(row)],
		};
		expect(resizeTableColumns(table, 0, 3, 9360).grid).toEqual(grid);
		expect(resizeTableColumns(table, 0, 3, 9360, undefined, undefined, grid).grid).toEqual(grid);
		let typed = table;
		for (let time = 0; time < 10; time++)
			typed = resizeTableColumns(typed, 1, 1, 9360, 1000 + time, undefined, typed.grid);
		expect(typed.grid).toEqual([2337, 1009, 2337, 2338]);
		expect(typed.rows[1]?.map((cell) => cell.widthTwips)).toEqual(typed.grid);
	});

	it('sizes the columns that a row leaves empty with the others', () => {
		const table: Table = {
			type: 'table',
			id: 'table',
			layout: 'fixed',
			grid: [1000, 2000, 2000, 900].map(twips),
			rows: [[width(2000), width(2000)].map((cell) => ({ ...cell, paragraphs: [] }))],
			rowProperties: [
				{ gridBefore: 1, gridAfter: 1, widthBeforeTwips: twips(1000), widthAfterPercent: 0.1 },
			],
		};
		const resized = resizeTableColumns(table, 1, 1, 9360, 3000);
		expect(resized.rows[0]?.[0]?.widthTwips).toBe(3000);
		expect(resized.rowProperties?.[0]?.widthAfterPercent).toBeUndefined();
		expect(fixedTableGrid(resized)).toEqual(resized.grid);
	});

	it('persists the table style, all look flags, contiguous headers and cell alignment', async () => {
		const model = createDocument();
		const table = repeatTableRows(makeTable(), 0, 1);
		const preset = TABLE_STYLE_PRESETS.find(({ id }) => id === 'GridTable4-Accent1')!;
		table.style = preset.id;
		table.look = {
			firstRow: true,
			lastRow: false,
			firstColumn: false,
			lastColumn: true,
			noHBand: false,
			noVBand: true,
		};
		table.rows[0]![0]!.verticalAlign = 'bottom';
		delete table.rows[0]![0]!.paragraphs[0]!.runs[0]!.bold;
		model.blocks = [table];
		model.tableStyles = installTableStylePreset(undefined, preset);
		model.theme = {
			colors: { accent1: '#AA245B' },
			colorMapping: {},
			fonts: { major: {}, minor: {} },
		};
		const preview = tableCellViews(table, model.tableStyles, model.theme)[0]?.[0];
		expect(preview?.attrs.shadingFill).toBe('#AA245B');
		expect(JSON.parse(String(preview?.attrs.borders)).top.color).toBe('#AA245B');
		const reopened = await loadDocx(await saveDocx(model));
		const loaded = expectTable(reopened.model.blocks[0]);
		expect(loaded.style).toBe(preset.id);
		expect(loaded.look).toEqual(table.look);
		expect(loaded.rowProperties?.map((row) => row.header)).toEqual([true, true, undefined]);
		expect(loaded.rows[0]?.[0]?.verticalAlign).toBe('bottom');
		// Saved, as Word saves it, with the fill cached in the document theme's Accent 1.
		expect(reopened.model.tableStyles?.styles[preset.id]?.conditional.firstRow?.shadingFill).toBe(
			'#AA245B',
		);
		expect(
			reopened.model.tableStyles?.styles[preset.id]?.conditional.firstRow?.shadingThemeFill,
		).toEqual({ token: 'accent1' });
		expect(reopened.model.tableStyles?.styles[preset.id]?.borders?.top?.themeColor).toBe('accent1');
		// Word bands only when the style gives a band size, so the preset writes one.
		expect(reopened.model.tableStyles?.styles[preset.id]).toMatchObject({
			rowBandSize: 1,
			colBandSize: 1,
		});
		expect(reopened.model.tableStyles?.styles[preset.id]?.conditional.firstRow?.run).toMatchObject({
			bold: true,
			color: '#FFFFFF',
			colorTheme: { token: 'background1' },
		});
		const printed = adaptDocumentModel(reopened.model).sections[0]?.blocks[0];
		if (printed?.kind !== 'table') throw new Error('Expected a layout table');
		expect(printed.rows[0]?.cells[0]?.paragraphs[0]?.runs[0]).toMatchObject({
			color: '#FFFFFF',
			bold: true,
		});
		expect(printed.rows[1]?.cells[0]?.paragraphs[0]?.runs[0]?.bold).toBeUndefined();
		expect(repeatTableRows(makeTable(), 1, 1).rowProperties).toBeUndefined();
		expect(repeatTableRows(loaded, 0, 0).rowProperties?.map((row) => row.header)).toEqual([
			false,
			false,
			undefined,
		]);
	});

	it.each([
		['=SUM(ABOVE)', '6'],
		['=SUM(BELOW)', '4'],
		['=PRODUCT(LEFT,RIGHT)', '6'],
		['=AVERAGE(ABOVE, BELOW)', '5'],
		['=COUNT(LEFT;RIGHT)', '2'],
		['=MAX(LEFT,BELOW)', '4'],
		['=MIN(RIGHT,ABOVE)', '3'],
	])('evaluates and round trips positional formula %s', async (instruction, value) => {
		const model = createDocument();
		const table = makeTable();
		expect(evaluateTableFormula(table, 1, 1, instruction)).toBe(value);
		const runs = tableFormulaRuns(table, 1, 1, instruction)!;
		table.rows[1]![1]!.paragraphs[0]!.runs = runs;
		model.blocks = [table];
		const loaded = expectTable((await loadDocx(await saveDocx(model))).model.blocks[0]);
		expect(loaded.rows[1]?.[1]?.paragraphs[0]?.runs).toEqual(
			expect.arrayContaining([
				expect.objectContaining({ fieldCode: ` ${instruction} ` }),
				expect.objectContaining({
					text: value,
					field: expect.objectContaining({ instr: instruction }),
				}),
			]),
		);
	});

	it.each([
		['1,234', '1234'],
		['$1,200.00', '1200'],
		['12%', '0.12'],
		['(5)', '(5)'],
		['($15.25)', '($15.25)'],
		['12,34', '0'],
		['(-5)', '-5'],
		['+ $ 5', '5'],
		['- 5 $', '-5'],
		['5 $ %', '0.05'],
		['5\t\t%', '0.05'],
		['$ $5', '0'],
		['.5e1 \u20ac', '5'],
		['5 %%', '0'],
	])('uses the numeric value of table cell %s', (text, expected) => {
		const table = makeTable();
		table.rows[0]![1]!.paragraphs[0]!.runs = [{ text }];
		expect(evaluateTableFormula(table, 1, 1, '=SUM(ABOVE)')).toBe(expected);
	});

	// Word 16.0.20625, Fields.Add with =SUM(ABOVE), then Field.Update.
	it.each([
		[['(5)', '9'], '9'],
		[['9', '(5)'], '4'],
		[['9', '(5)', '3'], '3'],
		[['(5)', '3', '(2)'], '1'],
		[['(5)', '(2)'], '(7)'],
		[['9', 'label', '3'], '3'],
	])('matches the Word positional range for %j', (values, expected) => {
		const table = makeTable();
		table.rows = [...values, ''].map((text, index) => [
			{
				paragraphs: [{ type: 'paragraph', id: `formula-${index}`, runs: [{ text }] }],
			},
		]);
		expect(evaluateTableFormula(table, values.length, 0, '=SUM(ABOVE)')).toBe(expected);
	});

	it('bounds formulas by total table cells', () => {
		const table = makeTable();
		table.rows = Array.from({ length: 101 }, () =>
			Array.from({ length: 100 }, () => ({ paragraphs: [] })),
		);
		expect(evaluateTableFormula(table, 1, 1, '=SUM(ABOVE)')).toBeUndefined();
	});

	it('sorts whole rows stably and exports converted text with the inline formatting', async () => {
		const table = makeTable();
		table.rowProperties = [{ header: true }, { cantSplit: true }, { heightTwips: twips(400) }];
		expect(evaluateTableFormula(table, 1, 1, '=SUM(ABOVE)')).toBe('0');
		expect(evaluateTableFormula(table, 1, 1, '=IF(1,2,3)')).toBeUndefined();
		const sorted = sortTableRows(table, {
			column: 0,
			order: 'descending',
			type: 'number',
			headerRows: 1,
			locale: 'en',
		});
		expect(sorted.rows).toEqual([table.rows[0], table.rows[2], table.rows[1]]);
		expect(sorted.rowProperties).toEqual([
			table.rowProperties[0],
			table.rowProperties[2],
			table.rowProperties[1],
		]);
		const model = createDocument();
		model.blocks = tableToText(sorted, 'tabs');
		const { model: result } = await loadDocx(await saveDocx(model));
		const first = result.blocks[0];
		expect(first?.type).toBe('paragraph');
		if (first?.type !== 'paragraph') return;
		expect(first.runs.map((run) => run.text).join('')).toBe('12\t6\t50');
		expect(first.runs.find((run) => run.text === '6')?.bold).toBe(true);
	});
});
