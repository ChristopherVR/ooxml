import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadXlsx } from '../read/index';
import { saveXlsx } from '../write/index';
import { createEditSession } from '../edit/session';
import { getCell } from '../cells';
import { styleAt } from '../styles';
import type { Workbook } from '../model';
import { pivotGrid } from './aggregate';

it('writes and reads back the number formats of PivotTable value fields', async () => {
	const wb = await loadXlsx(
		readFileSync(new URL('../__fixtures__/excel-pivot-values.xlsx', import.meta.url)),
	);
	const edit = createEditSession(wb);
	const summary = wb.sheets.findIndex((sheet) => sheet.name === 'Summary');
	const pivot = wb.sheets[summary]!.pivotTables![0]!;
	edit.refreshPivotTable(summary, pivot.name, {
		valueNumberFormat: '#,##0',
		additionalValues: [
			{ field: 'Quantity', aggregate: 'count', caption: 'Count of Quantity' },
			{
				field: 'Amount',
				aggregate: 'average',
				caption: 'Average of Amount',
				numberFormat: '"$"#,##0.0',
			},
		],
	});
	const bytes = await saveXlsx(wb);
	const zip = await JSZip.loadAsync(bytes);
	const part = Object.keys(zip.files).find((path) =>
		/^xl\/pivotTables\/pivotTable\d+\.xml$/.test(path),
	)!;
	const table = await zip.file(part)!.async('string');
	const fields = [...table.matchAll(/<dataField\b[^>]*>/g)].map((match) => match[0]);
	expect(fields[0]).toContain('numFmtId="3"');
	expect(fields[1]).not.toContain('numFmtId');
	const custom = /numFmtId="(\d+)"/.exec(fields[2] ?? '')?.[1];
	expect(Number(custom)).toBeGreaterThanOrEqual(164);
	const styles = await zip.file('xl/styles.xml')!.async('string');
	expect(styles).toContain(`<numFmt numFmtId="${custom}" formatCode="&quot;$&quot;#,##0.0"/>`);
	const reopened = (await loadXlsx(bytes)).sheets[summary]!.pivotTables![0]!;
	expect(reopened.valueNumberFormat).toBe('#,##0');
	expect(reopened.additionalValues?.[0]?.numberFormat).toBeUndefined();
	expect(reopened.additionalValues?.[1]?.numberFormat).toBe('"$"#,##0.0');
	edit.refreshPivotTable(summary, pivot.name, { valueNumberFormat: null });
	expect(wb.sheets[summary]!.pivotTables![0]!.valueNumberFormat).toBeUndefined();
});

async function summary(fixture = 'excel-pivot-values.xlsx') {
	const wb = await loadXlsx(readFileSync(new URL(`../__fixtures__/${fixture}`, import.meta.url)));
	const index = wb.sheets.findIndex((sheet) => sheet.name === 'Summary');
	const sheet = wb.sheets[index]!;
	return { wb, index, sheet, pivot: sheet.pivotTables![0]!, edit: createEditSession(wb) };
}

/** The number formats of the value body per row, `-` for a cell without one of its own. */
function bodyFormats(wb: Awaited<ReturnType<typeof summary>>['wb'], index: number) {
	const sheet = wb.sheets[index]!;
	const pivot = sheet.pivotTables![0]!;
	const grid = pivotGrid(pivot);
	const first = grid.rowLabelColumns ?? 1;
	return grid.values.map((line, row) =>
		line.map((_value, col) => {
			const cell = getCell(sheet, pivot.location.start.row + row, pivot.location.start.col + col);
			return col < first || row < grid.firstDataRow ? undefined : styleAt(wb, cell?.styleId).numFmt;
		}),
	);
}

it('lays the value format over every cell of the value body, as Excel does', async () => {
	const { wb, index, pivot, edit } = await summary();
	edit.refreshPivotTable(index, pivot.name, {
		valueNumberFormat: '"$"#,##0.00',
		additionalValues: [
			{ field: 'Quantity', aggregate: 'count', caption: 'Count of Quantity', numberFormat: '0.0' },
		],
	});
	const grid = pivotGrid(wb.sheets[index]!.pivotTables![0]!);
	const first = grid.rowLabelColumns ?? 1;
	const formats = bodyFormats(wb, index);
	for (const [row, line] of formats.entries()) {
		for (const [col, numFmt] of line.entries()) {
			if (row < grid.firstDataRow || col < first) expect(numFmt).toBeUndefined();
			else expect(numFmt).toBe((col - first) % 2 ? '0.0' : '"$"#,##0.00');
		}
	}
	// Subtotals and the grand total are body rows too.
	expect(formats.at(-1)!.at(-1)).toBe('0.0');
	edit.undo();
	expect(bodyFormats(wb, index).flat().filter(Boolean)).not.toContain('0.0');
});

it('returns the value cells to General when the format is removed', async () => {
	const { wb, index, pivot, edit } = await summary();
	edit.refreshPivotTable(index, pivot.name, { valueNumberFormat: '0.00%' });
	expect(bodyFormats(wb, index).flat()).toContain('0.00%');
	edit.refreshPivotTable(index, pivot.name, { valueNumberFormat: null });
	expect(bodyFormats(wb, index).flat().filter(Boolean)).toEqual(
		bodyFormats(wb, index)
			.flat()
			.filter((format) => format === 'General'),
	);
});

it('formats a Values-on-rows report per measure and keeps the format through save', async () => {
	const { wb, index, pivot, edit } = await summary();
	edit.refreshPivotTable(index, pivot.name, {
		valuesAxis: 'rows',
		valueNumberFormat: '#,##0',
		additionalValues: [
			{ field: 'Quantity', aggregate: 'sum', caption: 'Sum of Quantity', numberFormat: '0.0' },
		],
	});
	const grid = pivotGrid(wb.sheets[index]!.pivotTables![0]!);
	const formats = bodyFormats(wb, index);
	const first = grid.rowLabelColumns ?? 1;
	for (const [at, entry] of (grid.rowEntries ?? []).entries()) {
		const expected = entry.measure === undefined ? undefined : entry.measure ? '0.0' : '#,##0';
		if (expected) expect(formats[grid.firstDataRow + at]![first]).toBe(expected);
	}
	const saved = await loadXlsx(await saveXlsx(wb));
	expect(bodyFormats(saved, index)).toEqual(formats);
});

/** The number format of every cell of the report, by position. */
function reportFormats(wb: Workbook, index: number): string[] {
	const sheet = wb.sheets[index]!;
	const { start, end } = sheet.pivotTables![0]!.location;
	const out: string[] = [];
	for (let row = start.row; row <= end.row; row++)
		for (let col = start.col; col <= end.col; col++)
			out.push(`${row}:${col}=${styleAt(wb, getCell(sheet, row, col)?.styleId).numFmt}`);
	return out;
}

// Recorded with scripts/office/xlsx/record-xlsx-pivot-number-formats.ps1 (Excel 16): the styles
// Excel saves for the value cells are what a refresh here lays out too.
it.each(['tabular', 'cross', 'rows-values'])(
	'a refresh gives the cells of the Excel report %s the formats Excel saved',
	async (name) => {
		const wb = await loadXlsx(
			readFileSync(new URL(`../__fixtures__/excel-pivot-numfmt-${name}.xlsx`, import.meta.url)),
		);
		const index = wb.sheets.findIndex((sheet) => sheet.name === 'Summary');
		const saved = reportFormats(wb, index);
		expect(saved.some((entry) => !entry.endsWith('=General'))).toBe(true);
		const pivot = wb.sheets[index]!.pivotTables![0]!;
		createEditSession(wb).refreshPivotTable(index, pivot.name);
		expect(reportFormats(wb, index)).toEqual(saved);
	},
);

// Blank lines between groups are not imported as an editable report, so the model's layout of
// the same report (built from the tabular recording) is compared with the styles Excel saved.
// (With Values on rows the model's blank-line rows sit elsewhere than Excel's, a layout gap this
// test does not cover.)
it.each([['outline-blank', { additionalValues: [], valueNumberFormat: '0.00%' }]])(
	'lays out blank lines like the Excel report %s',
	async (name, patch) => {
		const excel = await loadXlsx(
			readFileSync(new URL(`../__fixtures__/excel-pivot-numfmt-${name}.xlsx`, import.meta.url)),
		);
		const { wb, index, pivot, edit } = await summary('excel-pivot-numfmt-tabular.xlsx');
		edit.refreshPivotTable(index, pivot.name, { ...patch, display: { blankRows: true } });
		const sheet = excel.sheets[excel.sheets.findIndex((entry) => entry.name === 'Summary')]!;
		const { start, end } = wb.sheets[index]!.pivotTables![0]!.location;
		const read = (book: Workbook, from: typeof sheet) => {
			const out: string[] = [];
			for (let row = start.row; row <= end.row; row++)
				for (let col = start.col; col <= end.col; col++)
					out.push(`${row}:${col}=${styleAt(book, getCell(from, row, col)?.styleId).numFmt}`);
			return out;
		};
		expect(read(wb, wb.sheets[index]!)).toEqual(read(excel, sheet));
	},
);

it('takes a format back from the cells that stop being the value body', async () => {
	const { wb, index, pivot, edit } = await summary();
	edit.refreshPivotTable(index, pivot.name, { valueNumberFormat: '"$"#,##0.00' });
	const before = wb.sheets[index]!.pivotTables![0]!.location;
	// A numeric column field puts numbers in the header row, which are not report values.
	edit.refreshPivotTable(index, pivot.name, { columnField: 'Quantity' });
	const after = wb.sheets[index]!.pivotTables![0]!;
	const grid = pivotGrid(after);
	const formats = reportFormats(wb, index);
	const width = after.location.end.col - after.location.start.col + 1;
	for (const [at, entry] of formats.entries()) {
		const row = Math.floor(at / width);
		const col = at % width;
		const body = row >= grid.firstDataRow && col >= (grid.rowLabelColumns ?? 1);
		if (!body) expect(entry.endsWith('=General'), `${row}:${col} ${entry}`).toBe(true);
	}
	// A smaller report leaves the vacated cells General.
	edit.refreshPivotTable(index, pivot.name, { columnField: '' });
	const small = wb.sheets[index]!.pivotTables![0]!.location;
	const sheet = wb.sheets[index]!;
	for (let row = before.start.row; row <= after.location.end.row; row++)
		for (let col = before.start.col; col <= after.location.end.col; col++) {
			const inside =
				row >= small.start.row &&
				row <= small.end.row &&
				col >= small.start.col &&
				col <= small.end.col;
			if (!inside) expect(styleAt(wb, getCell(sheet, row, col)?.styleId).numFmt).toBe('General');
		}
});

it('keeps a number format the user set by hand on another measure', async () => {
	const { wb, index, pivot, edit } = await summary();
	edit.refreshPivotTable(index, pivot.name, {
		valueNumberFormat: '#,##0',
		additionalValues: [{ field: 'Quantity', aggregate: 'sum', caption: 'Sum of Quantity' }],
	});
	const sheet = wb.sheets[index]!;
	const { start, end } = sheet.pivotTables![0]!.location;
	const quantity = start.col + (pivotGrid(sheet.pivotTables![0]!).rowLabelColumns ?? 1) + 1;
	edit.applyStyle(
		index,
		[{ start: { row: start.row + 1, col: quantity }, end: { row: end.row, col: quantity } }],
		{
			numFmt: '0%',
		},
	);
	edit.refreshPivotTable(index, pivot.name);
	expect(styleAt(wb, getCell(sheet, end.row, quantity)?.styleId).numFmt).toBe('0%');
	// Taking the format off the first measure leaves the hand-made one alone, and the user's own
	// style on a first-measure cell survives the removal too (here a fill, kept with General).
	edit.refreshPivotTable(index, pivot.name, { valueNumberFormat: null });
	expect(styleAt(wb, getCell(sheet, end.row, quantity)?.styleId).numFmt).toBe('0%');
	expect(styleAt(wb, getCell(sheet, end.row, quantity - 1)?.styleId).numFmt).toBe('General');
});
