import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadXlsx } from '../read/index';
import { saveXlsx } from '../write/index';
import { createEditSession } from '../edit/session';
import { getCell } from '../cells';
import { styleAt } from '../styles';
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

async function summary() {
	const wb = await loadXlsx(
		readFileSync(new URL('../__fixtures__/excel-pivot-values.xlsx', import.meta.url)),
	);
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
