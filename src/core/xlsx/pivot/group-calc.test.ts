import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { createEditSession } from '../edit/session';
import { loadXlsx } from '../read/index';
import { saveXlsx } from '../write/index';
import { pivotGrid } from './aggregate';
import { pivotPageItems } from './page-filter';

// Excel 16 (generate-excel-pivot-connections.ps1): calc-group groups Amount 0 to 39 by 10 on
// rows with Sum of Quantity and a calculated field Double = Quantity*2; calc-dates groups a date
// field by months and years with the same calculated field; group-page puts the Amount group
// in the report filter showing 10-19. The evidence holds Excel's cells.
const fixture = (name: string) =>
	readFileSync(new URL(`../__fixtures__/excel-pivot-${name}.xlsx`, import.meta.url));
const evidence = JSON.parse(
	readFileSync(
		new URL('../__fixtures__/native-pivot-connections-evidence.json', import.meta.url),
		'utf8',
	),
) as Record<string, unknown[][]>;
const CACHE = /pivotCacheDefinition\d+\.xml$/;
const TABLE = /pivotTables\/pivotTable\d+\.xml$/;
const only = (wb: Awaited<ReturnType<typeof loadXlsx>>) => wb.sheets[0]!.pivotTables![0]!;

describe('calculated fields beside groups', () => {
	it('reads a calculated field on a number-grouped report and refreshes it', async () => {
		const wb = await loadXlsx(fixture('calc-group'));
		expect(wb.warnings).toEqual([]);
		const pivot = only(wb);
		expect(pivot.fieldGroups).toEqual([{ field: 'Amount', start: 0, end: 39, by: 10 }]);
		expect(pivot.formulaFields).toEqual([{ name: 'Double', formula: 'Quantity*2' }]);
		expect(pivotGrid(pivot).values).toEqual(evidence['calc-group']);
		const session = createEditSession(wb);
		const data = wb.sheets.findIndex((sheet) => sheet.name === 'Data');
		session.setCellInput(data, 1, 3, '12');
		session.refreshPivotTable(0, pivot.name);
		expect(pivotGrid(only(wb)).values.at(-1)).toEqual(['Grand Total', 31, 62]);
		const out = await saveXlsx(wb);
		const zip = await JSZip.loadAsync(out);
		const cache = await zip.file(CACHE)[0]!.async('string');
		expect(cache).toContain('formula="Quantity*2"');
		expect(cache).toContain('<groupItems count="6">');
		const reloaded = await loadXlsx(out);
		expect(reloaded.warnings).toEqual([]);
		expect(pivotGrid(only(reloaded)).values).toEqual(pivotGrid(only(wb)).values);
	});

	it('computes a calculated field over the grouped field from its underlying values', async () => {
		const wb = await loadXlsx(fixture('calc-group'));
		const session = createEditSession(wb);
		session.updatePivotTable(0, 'GroupCalc', {
			formulaFields: [{ name: 'Double', formula: 'Amount*2' }],
		});
		const pivot = only(wb);
		const amount = pivot.fields.indexOf('Amount');
		// Only the axis shows bucket labels: the formula sums the amounts of the rows in each cell.
		const doubled = (from: number, to: number) =>
			2 *
			pivot.records
				.map((record) => record[amount] as number)
				.filter((value) => value >= from && value <= to)
				.reduce((sum, value) => sum + value, 0);
		expect(
			pivotGrid(pivot)
				.values.slice(1)
				.map((row) => row[2]),
		).toEqual([doubled(0, 9), doubled(10, 19), doubled(20, 29), doubled(30, 39), doubled(0, 39)]);
		const reloaded = await loadXlsx(await saveXlsx(wb));
		expect(reloaded.warnings).toEqual([]);
		expect(only(reloaded).formulaFields).toEqual([{ name: 'Double', formula: 'Amount*2' }]);
		expect(pivotGrid(only(reloaded)).values).toEqual(pivotGrid(pivot).values);
	});

	it('reads a calculated field after date group fields and saves it in place', async () => {
		const wb = await loadXlsx(fixture('calc-dates'));
		expect(wb.warnings).toEqual([]);
		const pivot = only(wb);
		expect(pivot.dateGroups).toMatchObject([{ field: 'Date', by: ['months', 'years'] }]);
		expect(pivot.formulaFields).toEqual([{ name: 'Double', formula: 'Quantity*2' }]);
		expect(pivotGrid(pivot).values).toEqual(evidence['calc-dates']);
		const session = createEditSession(wb);
		session.refreshPivotTable(0, pivot.name);
		const out = await saveXlsx(wb);
		const zip = await JSZip.loadAsync(out);
		const table = await zip.file(TABLE)[0]!.async('string');
		// Date, its Years field (the months reuse the date field), then Double: fld 6.
		expect(table).toMatch(/<dataField name="Sum of Double" fld="(\d+)"/);
		const reloaded = await loadXlsx(out);
		expect(reloaded.warnings).toEqual([]);
		expect(pivotGrid(only(reloaded)).values).toEqual(evidence['calc-dates']);
	});

	it('adds a calculated field to a grouped report', async () => {
		const wb = await loadXlsx(fixture('group-page'));
		const session = createEditSession(wb);
		session.updatePivotTable(0, 'GroupPage', {
			formulaFields: [{ name: 'Triple', formula: 'Quantity*3' }],
			additionalValues: [{ field: 'Triple', caption: 'Sum of Triple' }],
		});
		expect(pivotGrid(only(wb)).values.at(-1)).toEqual(['Grand Total', 7, 21]);
		const reloaded = await loadXlsx(await saveXlsx(wb));
		expect(reloaded.warnings).toEqual([]);
		expect(pivotGrid(only(reloaded)).values.at(-1)).toEqual(['Grand Total', 7, 21]);
	});
});

describe('a number group as the report filter', () => {
	it('reads the group item the report filter shows', async () => {
		const wb = await loadXlsx(fixture('group-page'));
		expect(wb.warnings).toEqual([]);
		const pivot = only(wb);
		expect(pivot.pageFilter).toEqual({ field: 'Amount', item: '10-19' });
		expect(pivotGrid(pivot).values).toEqual(evidence['group-page']);
		expect(pivotPageItems(pivot, 'Amount')).toEqual([
			'<0',
			'0-9',
			'10-19',
			'20-29',
			'30-39',
			'>40',
		]);
	});

	it('shows another group item as Excel does and saves it', async () => {
		const wb = await loadXlsx(fixture('group-page'));
		const session = createEditSession(wb);
		session.updatePivotTable(0, 'GroupPage', { pageFilter: { field: 'Amount', item: '0-9' } });
		expect(pivotGrid(only(wb)).values).toEqual(evidence['group-page:0-9']);
		const out = await saveXlsx(wb);
		const zip = await JSZip.loadAsync(out);
		const table = await zip.file(TABLE)[0]!.async('string');
		expect(table).toContain('<pageField fld="2" hier="-1" item="1"/>');
		const reloaded = await loadXlsx(out);
		expect(reloaded.warnings).toEqual([]);
		expect(only(reloaded).pageFilter).toEqual({ field: 'Amount', item: '0-9' });
		expect(pivotGrid(only(reloaded)).values).toEqual(evidence['group-page:0-9']);
		session.updatePivotTable(0, 'GroupPage', { pageFilter: { field: 'Amount' } });
		expect(pivotGrid(only(wb)).values.at(-1)).toEqual(['Grand Total', 21]);
	});

	it('refuses an item that is not a group item', async () => {
		const wb = await loadXlsx(fixture('group-page'));
		const session = createEditSession(wb);
		expect(() =>
			session.updatePivotTable(0, 'GroupPage', { pageFilter: { field: 'Amount', item: 10 } }),
		).toThrow();
	});
});
