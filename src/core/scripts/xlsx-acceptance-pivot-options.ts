// Acceptance workbooks for what a PivotTable can hold besides its layout: the reports of
// `generate-excel-pivot-options.ps1` refreshed and saved by us, calculated items made in an edit
// session (crossed, beside filters and calculated fields) and formulas for single cells,
// also overlapping ones. Excel refreshes them; its cells before and after are in seen.json.
// Used by `xlsx-acceptance-build.ts`.
import { readFileSync, readdirSync } from 'node:fs';
import { join } from 'node:path';
import { createEditSession } from '../xlsx/edit/index';
import type { PivotCalculatedItem, Workbook } from '../xlsx/model';
import { loadXlsx } from '../xlsx/read/index';
import { createWorkbook } from '../xlsx/workbook';

type Build = [string, () => Promise<Workbook> | Workbook];
type Override = NonNullable<PivotCalculatedItem['overrides']>[number];

const ROWS = [
	['Category', 'Region', 'Store', 'Amount', 'Quantity', 'Score'],
	['Fruit', 'East', 'North', 10, 2, 5],
	['Fruit', 'West', 'South', 20, 3, 15],
	['Veg', 'East', 'North', 5, 4, 25],
	['Veg', 'West', 'North', 15, 5, 35],
	['Fruit', 'East', 'South', 7, 6, 12],
	['Nuts', 'West', 'South', 30, 1, 8],
];

type Patch = Parameters<ReturnType<typeof createEditSession>['updatePivotTable']>[2];

/** Sum of Amount by Category and Region, changed by each patch in turn. */
function report(...patches: Patch[]): Workbook {
	const wb = createWorkbook({ sheets: ['Data', 'Summary'] });
	const s = createEditSession(wb, { autoRowHeight: false });
	s.setRangeValues(0, { row: 0, col: 0 }, ROWS);
	const name = s.createPivotTable(
		1,
		{ row: 0, col: 0 },
		{
			source: 'Data!A1:F7',
			rowField: 'Category',
			columnField: 'Region',
			valueField: 'Amount',
			layout: 'tabular',
		},
	);
	for (const patch of patches) s.updatePivotTable(1, name, patch);
	return wb;
}

const both = (overrides?: Override[]): PivotCalculatedItem => ({
	field: 'Region',
	name: 'Both',
	formula: 'East+West',
	...(overrides ? { overrides } : {}),
});
const mix: PivotCalculatedItem = { field: 'Category', name: 'Mix', formula: 'Fruit*Veg' };
const share: PivotCalculatedItem = { field: 'Region', name: 'Share', formula: 'East/West' };
const where = (formula: string, items: Record<string, string>): Override => ({
	when: Object.entries(items).map(([field, item]) => ({ field, item })),
	formula,
});
const FRUIT = where('1000', { Category: 'Fruit' });
const NORTH = where('2000', { Store: 'North' });
const CELL = where('3000', { Category: 'Fruit', Store: 'North' });
const stores: Patch = { secondRowField: 'Store' };
const items = (...calculatedItems: PivotCalculatedItem[]): Patch => ({ calculatedItems });

const OWN: Record<string, Patch[]> = {
	crossed: [items(both(), mix, share)],
	'crossed-last': [items(share, both(), mix)],
	stores: [stores, items(both(), mix)],
	page: [items(both()), { pageFilter: { field: 'Store', item: 'North' } }],
	fields: [
		{ formulaFields: [{ name: 'Ratio', formula: 'Amount/Quantity' }] },
		{ additionalValues: [{ field: 'Ratio' }] },
		items(both(), mix),
	],
	'cell-one': [items(both([FRUIT]))],
	'cell-rows-columns': [stores, items(both([FRUIT, NORTH]))],
	'cell-columns-rows': [stores, items(both([NORTH, FRUIT]))],
	'cell-narrow-first': [stores, items(both([CELL, FRUIT, NORTH]))],
	'cell-narrow-last': [stores, items(both([FRUIT, NORTH, CELL]))],
	'cell-references': [stores, items(both([where('East*3', { Category: 'Fruit' })]))],
	'cell-page': [
		items(both([where('5000', { Store: 'North' })])),
		{ pageFilter: { field: 'Store', item: 'North' } },
	],
	'group-field': [
		{
			rowField: 'Score',
			columnField: '',
			fieldGroups: [{ field: 'Score', start: 0, end: 39, by: 10 }],
		},
		{ formulaFields: [{ name: 'Double', formula: 'Score*2+Quantity' }] },
		{ additionalValues: [{ field: 'Double' }] },
	],
};

const FIXTURE =
	/^excel-pivot-(items|page-date|texts|formats|conditions|timeline-(date|two)|calc-over)/;

/** A report Excel saved, with one source value changed, refreshed by us. */
async function refreshed(path: string): Promise<Workbook> {
	const wb = await loadXlsx(readFileSync(path));
	const s = createEditSession(wb);
	const at = (name: string) => wb.sheets.findIndex((sheet) => sheet.name === name);
	s.setCellInput(at('Data'), 1, 3, '11');
	const summary = at('Summary');
	for (const { name } of [...(wb.sheets[summary]!.pivotTables ?? [])])
		s.refreshPivotTable(summary, name);
	return wb;
}

export const pivotOptionBuilds = (fixtures: string): Build[] => [
	...Object.entries(OWN).map(([name, patches]): Build => [
		`pivot-own-${name}.xlsx`,
		() => report(...patches),
	]),
	...readdirSync(fixtures)
		.filter((file) => FIXTURE.test(file))
		.map((file): Build => [
			file.replace('excel-pivot-', 'pivot-option-'),
			() => refreshed(join(fixtures, file)),
		]),
];
