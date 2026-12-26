import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { createEditSession } from '../edit/session';
import type { CellValue, PivotCalculatedItem, Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { saveXlsx } from '../write/index';
import { pivotGrid } from './aggregate';

// Reports Excel 16 (build 20625) made and saved (generate-excel-pivot-options.ps1), with the cells
// it computed. A report whose cells we compute differently loads read-only with a warning.
const read = (name: string) => readFileSync(new URL(`../__fixtures__/${name}`, import.meta.url));
const evidence = JSON.parse(read('native-pivot-options-evidence.json').toString('utf8')) as Record<
	string,
	(string | number | null)[][]
>;
const load = (name: string) => loadXlsx(read(`excel-pivot-${name}.xlsx`));
const summary = (wb: Workbook) => wb.sheets.findIndex((sheet) => sheet.name === 'Summary');
const reports = (wb: Workbook) => wb.sheets[summary(wb)]!.pivotTables!;
const plain = (value: CellValue | undefined) =>
	value === '' || value === undefined
		? null
		: value && typeof value === 'object' && 'error' in value
			? value.error
			: value;

/** The last `rows` rows of a report: what lies above is the report filter. */
const cells = (pivot: ReturnType<typeof reports>[number], rows: number) =>
	pivotGrid(pivot)
		.values.slice(-rows)
		.map((row) => row.map(plain));

function expectCells(actual: unknown[][], expected: unknown[][]): void {
	expect(actual.map((row) => row.length)).toEqual(expected.map((row) => row.length));
	actual.forEach((row, r) =>
		row.forEach((value, c) => {
			const want = expected[r]![c];
			if (typeof want === 'number') expect(value, `${r},${c}`).toBeCloseTo(want, 9);
			else expect(value, `${r},${c}`).toEqual(want);
		}),
	);
}

const NAMES = Object.keys(evidence).filter((name) => !name.endsWith('-second'));

describe('reports with options, made by Excel', () => {
	it.each(NAMES)('computes %s as Excel does, also after a refresh and a save', async (name) => {
		const wb = await load(name);
		expect(wb.warnings).toEqual([]);
		// The first row holds captions Excel lays out for the report, the rest its cells.
		const check = (from: Workbook) => {
			for (const pivot of reports(from)) {
				const key = pivot.name === 'SecondPivot' ? `${name}-second` : name;
				const want = evidence[key]!.slice(1);
				expectCells(cells(pivot, want.length), want);
			}
		};
		check(wb);
		const session = createEditSession(wb);
		for (const pivot of [...reports(wb)]) session.refreshPivotTable(summary(wb), pivot.name);
		check(wb);
		const again = await loadXlsx(await saveXlsx(wb));
		expect(again.warnings).toEqual([]);
		check(again);
	});
});

describe('calculated items Excel can open', () => {
	const grouped = /both calculated items and grouped fields/;
	const both = (overrides: PivotCalculatedItem['overrides']): PivotCalculatedItem => ({
		field: 'Region',
		name: 'Both',
		formula: 'Region[East]+Region[West]',
		...(overrides ? { overrides } : {}),
	});
	const at = (formula: string, items: Record<string, string>) => ({
		when: Object.entries(items).map(([field, item]) => ({ field, item })),
		formula,
	});
	const FRUIT = at('1000', { Category: 'Fruit' });
	const NORTH = at('2000', { Store: 'North' });
	const CELL = at('3000', { Category: 'Fruit', Store: 'North' });

	// What Excel shows for Fruit North and in the grand total after refreshing the same report
	// (`scripts/xlsx-acceptance-pivot-options.ts`).
	it.each([
		['the rows, then the stores', [FRUIT, NORTH], 2000, 7030],
		['the stores, then the rows', [NORTH, FRUIT], 1000, 6030],
		['the single cell first', [CELL, FRUIT, NORTH], 2000, 7030],
		['the single cell last', [FRUIT, NORTH, CELL], 3000, 8030],
	])('lets the last matching formula decide: %s', async (_name, overrides, cell, total) => {
		const wb = await load('items-page');
		const session = createEditSession(wb);
		const name = reports(wb)[0]!.name;
		session.updatePivotTable(summary(wb), name, {
			pageFilter: null,
			rowField: 'Category',
			secondRowField: 'Store',
			columnField: 'Region',
			calculatedItems: [both(overrides)],
		});
		const { values } = pivotGrid(reports(wb)[0]!);
		const column = values.findIndex((row) => row.includes('Both'));
		const index = values[column]!.indexOf('Both');
		const north = values.find((row) => row.includes('North'))!;
		expect(north[index]).toBe(cell);
		expect(values.at(-1)![index]).toBe(total);
	});

	it('does not use a formula for an item of the report filter', async () => {
		const wb = await load('items-page');
		const name = reports(wb)[0]!.name;
		const page = reports(wb)[0]!.pageFilter!;
		const before = pivotGrid(reports(wb)[0]!).values;
		createEditSession(wb).updatePivotTable(summary(wb), name, {
			calculatedItems: reports(wb)[0]!.calculatedItems!.map((item) => ({
				...item,
				overrides: [at('5000', { [page.field]: String(page.item) })],
			})),
		});
		expect(pivotGrid(reports(wb)[0]!).values).toEqual(before);
	});

	it('writes formulas for single cells without the field Excel skips them for', async () => {
		const wb = await load('items-page');
		createEditSession(wb).updatePivotTable(summary(wb), reports(wb)[0]!.name, {
			calculatedItems: [both([FRUIT])],
		});
		const zip = await JSZip.loadAsync(await saveXlsx(wb));
		const cache = await zip.file(/pivotCacheDefinition\d+\.xml$/)[0]!.async('string');
		expect(cache).toContain('<calculatedItem formula="1000">');
		expect(cache).not.toContain('<calculatedItem field=');
	});

	it('refuses groups beside calculated items, in either order', async () => {
		const wb = await load('items-page');
		const session = createEditSession(wb);
		const name = reports(wb)[0]!.name;
		const groups = { fieldGroups: [{ field: 'Score', start: 0, end: 39, by: 10 }] };
		const items = { calculatedItems: reports(wb)[0]!.calculatedItems! };
		expect(() => session.updatePivotTable(summary(wb), name, groups)).toThrow(grouped);
		expect(() =>
			session.updatePivotTable(summary(wb), name, {
				dateGroups: [{ field: 'Day', by: ['months'] }],
			}),
		).toThrow(grouped);
		session.updatePivotTable(summary(wb), name, { calculatedItems: [] });
		session.updatePivotTable(summary(wb), name, groups);
		expect(() => session.updatePivotTable(summary(wb), name, items)).toThrow(grouped);
	});
});
