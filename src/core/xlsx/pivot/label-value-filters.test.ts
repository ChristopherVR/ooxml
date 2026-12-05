import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { createEditSession } from '../edit/session';
import { loadXlsx } from '../read/index';
import { saveXlsx } from '../write/index';
import { pivotGrid } from './aggregate';
import { pivotConditionPatch } from './condition';

// Workbooks saved by Excel 16 (generate-excel-pivot-label-value-filters.ps1): Category (seven
// fruits) on rows, Sum of Amount, one PivotFilters.Add2 filter each. Admission already requires
// the computed report to equal Excel's cached cells, so loading without a warning proves the result.
const fixture = (name: string) =>
	readFileSync(new URL(`../__fixtures__/excel-pivot-filter-${name}.xlsx`, import.meta.url));

const table = async (bytes: Uint8Array) => {
	const zip = await JSZip.loadAsync(bytes);
	const xml = await zip.file('xl/pivotTables/pivotTable1.xml')!.async('string');
	// The writer's generic attribute order and defaults differ from Excel's; the filter, the item
	// lists, the visible rows and columns and which fields carry a measure filter must not.
	return {
		ref: /<location ref="([^"]+)"/.exec(xml)?.[1],
		items: (xml.match(/<items .*?<\/items>/g) ?? []).join(''),
		axes: xml
			.slice(xml.indexOf('<rowFields'), xml.indexOf('<dataFields'))
			.replaceAll('<x v="0"/>', '<x/>'),
		measureFilters: (xml.match(/<pivotField [^>]*>/g) ?? []).map((tag) =>
			tag.includes('measureFilter="1"'),
		),
		filters: xml.match(/<filters .*?<\/filters>/)?.[0],
	};
};

const CASES: [string, string[]][] = [
	['caption-not-equal', ['Apple', 'Cherry', 'Date', 'Elderberry', 'Fig', 'Grape']],
	['caption-begins', ['Banana']],
	['caption-not-begins', ['Apple', 'Cherry', 'Date', 'Elderberry', 'Fig', 'Grape']],
	['caption-ends', ['Cherry', 'Elderberry']],
	['caption-not-ends', ['Apple', 'Banana', 'Date', 'Fig', 'Grape']],
	['caption-contains', ['Banana']],
	['caption-not-contains', ['Apple', 'Cherry', 'Date', 'Elderberry', 'Fig', 'Grape']],
	['caption-greater', ['Date', 'Elderberry', 'Fig', 'Grape']],
	['caption-greater-equal', ['Cherry', 'Date', 'Elderberry', 'Fig', 'Grape']],
	['caption-less', ['Apple', 'Banana']],
	['caption-less-equal', ['Apple', 'Banana', 'Cherry']],
	['caption-between', ['Banana', 'Cherry']],
	['caption-not-between', ['Apple', 'Date', 'Elderberry', 'Fig', 'Grape']],
	['caption-wildcard', ['Banana']],
	['value-equal', ['Cherry', 'Elderberry']],
	['value-not-equal', ['Apple', 'Banana', 'Date', 'Fig', 'Grape']],
	['value-greater-equal', ['Banana', 'Cherry', 'Elderberry']],
	['value-less-equal', ['Apple', 'Date', 'Fig', 'Grape']],
	['value-between', ['Banana', 'Cherry', 'Elderberry']],
	['value-not-between', ['Apple', 'Date', 'Fig', 'Grape']],
	['value-second-measure', ['Apple', 'Banana', 'Cherry']],
	['columns-value-greater', ['Banana', 'Cherry', 'Elderberry']],
	['top-count', ['Banana', 'Cherry', 'Elderberry']],
	['top-count-tie', ['Banana', 'Cherry', 'Elderberry']],
	['bottom-count', ['Fig', 'Grape']],
	['top-percent', ['Banana', 'Cherry', 'Elderberry']],
	['bottom-percent', ['Apple', 'Date', 'Fig', 'Grape']],
	['top-sum', ['Banana', 'Cherry', 'Elderberry']],
	['bottom-sum', ['Apple', 'Date', 'Fig', 'Grape']],
	['inner-top-count', ['Apple', 'Banana', 'Cherry', 'Date', 'Elderberry', 'Fig', 'Grape']],
	['inner-value-greater', ['Banana', 'Cherry', 'Elderberry']],
	['inner-caption-equal', ['Apple', 'Banana', 'Cherry', 'Elderberry', 'Grape']],
	['outer-top-inner', ['Banana', 'Cherry', 'Elderberry']],
	['two-fields', ['Apple', 'Cherry', 'Date', 'Elderberry', 'Grape']],
];

const outerItems = (values: unknown[][]) =>
	values
		.map((line) => line[0])
		.filter(
			(v): v is string =>
				typeof v === 'string' &&
				!/Total$|^Category$|^Sum of Amount$/.test(v) &&
				v !== 'Grand Total',
		);

describe('label, value and Top 10 filters saved by Excel', () => {
	it.each(CASES)(
		'imports %s, matches Excel and refreshes to the same parts',
		async (name, kept) => {
			const bytes = fixture(name);
			const wb = await loadXlsx(bytes);
			expect(wb.warnings).toEqual([]);
			const pivot = wb.sheets[0]!.pivotTables![0]!;
			expect(pivot.condition ?? pivot.moreConditions?.[0]).toBeDefined();
			expect(outerItems(pivotGrid(pivot).values)).toEqual(kept);
			// Untouched, the parts stay byte for byte.
			const original = await JSZip.loadAsync(bytes);
			const saved = await JSZip.loadAsync(await saveXlsx(wb));
			expect(await saved.file('xl/pivotTables/pivotTable1.xml')!.async('string')).toBe(
				await original.file('xl/pivotTables/pivotTable1.xml')!.async('string'),
			);
			// Refreshed from the source, the table describes the same filter and the same layout.
			const before = await table(bytes);
			createEditSession(wb).refreshPivotTable(0, pivot.name);
			const out = await saveXlsx(wb);
			expect(await table(out)).toEqual(before);
			const reloaded = await loadXlsx(out);
			expect(reloaded.warnings).toEqual([]);
			const again = reloaded.sheets[0]!.pivotTables![0]!;
			expect(again.condition).toEqual(pivot.condition);
			expect(again.moreConditions).toEqual(pivot.moreConditions);
			expect(pivotGrid(again).values).toEqual(pivotGrid(pivot).values);
		},
	);

	it('reads the bounds, measure and direction of each kind', async () => {
		const read = async (name: string) => {
			const pivot = (await loadXlsx(fixture(name))).sheets[0]!.pivotTables![0]!;
			return [pivot.condition, ...(pivot.moreConditions ?? [])];
		};
		expect(await read('caption-between')).toEqual([
			{ kind: 'captionBetween', value: 'B', value2: 'D' },
		]);
		expect(await read('value-not-between')).toEqual([
			{ kind: 'valueNotBetween', measure: 0, value: 20, value2: 40 },
		]);
		expect(await read('value-second-measure')).toEqual([
			{ kind: 'valueGreaterThan', measure: 1, value: 1 },
		]);
		expect(await read('bottom-percent')).toEqual([
			{ kind: 'percent', measure: 0, value: 30, bottom: true },
		]);
		expect(await read('inner-top-count')).toEqual([
			undefined,
			{ kind: 'count', measure: 0, value: 1, field: 'Region' },
		]);
		expect(await read('two-fields')).toEqual([
			{ kind: 'captionContains', value: 'e' },
			{ kind: 'count', measure: 0, value: 1, field: 'Region' },
		]);
	});

	it('keeps the inner filter within each outer item and totals what stays', async () => {
		const pivot = (await loadXlsx(fixture('inner-top-count'))).sheets[0]!.pivotTables![0]!;
		const values = pivotGrid(pivot).values;
		expect(values.slice(1, 3)).toEqual([
			['Apple', 'East', 10],
			['Apple Total', null, 10],
		]);
		expect(values.at(-1)).toEqual(['Grand Total', null, 115]);
	});

	it('edits filters per field through the patch helper and round trips them', async () => {
		const wb = await loadXlsx(fixture('inner-caption-equal'));
		const session = createEditSession(wb);
		const current = () => wb.sheets[0]!.pivotTables![0]!;
		session.updatePivotTable(
			0,
			current().name,
			pivotConditionPatch(current(), 'Category', {
				kind: 'percent',
				measure: 0,
				value: 40,
			}),
		);
		expect(current().condition).toEqual({ kind: 'percent', measure: 0, value: 40 });
		expect(current().moreConditions).toEqual([
			{ kind: 'captionEqual', value: 'East', field: 'Region' },
		]);
		const reloaded = (await loadXlsx(await saveXlsx(wb))).sheets[0]!.pivotTables![0]!;
		expect(reloaded.condition).toEqual(current().condition);
		expect(reloaded.moreConditions).toEqual(current().moreConditions);
		expect(pivotGrid(reloaded).values).toEqual(pivotGrid(current()).values);
		session.updatePivotTable(0, current().name, pivotConditionPatch(current(), 'Region', null));
		expect(current().moreConditions).toBeUndefined();
		// Removing the inner field takes its filter along.
		session.updatePivotTable(
			0,
			current().name,
			pivotConditionPatch(current(), 'Region', { kind: 'captionContains', value: 'st' }),
		);
		session.updatePivotTable(0, current().name, { secondRowField: '' });
		expect(current().moreConditions).toBeUndefined();
		expect(current().condition?.kind).toBe('percent');
	});

	it('refuses invalid filters with a reason', async () => {
		const wb = await loadXlsx(fixture('top-count'));
		const session = createEditSession(wb);
		const name = wb.sheets[0]!.pivotTables![0]!.name;
		expect(() =>
			session.updatePivotTable(0, name, { condition: { kind: 'count', measure: 0, value: 0 } }),
		).toThrow(/Top 10/);
		expect(() =>
			session.updatePivotTable(0, name, {
				condition: { kind: 'percent', measure: 0, value: 101 },
			}),
		).toThrow(/Top 10/);
		expect(() =>
			session.updatePivotTable(0, name, {
				condition: { kind: 'valueBetween', measure: 0, value: 1 },
			}),
		).toThrow(/finite/);
		expect(() =>
			session.updatePivotTable(0, name, {
				condition: { kind: 'captionEqual', value: 'x', field: 'Amount' },
			}),
		).toThrow(/row field/);
	});
});
