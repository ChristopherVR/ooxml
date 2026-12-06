import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { getCell } from '../cells';
import { createEditSession } from '../edit/session';
import { loadXlsx } from '../read/index';
import { styleAt } from '../styles';
import { saveXlsx } from '../write/index';
import { pivotGrid } from './aggregate';

// Workbooks saved by Excel 16 (generate-excel-pivot-date-filters.ps1): an ungrouped Date field on
// the rows or columns, measured, or filtered with Date Filters (PivotFilters.Add2), and filters on
// the items of a date group. Admission requires the computed report to equal Excel's cached
// cells, so loading without a warning proves the result. The dynamic filters were saved on
// 2026-12-06 (the caches' refreshedDate), so a refresh runs with that day as today.
const SAVED_ON = new Date(2026, 11, 6, 9, 27);
const fixture = (name: string) =>
	readFileSync(new URL(`../__fixtures__/excel-pivot-${name}.xlsx`, import.meta.url));

const parts = async (bytes: Uint8Array) => {
	const zip = await JSZip.loadAsync(bytes);
	const xml = await zip.file('xl/pivotTables/pivotTable1.xml')!.async('string');
	const cachePart = Object.keys(zip.files).find((n) => /pivotCacheDefinition\d+\.xml$/.test(n))!;
	const cache = await zip.file(cachePart)!.async('string');
	// The writer's attribute order and defaults differ from Excel's; the filters, the item lists,
	// the visible rows and columns and the date field's items and format must not.
	return {
		ref: /<location ref="([^"]+)"/.exec(xml)?.[1],
		items: (xml.match(/<items .*?<\/items>/g) ?? []).join(''),
		axes: xml
			.slice(xml.indexOf('<rowFields'), xml.indexOf('<dataFields'))
			.replaceAll('<x v="0"/>', '<x/>'),
		filters: xml.match(/<filters .*?<\/filters>/)?.[0]?.replace(/ id="\d+"/, ''),
		formats: (xml.match(/<pivotField [^>]*>/g) ?? []).map((tag) => /numFmtId="\d+"/.exec(tag)?.[0]),
		date: /<cacheField name="Date" numFmtId="\d+"><sharedItems[^>]*?(?:\/>|>(.*?)<\/sharedItems>)/.exec(
			cache,
		)?.[1],
	};
};

const CASES = [
	'date-rows',
	'date-rows-tabular',
	'date-columns',
	'date-values',
	'date-filter-between',
	'date-filter-not-between',
	'date-filter-equal',
	'date-filter-before',
	'date-filter-after-whole-day',
	'date-filter-q1',
	'date-filter-february',
	'date-filter-columns',
	'date-filter-inner',
	'date-filter-this-year',
	'date-filter-last-month',
	'date-filter-year-to-date',
	'group-months-hidden',
	'group-years-hidden',
	'group-months-q1',
	'group-years-between',
];

describe('date fields on the axes, date filters and filters on date group items', () => {
	it.each(CASES)('imports %s, refreshes and saves what Excel saved', async (name) => {
		const bytes = fixture(name);
		const wb = await loadXlsx(bytes);
		expect(wb.warnings).toEqual([]);
		const pivot = wb.sheets[0]!.pivotTables![0]!;
		expect(pivot.dateFields).toContain('Date');
		// Untouched, the parts stay byte for byte.
		const original = await JSZip.loadAsync(bytes);
		const saved = await JSZip.loadAsync(await saveXlsx(wb));
		for (const part of Object.keys(original.files).filter((n) => /^xl\/pivot/.test(n)))
			expect(await saved.file(part)?.async('string'), part).toBe(
				await original.file(part)?.async('string'),
			);
		const before = await parts(bytes);
		const cells = pivotGrid(pivot).values;
		createEditSession(wb, { calcOptions: { now: () => SAVED_ON } }).refreshPivotTable(
			0,
			pivot.name,
		);
		const refreshed = wb.sheets[0]!.pivotTables![0]!;
		expect(pivotGrid(refreshed).values).toEqual(cells);
		const out = await saveXlsx(wb);
		// Excel keeps a date field that is only measured inline in the records; the writer lists
		// its dates as shared items, which Excel reads the same.
		const after = await parts(out);
		if (name === 'date-values') after.date = undefined;
		expect(after).toEqual(before);
		const reloaded = await loadXlsx(out);
		expect(reloaded.warnings).toEqual([]);
		const again = reloaded.sheets[0]!.pivotTables![0]!;
		expect(again.condition).toEqual(refreshed.condition);
		expect(again.moreConditions).toEqual(refreshed.moreConditions);
		expect(again.itemFilters).toEqual(refreshed.itemFilters);
		expect(pivotGrid(again).values).toEqual(cells);
	});

	it('reads each date filter kind with its dates', async () => {
		const read = async (name: string) => {
			const pivot = (await loadXlsx(fixture(name))).sheets[0]!.pivotTables![0]!;
			return [pivot.condition, ...(pivot.moreConditions ?? [])].filter(Boolean);
		};
		expect(await read('date-filter-between')).toEqual([
			{ kind: 'dateBetween', value: 45292, value2: 45412 },
		]);
		expect(await read('date-filter-after-whole-day')).toEqual([
			{ kind: 'dateNewerThanOrEqual', value: 45336, wholeDay: true },
		]);
		expect(await read('date-filter-february')).toEqual([{ kind: 'M2' }]);
		expect(await read('date-filter-last-month')).toEqual([
			{ kind: 'lastMonth', value: 46327, value2: 46357 },
		]);
		expect(await read('date-filter-columns')).toEqual([
			{ kind: 'dateBetween', value: 45292, value2: 45412, field: 'Date' },
		]);
		// A filter on a date group field is filed under the date field itself.
		expect(await read('group-years-between')).toEqual([
			{ kind: 'dateBetween', value: 45261, value2: 45342, field: 'Date' },
		]);
		const hidden = (await loadXlsx(fixture('group-months-hidden'))).sheets[0]!.pivotTables![0]!;
		expect(hidden.itemFilters).toEqual([{ field: 'Months (Date)', hidden: ['Feb'] }]);
	});

	it('gives date item cells the date format of the source column', async () => {
		const wb = await loadXlsx(fixture('date-rows'));
		const session = createEditSession(wb);
		session.refreshPivotTable(0, wb.sheets[0]!.pivotTables![0]!.name);
		const sheet = wb.sheets[0]!;
		const cell = getCell(sheet, 3, 0)!;
		expect(cell.value).toBe(45245);
		expect(styleAt(wb, cell.styleId).numFmt).toBe('m\\/d\\/yyyy');
		expect(styleAt(wb, getCell(sheet, 3, 1)!.styleId).numFmt).toBe('General');
	});

	it('evaluates a dynamic filter for the day of the refresh', async () => {
		const wb = await loadXlsx(fixture('date-filter-last-month'));
		const name = wb.sheets[0]!.pivotTables![0]!.name;
		// A month later, last month is December 2026, which holds none of the dates.
		createEditSession(wb, {
			calcOptions: { now: () => new Date(2027, 0, 15) },
		}).refreshPivotTable(0, name);
		const pivot = wb.sheets[0]!.pivotTables![0]!;
		expect(pivot.condition).toEqual({ kind: 'lastMonth', value: 46357, value2: 46388 });
		expect(pivotGrid(pivot).values.map((line) => line[0])).toEqual(['Row Labels', 'Grand Total']);
	});
});
