import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { getCell } from '../cells';
import { createEditSession } from '../edit/session';
import { ymdToSerial } from '../formula/date-serial';
import type { PivotCondition, PivotDatePeriodKind } from '../model';
import { loadXlsx } from '../read/index';
import { styleAt } from '../styles';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { pivotGrid } from './aggregate';
import { pivotConditionPatch } from './condition';
import { dateConditionMatches, pivotPeriodRange, pivotToday } from './date-condition';

const serial = (y: number, m: number, d: number) => ymdToSerial(y, m, d, false)!;

describe('date filter periods', () => {
	// Sunday 6 December 2026, the day the Excel fixtures were saved.
	const today = serial(2026, 12, 6);
	const range = (kind: PivotDatePeriodKind) => {
		const r = pivotPeriodRange(kind, today, false)!;
		return [r.start, r.end];
	};
	it('cover the days Excel saves as val and maxVal', () => {
		expect(range('today')).toEqual([today, today + 1]);
		expect(range('yesterday')).toEqual([today - 1, today]);
		expect(range('tomorrow')).toEqual([today + 1, today + 2]);
		expect(range('thisWeek')).toEqual([today, today + 7]);
		expect(range('lastWeek')).toEqual([today - 7, today]);
		expect(range('nextWeek')).toEqual([today + 7, today + 14]);
		expect(range('thisMonth')).toEqual([serial(2026, 12, 1), serial(2027, 1, 1)]);
		// Excel's own values in excel-pivot-date-filter-last-month.xlsx and -this-year.xlsx.
		expect(range('lastMonth')).toEqual([46327, 46357]);
		expect(range('nextMonth')).toEqual([serial(2027, 1, 1), serial(2027, 2, 1)]);
		expect(range('thisQuarter')).toEqual([serial(2026, 10, 1), serial(2027, 1, 1)]);
		expect(range('lastQuarter')).toEqual([serial(2026, 7, 1), serial(2026, 10, 1)]);
		expect(range('nextQuarter')).toEqual([serial(2027, 1, 1), serial(2027, 4, 1)]);
		expect(range('thisYear')).toEqual([46023, 46388]);
		expect(range('lastYear')).toEqual([serial(2025, 1, 1), 46023]);
		expect(range('nextYear')).toEqual([46388, serial(2028, 1, 1)]);
		expect(range('yearToDate')).toEqual([46023, 46363]);
		expect(pivotPeriodRange('Q1', today, false)).toBeUndefined();
		// A Wednesday's week starts on the Sunday before.
		expect(pivotPeriodRange('thisWeek', serial(2026, 12, 9), false)).toEqual({
			start: today,
			end: today + 7,
		});
		expect(pivotToday(new Date(2026, 11, 6, 23, 59), false)).toBe(today);
	});

	it('match quarters, months, comparisons and whole days', () => {
		const feb = serial(2024, 2, 14) + 0.5;
		expect(dateConditionMatches({ kind: 'Q1' }, feb, false)).toBe(true);
		expect(dateConditionMatches({ kind: 'M2' }, feb, false)).toBe(true);
		expect(dateConditionMatches({ kind: 'M3' }, feb, false)).toBe(false);
		const day = serial(2024, 2, 14);
		expect(dateConditionMatches({ kind: 'dateEqual', value: day }, feb, false)).toBe(false);
		expect(
			dateConditionMatches({ kind: 'dateEqual', value: day, wholeDay: true }, feb, false),
		).toBe(true);
		expect(dateConditionMatches({ kind: 'dateNewerThan', value: day }, feb, false)).toBe(true);
		expect(
			dateConditionMatches({ kind: 'dateNewerThan', value: day, wholeDay: true }, feb, false),
		).toBe(false);
		expect(
			dateConditionMatches({ kind: 'dateNotBetween', value: day - 1, value2: day + 1 }, feb, false),
		).toBe(false);
		// A relative period not yet evaluated keeps nothing.
		expect(dateConditionMatches({ kind: 'thisYear' }, feb, false)).toBe(false);
	});
});

describe('date fields and date filters in an edit session', () => {
	const DATES: [number, number, number][] = [
		[2023, 11, 15],
		[2023, 12, 20],
		[2024, 1, 5],
		[2024, 2, 14],
		[2024, 4, 9],
	];
	const setup = (now = new Date(2024, 1, 20)) => {
		const wb = createWorkbook({ sheets: ['Data', 'Summary'] });
		const edit = createEditSession(wb, { calcOptions: { now: () => now } });
		edit.setCellInput(0, 0, 0, 'Date');
		edit.setCellInput(0, 0, 1, 'Region');
		edit.setCellInput(0, 0, 2, 'Amount');
		DATES.forEach(([y, m, d], i) => {
			edit.setCellInput(0, i + 1, 0, String(serial(y, m, d)));
			edit.setCellInput(0, i + 1, 1, i % 2 ? 'West' : 'East');
			edit.setCellInput(0, i + 1, 2, String((i + 1) * 10));
		});
		edit.applyStyle(0, [{ start: { row: 1, col: 0 }, end: { row: 5, col: 0 } }], {
			numFmt: 'yyyy-mm-dd',
		});
		return { wb, edit };
	};
	const base = { source: 'Data!A1:C6', rowField: 'Date', valueField: 'Amount' };
	const pivotOf = (wb: ReturnType<typeof setup>['wb']) => wb.sheets[1]!.pivotTables![0]!;
	const labels = (wb: ReturnType<typeof setup>['wb']) =>
		pivotGrid(pivotOf(wb)).values.map((line) => line[0]);
	const roundTrip = async (wb: ReturnType<typeof setup>['wb']) => {
		const out = await saveXlsx(wb);
		const reloaded = await loadXlsx(out);
		expect(reloaded.warnings).toEqual([]);
		const again = reloaded.sheets[1]!.pivotTables![0]!;
		expect(pivotGrid(again).values).toEqual(pivotGrid(pivotOf(wb)).values);
		return { out, again };
	};

	it('types a date column on the rows as a date field with its format', async () => {
		const { wb, edit } = setup();
		edit.createPivotTable(1, { row: 0, col: 0 }, { ...base, layout: 'compact' });
		const pivot = pivotOf(wb);
		expect(pivot.dateFields).toEqual(['Date']);
		expect(pivot.dateFormats).toEqual([{ field: 'Date', numberFormat: 'yyyy-mm-dd' }]);
		const cell = getCell(wb.sheets[1]!, 1, 0)!;
		expect(cell.value).toBe(serial(2023, 11, 15));
		expect(styleAt(wb, cell.styleId).numFmt).toBe('yyyy-mm-dd');
		const { out } = await roundTrip(wb);
		const zip = await JSZip.loadAsync(out);
		const cache = await zip
			.file(Object.keys(zip.files).find((n) => /pivotCacheDefinition\d+\.xml$/.test(n))!)!
			.async('string');
		expect(cache).toMatch(
			/<cacheField name="Date" numFmtId="1\d\d"><sharedItems [^>]*containsDate="1"/,
		);
		expect(cache).toContain('<d v="2023-11-15T00:00:00"/>');
	});

	it('filters dates on the rows, on the columns and under date groups', async () => {
		const { wb, edit } = setup();
		const name = edit.createPivotTable(1, { row: 0, col: 0 }, { ...base, layout: 'compact' });
		const between: PivotCondition = {
			kind: 'dateBetween',
			value: serial(2024, 1, 1),
			value2: serial(2024, 2, 29),
		};
		edit.updatePivotTable(1, name, { condition: between });
		expect(labels(wb)).toEqual([
			'Row Labels',
			serial(2024, 1, 5),
			serial(2024, 2, 14),
			'Grand Total',
		]);
		await roundTrip(wb);
		// On the columns, the filter names its field.
		edit.updatePivotTable(1, name, { condition: null, rowField: 'Region', columnField: 'Date' });
		const pivot = pivotOf(wb);
		edit.updatePivotTable(1, name, pivotConditionPatch(pivot, 'Date', between));
		expect(pivotOf(wb).moreConditions).toEqual([{ ...between, field: 'Date' }]);
		expect(pivotGrid(pivotOf(wb)).values[1]).toEqual([
			'Row Labels',
			serial(2024, 1, 5),
			serial(2024, 2, 14),
			'Grand Total',
		]);
		await roundTrip(wb);
		// Grouped, the filter stays on the date field and filters the group items' dates.
		edit.refreshPivotTable(1, name, {
			columnField: '',
			dateGroups: [{ field: 'Date', by: ['months', 'years'] }],
		});
		expect(pivotOf(wb).moreConditions).toBeUndefined();
		edit.updatePivotTable(1, name, { rowField: 'Years (Date)', secondRowField: 'Months (Date)' });
		edit.updatePivotTable(1, name, pivotConditionPatch(pivotOf(wb), 'Date', { kind: 'Q1' }));
		expect(labels(wb)).toEqual(['Row Labels', '2024', 'Jan', 'Feb', 'Grand Total']);
		await roundTrip(wb);
	});

	it('evaluates relative periods for the session clock and hides date group items', async () => {
		const { wb, edit } = setup(new Date(2024, 1, 20));
		const name = edit.createPivotTable(1, { row: 0, col: 0 }, { ...base, layout: 'compact' });
		edit.updatePivotTable(1, name, { condition: { kind: 'thisMonth' } });
		expect(pivotOf(wb).condition).toEqual({
			kind: 'thisMonth',
			value: serial(2024, 2, 1),
			value2: serial(2024, 3, 1),
		});
		expect(labels(wb)).toEqual(['Row Labels', serial(2024, 2, 14), 'Grand Total']);
		const { again } = await roundTrip(wb);
		expect(again.condition).toEqual(pivotOf(wb).condition);
		edit.refreshPivotTable(1, name, {
			condition: null,
			dateGroups: [{ field: 'Date', by: ['months', 'years'] }],
		});
		edit.updatePivotTable(1, name, {
			itemFilters: [{ field: 'Months (Date)', hidden: ['Dec', 'Feb'] }],
		});
		expect(labels(wb)).toEqual(['Row Labels', '2023', 'Nov', '2024', 'Jan', 'Apr', 'Grand Total']);
		const reloaded = await roundTrip(wb);
		expect(reloaded.again.itemFilters).toEqual([
			{ field: 'Months (Date)', hidden: ['Feb', 'Dec'] },
		]);
		expect(() =>
			edit.updatePivotTable(1, name, {
				itemFilters: [{ field: 'Months (Date)', hidden: ['Smarch'] }],
			}),
		).toThrow('A hidden PivotTable item is not in the source.');
	});

	it('refuses a date filter on a field that is not a date on the axes', () => {
		const { wb, edit } = setup();
		const name = edit.createPivotTable(1, { row: 0, col: 0 }, { ...base, rowField: 'Region' });
		expect(() =>
			edit.updatePivotTable(1, name, {
				condition: { kind: 'dateEqual', value: serial(2024, 1, 5) },
			}),
		).toThrow('Choose a date field on the rows or columns');
		const between = { kind: 'dateBetween', value: 1, value2: 2, field: 'Date' } as const;
		expect(() => edit.updatePivotTable(1, name, { moreConditions: [between] })).toThrow(
			'Choose a date field on the rows or columns',
		);
		// A filter on a date field that leaves the axes goes with it.
		edit.updatePivotTable(1, name, { secondRowField: 'Date', moreConditions: [between] });
		expect(pivotOf(wb).moreConditions).toEqual([between]);
		edit.updatePivotTable(1, name, { secondRowField: '' });
		expect(pivotOf(wb).moreConditions).toBeUndefined();
		edit.updatePivotTable(1, name, { rowField: 'Date' });
		expect(() =>
			edit.updatePivotTable(1, name, { condition: { kind: 'dateBetween', value: 2, value2: 1 } }),
		).toThrow('Enter valid dates for the date filter.');
	});
});
