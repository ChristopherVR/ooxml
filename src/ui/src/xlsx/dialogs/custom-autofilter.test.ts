// @vitest-environment jsdom
import {
	createEditSession,
	createWorkbook,
	dateToSerial,
	loadXlsx,
	parseRange,
	saveXlsx,
	type Workbook,
} from 'ooxml-core/xlsx';
import { afterEach, describe, expect, it } from 'vitest';
import { createTestContext } from '../grid/test-context';
import { openCustomAutoFilter } from './custom-autofilter';

afterEach(() => document.body.replaceChildren());

function dates(date1904: boolean) {
	const workbook = createWorkbook();
	workbook.date1904 = date1904;
	const session = createEditSession(workbook);
	const first = dateToSerial(new Date(Date.UTC(2026, 0, 1)), date1904);
	session.setRangeValues(0, { row: 0, col: 0 }, [
		['When'],
		[first],
		[first],
		['2026-01-01'],
		[first + 0.5],
		[first + 1],
		[first + 2],
	]);
	session.applyStyle(0, [parseRange('A2:A7')!], { numFmt: 'yyyy"-"mm"-"dd' });
	session.applyStyle(0, [parseRange('A3')!], { numFmt: 'dd-mmm-yyyy' });
	session.setAutoFilter(0, parseRange('A1:A7')!);
	return workbook;
}

function open(workbook: Workbook) {
	const ctx = createTestContext(workbook);
	const done = openCustomAutoFilter(ctx, { col: 0, kind: 'date' });
	const dialog = ctx.root.querySelector<HTMLElement>('[data-dialog="custom-autofilter"]')!;
	const [first, second] = dialog.querySelectorAll<HTMLInputElement>('input[type=date]');
	const operators = dialog.querySelectorAll('select');
	const ok = async () => {
		dialog.querySelector<HTMLElement>('.xve-btn-primary')!.click();
		expect(await done).toBe(true);
	};
	return { first: first!, second: second!, operators, ok };
}

const visible = (workbook: Workbook) =>
	[1, 2, 3, 4, 5, 6].filter((r) => !workbook.sheets[0]!.rowInfo.get(r)?.hidden);

describe('date comparisons in Custom AutoFilter', () => {
	it.each([false, true])(
		'selects and restores a day across date formats (date1904 %s)',
		async (date1904) => {
			const workbook = dates(date1904);
			const dialog = open(workbook);
			dialog.first.value = '2026-01-01';
			await dialog.ok();
			expect(visible(workbook)).toEqual([1, 2, 4]);
			const reloaded = await loadXlsx(await saveXlsx(workbook));
			const reopened = open(reloaded);
			expect(reopened.first.value).toBe('2026-01-01');
			reopened.second.value = '2026-01-03';
			await reopened.ok();
			expect(visible(reloaded)).toEqual([1, 2, 4, 6]);
		},
	);

	it('restores a formatted equality beside a numeric comparison', async () => {
		const workbook = dates(true);
		const dialog = open(workbook);
		dialog.first.value = '2026-01-01';
		dialog.operators[1]!.value = 'greaterThan';
		dialog.second.value = '2026-01-02';
		await dialog.ok();
		expect(visible(workbook)).toEqual([1, 3, 4, 6]);
		const reloaded = await loadXlsx(await saveXlsx(workbook));
		const reopened = open(reloaded);
		expect(reopened.first.value).toBe('2026-01-01');
		expect(reopened.operators[1]!.value).toBe('greaterThan');
		expect(reopened.second.value).toBe('2026-01-02');
		await reopened.ok();
		expect(visible(reloaded)).toEqual([1, 3, 4, 6]);
	});

	it('retains an imported date label even when another format comes first', async () => {
		const workbook = dates(false);
		const session = createEditSession(workbook);
		session.setFilterCriteria(0, 0, {
			custom: {
				conditions: [
					{ operator: 'equal', value: '01-Jan-2026' },
					{ operator: 'greaterThan', value: '46024' },
				],
			},
		});
		expect(visible(workbook)).toEqual([2, 6]);
		const reloaded = await loadXlsx(await saveXlsx(workbook));
		const dialog = open(reloaded);
		expect(dialog.first.value).toBe('2026-01-01');
		await dialog.ok();
		expect(visible(reloaded)).toEqual([2, 6]);
	});

	it('does not expand a saved display label to the entire day on OK', async () => {
		const workbook = dates(false);
		createEditSession(workbook).setFilterCriteria(0, 0, {
			custom: { conditions: [{ operator: 'equal', value: '01-Jan-2026' }] },
		});
		const dialog = open(workbook);
		expect(dialog.first.value).toBe('2026-01-01');
		await dialog.ok();
		expect(visible(workbook)).toEqual([2]);
	});
});
