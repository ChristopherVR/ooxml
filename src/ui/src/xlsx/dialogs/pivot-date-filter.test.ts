import { afterEach, describe, expect, it } from 'vitest';
import { createWorkbook, pivotGrid, type PivotTable } from 'ooxml-core/xlsx';
import {
	clickButton,
	createTestContext,
	waitForDialog,
	inputByLabel,
	setValue,
} from '../commands/test-support';
import { registerToolDialogs } from './register-tools';

afterEach(() => {
	document.body.innerHTML = '';
});

// 45292 is 2024-01-01 in the 1900 date system.
const setup = (extra: object = {}) => {
	const wb = createWorkbook();
	const ctx = createTestContext(wb);
	const edit = ctx.session()!;
	[
		['Date', 'Region', 'Amount'],
		[45292, 'East', 10],
		[45330, 'West', 20],
		[45413, 'East', 5],
		[45657, 'West', 15],
	].forEach((line, r) => line.forEach((v, c) => edit.setCellInput(0, r, c, String(v))));
	edit.applyStyle(0, [{ start: { row: 1, col: 0 }, end: { row: 4, col: 0 } }], {
		numFmt: 'yyyy-mm-dd',
	});
	edit.createPivotTable(
		0,
		{ row: 0, col: 6 },
		{ source: 'A1:C5', rowField: 'Date', valueField: 'Amount', layout: 'compact', ...extra },
	);
	ctx.select('G1');
	registerToolDialogs(ctx);
	const pivot = (): PivotTable => wb.sheets[0]!.pivotTables![0]!;
	return { ctx, edit, pivot };
};
const rows = (pivot: PivotTable) => pivotGrid(pivot).values.map((line) => line[0]);

describe('Date Filters in the Filter PivotTable Field dialog', () => {
	it('lists dates in their format and sets a Between filter on whole days', async () => {
		const { ctx, pivot } = setup();
		const done = ctx.dialogs.open('pivot-field-filter');
		const dialog = await waitForDialog(ctx, 'pivot-field-filter');
		expect([...dialog.querySelectorAll('.xve-check')].map((label) => label.textContent)).toEqual([
			'Whole Days',
			'2024-01-01',
			'2024-02-08',
			'2024-05-01',
			'2024-12-31',
		]);
		const kind = inputByLabel<HTMLSelectElement>(dialog, 'Date Filters');
		expect([...kind.options].map((option) => option.value)).toContain('yearToDate');
		setValue(kind, 'dateBetween');
		expect(inputByLabel(dialog, 'And:').closest('label')?.hidden).toBe(false);
		setValue(inputByLabel(dialog, 'Value:'), '2024-02-01');
		setValue(inputByLabel(dialog, 'And:'), '2024-06-30');
		clickButton(dialog, 'OK');
		await done;
		expect(pivot().condition).toEqual({
			kind: 'dateBetween',
			value: 45323,
			value2: 45473,
			wholeDay: true,
		});
		expect(rows(pivot())).toEqual(['Row Labels', 45330, 45413, 'Grand Total']);
		// Opened again, the dialog shows the filter; (None) clears it.
		const again = ctx.dialogs.open('pivot-field-filter');
		const second = await waitForDialog(ctx, 'pivot-field-filter');
		expect(inputByLabel<HTMLSelectElement>(second, 'Date Filters').value).toBe('dateBetween');
		expect(inputByLabel(second, 'Value:').value).toBe('2024-02-01');
		setValue(inputByLabel<HTMLSelectElement>(second, 'Date Filters'), '');
		clickButton(second, 'OK');
		await again;
		expect(pivot().condition).toBeUndefined();
	});

	it('applies a period and refuses a date it cannot read', async () => {
		const { ctx, pivot } = setup();
		const done = ctx.dialogs.open('pivot-field-filter');
		const dialog = await waitForDialog(ctx, 'pivot-field-filter');
		setValue(inputByLabel<HTMLSelectElement>(dialog, 'Date Filters'), 'dateEqual');
		setValue(inputByLabel(dialog, 'Value:'), 'not a date');
		clickButton(dialog, 'OK');
		expect(ctx.toasts.at(-1)?.message).toBe('Enter valid dates for the date filter.');
		setValue(inputByLabel<HTMLSelectElement>(dialog, 'Date Filters'), 'Q2');
		expect(inputByLabel(dialog, 'Value:').closest('label')?.hidden).toBe(true);
		clickButton(dialog, 'OK');
		await done;
		expect(pivot().condition).toEqual({ kind: 'Q2' });
		expect(rows(pivot())).toEqual(['Row Labels', 45413, 'Grand Total']);
	});

	it('offers Date Filters on date group fields and hides group items', async () => {
		const { ctx, edit, pivot } = setup({
			dateGroups: [{ field: 'Date', by: ['months', 'years'] }],
		});
		const done = ctx.dialogs.open('pivot-field-filter');
		const dialog = await waitForDialog(ctx, 'pivot-field-filter');
		const field = inputByLabel<HTMLSelectElement>(dialog, 'Field:');
		expect([...field.options].map((option) => option.value)).toEqual([
			'Years (Date)',
			'Months (Date)',
		]);
		setValue(field, 'Months (Date)');
		const item = [...dialog.querySelectorAll('label')].find((label) => label.textContent === 'Feb');
		item!.querySelector('input')!.click();
		setValue(inputByLabel<HTMLSelectElement>(dialog, 'Date Filters'), 'Q1');
		clickButton(dialog, 'OK');
		await done;
		expect(pivot().itemFilters).toEqual([{ field: 'Months (Date)', hidden: ['Feb'] }]);
		expect(pivot().moreConditions).toEqual([{ kind: 'Q1', field: 'Date' }]);
		expect(rows(pivot())).toEqual(['Row Labels', '2024', 'Jan', 'Grand Total']);
		edit.undo();
		expect(pivot().itemFilters).toBeUndefined();
	});

	it('keeps the dialog for fields without dates as it was', async () => {
		const { ctx } = setup({ rowField: 'Region' });
		const done = ctx.dialogs.open('pivot-field-filter');
		const dialog = await waitForDialog(ctx, 'pivot-field-filter');
		expect(inputByLabel<HTMLSelectElement>(dialog, 'Date Filters').closest('label')?.hidden).toBe(
			true,
		);
		clickButton(dialog, 'Cancel');
		await done;
	});
});
