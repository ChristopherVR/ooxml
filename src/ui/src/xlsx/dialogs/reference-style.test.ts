// @vitest-environment jsdom
import { createWorkbook, getCell, sheetSparklineGroups } from 'ooxml-core/xlsx';
import { auditState, formulaCommands } from 'ooxml-core/xlsx/ui';
import { afterEach, describe, expect, it, vi } from 'vitest';
import {
	clickButton,
	createTestContext,
	dialogEl,
	inputByLabel,
	setValue,
	waitForDialog,
} from '../commands/test-support';
import { registerNavigationDialogs } from './register-navigation';
import { registerRuleDialogs } from './register-rules';
import { registerToolDialogs } from './register-tools';
import { registerSimpleDialogs } from './simple';
import { mountWatchWindow } from './watch-window';

// File > Options > Formulas > R1C1 reference style also changes the formula fields of dialogs.

afterEach(() => (document.body.innerHTML = ''));

function setup(select: string) {
	const ctx = createTestContext(createWorkbook({ sheets: ['Sheet1'] }));
	registerNavigationDialogs(ctx);
	registerRuleDialogs(ctx);
	registerToolDialogs(ctx);
	registerSimpleDialogs(ctx);
	ctx.session()!.setReferenceStyle('R1C1');
	ctx.select(select);
	return ctx;
}

const value = (ctx: ReturnType<typeof setup>, row: number, col: number) =>
	getCell(ctx.workbook()!.sheets[0]!, row, col)?.value;

describe('dialogs in R1C1 reference style', () => {
	it('shows and reads a name in R1C1', async () => {
		const ctx = setup('B2:C3');
		const done = ctx.dialogs.open('define-name');
		const dialog = dialogEl(ctx, 'define-name');
		expect(inputByLabel(dialog, 'Refers to:').value).toBe('=Sheet1!R2C2:R3C3');
		setValue(inputByLabel(dialog, 'Name:'), 'Next');
		// Relative references are measured from the active cell, B2.
		setValue(inputByLabel(dialog, 'Refers to:'), '=Sheet1!R[1]C+R1C1');
		clickButton(dialog, 'OK');
		await done;
		expect(ctx.workbook()!.definedNames).toEqual([{ name: 'Next', formula: 'Sheet1!B3+$A$1' }]);
		void ctx.dialogs.open('name-manager');
		const rows = [...dialogEl(ctx, 'name-manager').querySelectorAll('tbody tr')];
		expect(rows.map((row) => row.children[2]?.textContent)).toEqual(['=Sheet1!R[1]C+R1C1']);
	});

	it('shows a formula rule from its top left cell and reads it back', async () => {
		const ctx = setup('B2:B9');
		ctx.session()!.addConditionalFormat(0, {
			ranges: [{ start: { row: 1, col: 1 }, end: { row: 8, col: 1 } }],
			rules: [{ type: 'expression', formula: 'B2>$A$1', style: {}, priority: 1 }],
		});
		const result = ctx.dialogs.open('cf-rule', { format: 0, rule: 0 });
		const dialog = await waitForDialog(ctx, 'cf-rule');
		const input = inputByLabel(dialog, 'Format values where this formula is true:');
		expect(input.value).toBe('=RC>R1C1');
		setValue(input, '=RC[1]>R1C1');
		clickButton(dialog, 'OK');
		await result;
		expect(ctx.workbook()!.sheets[0]!.conditionalFormats[0]!.rules[0]).toMatchObject({
			formula: 'C2>$A$1',
		});
	});

	it('shows and reads a validation formula from the rule top left cell', async () => {
		const ctx = setup('B2:B5');
		const result = ctx.dialogs.open('data-validation');
		const dialog = await waitForDialog(ctx, 'data-validation');
		setValue(inputByLabel<HTMLSelectElement>(dialog, 'Allow:'), 'custom');
		setValue(inputByLabel(dialog, 'Formula:'), '=RC[1]>0');
		clickButton(dialog, 'OK');
		await result;
		const [dv] = ctx.workbook()!.sheets[0]!.dataValidations;
		expect(dv).toMatchObject({ type: 'custom', formula1: 'C2>0' });
		void ctx.dialogs.open('data-validation');
		expect(inputByLabel(await waitForDialog(ctx, 'data-validation'), 'Formula:').value).toBe(
			'=RC[1]>0',
		);
	});
});

describe('cell value rules in R1C1', () => {
	it('shows and reads a formula operand, leaving numbers and text alone', async () => {
		const ctx = setup('B2:B9');
		ctx.session()!.addConditionalFormat(0, {
			ranges: [{ start: { row: 1, col: 1 }, end: { row: 8, col: 1 } }],
			rules: [
				{ type: 'cellIs', operator: 'between', formulas: ['$A$1', '5'], style: {}, priority: 1 },
			],
		});
		const result = ctx.dialogs.open('cf-rule', { format: 0, rule: 0 });
		const dialog = await waitForDialog(ctx, 'cf-rule');
		expect(inputByLabel(dialog, 'Value').value).toBe('=R1C1');
		expect(inputByLabel(dialog, 'and').value).toBe('5');
		setValue(inputByLabel(dialog, 'Value'), '=RC[-1]');
		clickButton(dialog, 'OK');
		await result;
		expect(ctx.workbook()!.sheets[0]!.conditionalFormats[0]!.rules[0]).toMatchObject({
			formulas: ['A2', '5'],
		});
	});
});

describe('value scale thresholds in R1C1', () => {
	it('shows and reads a formula threshold', async () => {
		const ctx = setup('B2:B9');
		ctx.session()!.addConditionalFormat(0, {
			ranges: [{ start: { row: 1, col: 1 }, end: { row: 8, col: 1 } }],
			rules: [
				{
					type: 'colorScale',
					thresholds: [{ type: 'formula', value: '$A$1' }, { type: 'max' }],
					colors: [{ rgb: 'FFFF0000' }, { rgb: 'FF00FF00' }],
					priority: 1,
				},
			],
		});
		const result = ctx.dialogs.open('cf-rule', { format: 0, rule: 0 });
		const dialog = await waitForDialog(ctx, 'cf-rule');
		const minimum = inputByLabel(dialog, 'Minimum value');
		expect(minimum.value).toBe('R1C1');
		setValue(minimum, '=R2C1');
		clickButton(dialog, 'OK');
		await result;
		expect(ctx.workbook()!.sheets[0]!.conditionalFormats[0]!.rules[0]).toMatchObject({
			thresholds: [{ type: 'formula', value: '$A$2' }, { type: 'max' }],
		});
	});
});

describe('page setup ranges in R1C1', () => {
	it('reads a print area and print titles typed in R1C1 and shows them again', async () => {
		const ctx = setup('E5');
		const result = ctx.dialogs.open('page-setup');
		const dialog = dialogEl(ctx, 'page-setup');
		setValue(inputByLabel(dialog, 'Print area'), 'R1C1:R20C4');
		setValue(inputByLabel(dialog, 'Rows to repeat at top'), 'R1:R2');
		setValue(inputByLabel(dialog, 'Columns to repeat at left'), 'C1');
		clickButton(dialog, 'OK');
		await result;
		expect(ctx.workbook()!.sheets[0]!.pageSetup?.printArea).toEqual({
			start: { row: 0, col: 0 },
			end: { row: 19, col: 3 },
		});
		void ctx.dialogs.open('page-setup');
		const again = dialogEl(ctx, 'page-setup');
		expect(inputByLabel(again, 'Print area').value).toBe('R1C1:R20C4');
		expect(inputByLabel(again, 'Rows to repeat at top').value).toBe('R1:R2');
		expect(inputByLabel(again, 'Columns to repeat at left').value).toBe('C1');
	});
});

describe('range fields in R1C1', () => {
	it('shows the Advanced Filter list range in R1C1 and reads criteria and copy-to', async () => {
		const ctx = setup('A1');
		ctx.session()!.setRangeValues(0, { row: 0, col: 0 }, [
			['Region', 'Sales'],
			['East', 10],
			['West', 30],
		]);
		ctx.session()!.setRangeValues(0, { row: 0, col: 3 }, [['Sales'], ['>20']]);
		const done = ctx.dialogs.open('advanced-filter');
		const dialog = await waitForDialog(ctx, 'advanced-filter');
		expect(inputByLabel(dialog, 'List range:').value).toBe('R1C1:R3C2');
		inputByLabel(dialog, 'Copy to another location').click();
		// Relative references are read from the active cell, A1.
		setValue(inputByLabel(dialog, 'Criteria range:'), 'R1C4:R2C4');
		setValue(inputByLabel(dialog, 'Copy to:'), 'RC[5]');
		clickButton(dialog, 'OK');
		await done;
		expect(value(ctx, 0, 5)).toBe('Region');
		expect(value(ctx, 1, 5)).toBe('West');
		expect(value(ctx, 2, 5)).toBeUndefined();
	});

	it('lists and reads Consolidate references in R1C1', async () => {
		const ctx = setup('A6');
		void ctx.dialogs.open('consolidate');
		const dialog = await waitForDialog(ctx, 'consolidate');
		setValue(inputByLabel(dialog, 'Reference:'), 'R1C1:R3C2');
		clickButton(dialog, 'Add');
		setValue(inputByLabel(dialog, 'Reference:'), 'R[-5]C[3]:R[-3]C[4]');
		clickButton(dialog, 'Add');
		const options = [...dialog.querySelectorAll('[role="option"]')].map((o) => o.textContent);
		expect(options).toEqual(['Sheet1!R1C1:R3C2', 'Sheet1!R1C4:R3C5']);
	});

	it('shows and reads the Create Table range in R1C1', async () => {
		const ctx = setup('A1');
		ctx.session()!.setRangeValues(0, { row: 0, col: 0 }, [
			['Item', 'Qty'],
			['a', 1],
		]);
		const done = ctx.dialogs.open('create-table');
		const dialog = dialogEl(ctx, 'create-table');
		const input = inputByLabel(dialog, 'Where is the data for your table?');
		expect(input.value).toBe('=R1C1:R2C2');
		setValue(input, '=R1C1:R[2]C[1]');
		clickButton(dialog, 'OK');
		await done;
		expect(ctx.workbook()!.sheets[0]!.tables[0]).toMatchObject({
			range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
		});
	});
});

describe('more range fields in R1C1', () => {
	it('shows and reads conditional formatting Applies To', async () => {
		const ctx = setup('A1');
		ctx.session()!.addConditionalFormat(0, {
			ranges: [{ start: { row: 0, col: 2 }, end: { row: 3, col: 2 } }],
			rules: [{ type: 'expression', formula: 'C1>0', style: {}, priority: 1 }],
		});
		const done = ctx.dialogs.open('cf-manager');
		const dialog = await waitForDialog(ctx, 'cf-manager');
		setValue(inputByLabel<HTMLSelectElement>(dialog, 'Show formatting rules for:'), 'sheet');
		const input = dialogEl(ctx, 'cf-manager').querySelector<HTMLInputElement>('input.xve-input')!;
		expect(input.value).toBe('R1C3:R4C3');
		setValue(input, 'R1C3:R4C3 R5C5');
		clickButton(dialogEl(ctx, 'cf-manager'), 'OK');
		await done;
		expect(ctx.workbook()!.sheets[0]!.conditionalFormats[0]!.ranges).toEqual([
			{ start: { row: 0, col: 2 }, end: { row: 3, col: 2 } },
			{ start: { row: 4, col: 4 }, end: { row: 4, col: 4 } },
		]);
	});

	it('shows and reads the Resize Table range', async () => {
		const ctx = setup('A1');
		const s = ctx.session()!;
		s.setRangeValues(0, { row: 0, col: 0 }, [
			['Item', 'Qty'],
			['a', 1],
		]);
		s.createTable(0, { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }, true);
		const done = ctx.dialogs.open('table-resize');
		const input = inputByLabel(
			dialogEl(ctx, 'table-resize'),
			'Select the new data range for your table:',
		);
		expect(input.value).toBe('R1C1:R2C2');
		setValue(input, 'R1C1:R[3]C[1]');
		clickButton(dialogEl(ctx, 'table-resize'), 'OK');
		await done;
		expect(ctx.workbook()!.sheets[0]!.tables[0]!.range).toEqual({
			start: { row: 0, col: 0 },
			end: { row: 3, col: 1 },
		});
	});

	it('reads sparkline data and location ranges in R1C1', async () => {
		const ctx = setup('F1');
		const done = ctx.dialogs.open('create-sparklines');
		const box = await waitForDialog(ctx, 'create-sparklines');
		expect(inputByLabel(box, 'Location Range:').value).toBe('R1C6');
		setValue(inputByLabel(box, 'Data Range:'), 'RC[-5]:RC[-3]');
		clickButton(box, 'OK');
		expect(await done).toBe(true);
		const [group] = sheetSparklineGroups(ctx.workbook()!.sheets[0]!);
		expect(group!.sparklines[0]).toMatchObject({
			host: { start: { row: 0, col: 5 }, end: { row: 0, col: 5 } },
		});
		expect(group!.sparklines[0]!.formula).toMatch(/A1:C1$/);
	});

	it('shows and reads scenario changing cells', async () => {
		const ctx = setup('A1');
		const s = ctx.session()!;
		void ctx.dialogs.open('scenario-manager');
		clickButton(await waitForDialog(ctx, 'scenario-manager'), 'Add...');
		const edit = await vi.waitFor(() => dialogEl(ctx, 'scenario-edit'));
		expect(inputByLabel(edit, 'Changing cells:').value).toBe('R1C1');
		setValue(inputByLabel(edit, 'Scenario name:'), 'Two');
		setValue(inputByLabel(edit, 'Changing cells:'), 'R1C1:R2C1');
		clickButton(edit, 'OK');
		const values = await vi.waitFor(() => dialogEl(ctx, 'scenario-values'));
		clickButton(values, 'OK');
		await vi.waitFor(() => expect(s.workbook.sheets[0]!.scenarios?.list).toHaveLength(1));
		expect(s.workbook.sheets[0]!.scenarios!.list[0]!.cells.map((c) => c.ref)).toEqual(['A1', 'A2']);
	});

	it('shows and reads the Add Watch reference', async () => {
		const ctx = setup('B2');
		ctx.commands.registerAll(formulaCommands());
		mountWatchWindow(ctx);
		await ctx.commands.run('formulas.watch-window');
		const panel = ctx.root.querySelector<HTMLElement>('[data-part="watch-window"]')!;
		clickButton(panel, 'Add Watch...');
		const dialog = dialogEl(ctx, 'add-watch');
		const input = inputByLabel(
			dialog,
			'Choose the cells that you would like to watch the value of:',
		);
		expect(input.value).toBe('Sheet1!R2C2');
		setValue(input, 'Sheet1!R[1]C');
		clickButton(dialog, 'Add');
		expect(auditState(ctx).watches).toMatchObject([{ sheet: 0, row: 2, col: 1 }]);
	});

	it('shows and reads the PivotTable source and destination', async () => {
		const ctx = setup('A1:B3');
		const s = ctx.session()!;
		s.setRangeValues(0, { row: 0, col: 0 }, [
			['Item', 'Qty'],
			['a', 1],
			['b', 2],
		]);
		const done = ctx.dialogs.open('create-pivot-table');
		const dialog = await waitForDialog(ctx, 'create-pivot-table');
		expect(inputByLabel(dialog, 'Source Range:').value).toBe('R1C1:R3C2');
		expect(inputByLabel(dialog, 'Destination Cell:').value).toBe('R1C4');
		setValue(inputByLabel(dialog, 'Destination Cell:'), 'R[5]C[5]');
		setValue(inputByLabel<HTMLSelectElement>(dialog, 'Value Field:'), 'Qty');
		clickButton(dialog, 'OK');
		await done;
		const pivot = ctx.workbook()!.sheets[0]!.pivotTables![0]!;
		expect(pivot.source).toBe('Sheet1!A1:B3');
		expect(pivot.location.start).toEqual({ row: 5, col: 5 });
	});

	it('shows and reads Goal Seek cells', async () => {
		const ctx = setup('A2');
		const s = ctx.session()!;
		s.setCellValue(0, 0, 0, 2);
		s.setCellInput(0, 1, 0, '=A1*3+4');
		const done = ctx.dialogs.open('goal-seek');
		const dialog = await waitForDialog(ctx, 'goal-seek');
		expect(inputByLabel(dialog, 'Set cell:').value).toBe('R2C1');
		setValue(inputByLabel(dialog, 'To value:'), '25');
		setValue(inputByLabel(dialog, 'By changing cell:'), 'R[-1]C');
		clickButton(dialog, 'OK');
		const status = await vi.waitFor(() => dialogEl(ctx, 'goal-seek-status'));
		clickButton(status, 'OK');
		expect(await done).toBe(true);
		expect(value(ctx, 0, 0) as number).toBeCloseTo(7, 3);
	});

	it('reads Data Table input cells', async () => {
		const ctx = setup('B1:C3');
		const s = ctx.session()!;
		s.setCellValue(0, 0, 0, 3);
		s.setCellInput(0, 0, 2, '=A1*10');
		[1, 2].forEach((n, i) => s.setCellValue(0, 1 + i, 1, n));
		const done = ctx.dialogs.open('data-table');
		const dialog = await waitForDialog(ctx, 'data-table');
		setValue(inputByLabel(dialog, 'Column input cell:'), 'R1C1');
		clickButton(dialog, 'OK');
		expect(await done).toBe(true);
		expect(value(ctx, 1, 2)).toBe(10);
		expect(value(ctx, 2, 2)).toBe(20);
	});

	it('shows and reads the Text to Columns destination', async () => {
		const ctx = setup('A1:A2');
		ctx.session()!.setRangeValues(0, { row: 0, col: 0 }, [['x,1'], ['y,2']]);
		const done = ctx.dialogs.open('text-to-columns');
		const dialog = await waitForDialog(ctx, 'text-to-columns');
		expect(inputByLabel(dialog, 'Destination:').value).toBe('R1C1');
		inputByLabel(dialog, 'Comma').click();
		setValue(inputByLabel(dialog, 'Destination:'), 'RC[3]');
		clickButton(dialog, 'OK');
		await done;
		expect([value(ctx, 0, 3), value(ctx, 0, 4), value(ctx, 1, 3)]).toEqual(['x', 1, 'y']);
	});

	it('shows and reads the Forecast Sheet ranges', async () => {
		const ctx = setup('A1:B9');
		const s = ctx.session()!;
		s.setCellValue(0, 0, 0, 'Day');
		s.setCellValue(0, 0, 1, 'Sales');
		for (let i = 1; i <= 8; i++) {
			s.setCellValue(0, i, 0, i);
			s.setCellValue(0, i, 1, 10 + 4 * i);
		}
		const done = ctx.dialogs.open('forecast-sheet');
		const dialog = await waitForDialog(ctx, 'forecast-sheet');
		expect(inputByLabel(dialog, 'Timeline range:').value).toBe('R1C1:R9C1');
		expect(inputByLabel(dialog, 'Values range:').value).toBe('R1C2:R9C2');
		setValue(inputByLabel(dialog, 'Values range:'), 'R1C[1]:R9C[1]');
		clickButton(dialog, 'OK');
		expect(await done).toBe(1);
		expect(ctx.workbook()!.sheets).toHaveLength(2);
	});
});
