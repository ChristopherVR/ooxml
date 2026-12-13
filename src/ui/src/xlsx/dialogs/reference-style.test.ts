// @vitest-environment jsdom
import { createWorkbook } from 'ooxml-core/xlsx';
import { afterEach, describe, expect, it } from 'vitest';
import {
	clickButton,
	createTestContext,
	dialogEl,
	inputByLabel,
	setValue,
} from '../commands/test-support';
import { registerNavigationDialogs } from './register-navigation';
import { registerRuleDialogs } from './register-rules';
import { registerToolDialogs } from './register-tools';

// File > Options > Formulas > R1C1 reference style also changes the formula fields of dialogs.

afterEach(() => (document.body.innerHTML = ''));

function setup(select: string) {
	const ctx = createTestContext(createWorkbook({ sheets: ['Sheet1'] }));
	registerNavigationDialogs(ctx);
	registerRuleDialogs(ctx);
	registerToolDialogs(ctx);
	ctx.session()!.setReferenceStyle('R1C1');
	ctx.select(select);
	return ctx;
}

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
		const dialog = dialogEl(ctx, 'cf-rule');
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
		const dialog = dialogEl(ctx, 'data-validation');
		setValue(inputByLabel<HTMLSelectElement>(dialog, 'Allow:'), 'custom');
		setValue(inputByLabel(dialog, 'Formula:'), '=RC[1]>0');
		clickButton(dialog, 'OK');
		await result;
		const [dv] = ctx.workbook()!.sheets[0]!.dataValidations;
		expect(dv).toMatchObject({ type: 'custom', formula1: 'C2>0' });
		void ctx.dialogs.open('data-validation');
		expect(inputByLabel(dialogEl(ctx, 'data-validation'), 'Formula:').value).toBe('=RC[1]>0');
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
		const dialog = dialogEl(ctx, 'cf-rule');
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
		const dialog = dialogEl(ctx, 'cf-rule');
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
