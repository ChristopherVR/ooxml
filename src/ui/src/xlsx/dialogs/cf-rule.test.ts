// @vitest-environment jsdom
import { createWorkbook } from 'ooxml-core/xlsx';
import { afterEach, describe, expect, it } from 'vitest';
import {
	clickButton,
	createTestContext,
	inputByLabel,
	pressKey,
	setValue,
	tick,
	waitForDialog,
} from '../commands/test-support';
import { registerRuleDialogs } from './register-rules';

afterEach(() => (document.body.innerHTML = ''));

function setup() {
	const ctx = createTestContext(createWorkbook());
	registerRuleDialogs(ctx);
	ctx.dialogs.register('format-cells', async () => ({
		fill: { type: 'pattern', pattern: 'solid', bgColor: { rgb: 'FFFFFF00' } },
	}));
	ctx.select('B2:B9');
	return ctx;
}
const formats = (ctx: ReturnType<typeof setup>) => ctx.workbook()!.sheets[0]!.conditionalFormats;
const chooseType = (dialog: HTMLElement, value: string) =>
	dialog.querySelector<HTMLElement>(`[role="option"][data-value="${value}"]`)!.click();

describe('new formatting rule dialog', () => {
	it('defaults to a 2-color scale', async () => {
		const ctx = setup();
		const result = ctx.dialogs.open('cf-rule');
		clickButton(await waitForDialog(ctx, 'cf-rule'), 'OK');
		await result;
		expect(formats(ctx)[0]!.rules[0]).toMatchObject({
			type: 'colorScale',
			thresholds: [{ type: 'min' }, { type: 'max' }],
		});
	});

	it('builds a 3-color scale with a percentile midpoint', async () => {
		const ctx = setup();
		const result = ctx.dialogs.open('cf-rule');
		const dialog = await waitForDialog(ctx, 'cf-rule');
		setValue(inputByLabel<HTMLSelectElement>(dialog, 'Format Style'), '3color');
		clickButton(dialog, 'OK');
		await result;
		const rule = formats(ctx)[0]!.rules[0]!;
		expect(rule).toMatchObject({
			type: 'colorScale',
			thresholds: [{ type: 'min' }, { type: 'percentile', value: '50' }, { type: 'max' }],
		});
		expect(rule.type === 'colorScale' && rule.colors).toHaveLength(3);
	});

	it('chooses icons of other sets, and keeps what it does not show', async () => {
		const ctx = setup();
		ctx.session()!.addConditionalFormat(0, {
			ranges: [{ start: { row: 0, col: 0 }, end: { row: 5, col: 0 } }],
			rules: [
				{
					type: 'iconSet',
					iconSet: '3Arrows',
					thresholds: [
						{ type: 'percent', value: '0' },
						{ type: 'num', value: '3', gte: false },
						{ type: 'num', value: '6' },
					],
					icons: [{ set: '3Flags', index: 0 }, null, { set: '3Arrows', index: 2 }],
					formula: '$B1>0',
					priority: 1,
				},
			],
		});
		const result = ctx.dialogs.open('cf-rule', { format: 0, rule: 0 });
		const dialog = await waitForDialog(ctx, 'cf-rule');
		expect(inputByLabel<HTMLSelectElement>(dialog, 'Icon 1').value).toBe('3Flags:0');
		expect(inputByLabel<HTMLSelectElement>(dialog, 'Icon 2').value).toBe('');
		setValue(inputByLabel<HTMLSelectElement>(dialog, 'Icon 2'), '5Boxes:4');
		clickButton(dialog, 'OK');
		await result;
		expect(formats(ctx)[0]!.rules[0]).toMatchObject({
			icons: [
				{ set: '3Flags', index: 0 },
				{ set: '5Boxes', index: 4 },
				{ set: '3Arrows', index: 2 },
			],
			formula: '$B1>0',
			thresholds: [{}, { type: 'num', value: '3', gte: false }, { type: 'num', value: '6' }],
		});
	});

	it('shows, changes and clears the formula that turns the icons on', async () => {
		const label = 'Show icons only where this formula is true (optional):';
		const ctx = setup();
		let result = ctx.dialogs.open('cf-rule');
		let dialog = await waitForDialog(ctx, 'cf-rule');
		setValue(inputByLabel<HTMLSelectElement>(dialog, 'Format Style'), 'iconSet');
		// An equals sign alone is no formula, as in the other formula fields.
		setValue(inputByLabel(dialog, label), '=');
		clickButton(dialog, 'OK');
		await tick();
		expect(ctx.toasts.at(-1)?.message).toBe('Enter a formula.');
		expect(formats(ctx)).toHaveLength(0);
		setValue(inputByLabel(dialog, label), '=$C2>0');
		clickButton(dialog, 'OK');
		await result;
		expect(formats(ctx)[0]!.rules[0]).toMatchObject({ type: 'iconSet', formula: '$C2>0' });

		result = ctx.dialogs.open('cf-rule', { format: 0, rule: 0 });
		dialog = await waitForDialog(ctx, 'cf-rule');
		expect(inputByLabel(dialog, label).value).toBe('=$C2>0');
		setValue(inputByLabel(dialog, label), ' ');
		clickButton(dialog, 'OK');
		await result;
		expect(formats(ctx)[0]!.rules[0]).not.toHaveProperty('formula');
	});

	it("reads the formula of an icon rule in R1C1 from the rule's first cell", async () => {
		const ctx = setup();
		ctx.workbook()!.refMode = 'R1C1';
		const result = ctx.dialogs.open('cf-rule');
		const dialog = await waitForDialog(ctx, 'cf-rule');
		setValue(inputByLabel<HTMLSelectElement>(dialog, 'Format Style'), 'iconSet');
		setValue(
			inputByLabel(dialog, 'Show icons only where this formula is true (optional):'),
			'=RC[1]>0',
		);
		clickButton(dialog, 'OK');
		await result;
		expect(formats(ctx)[0]!.rules[0]).toMatchObject({ formula: 'C2>0' });
	});

	it('shows and takes a limit of an icon on another sheet, whatever its type', async () => {
		const ctx = setup();
		const session = ctx.session()!;
		session.addSheet('Limits');
		session.addConditionalFormat(0, {
			ranges: [{ start: { row: 1, col: 1 }, end: { row: 8, col: 1 } }],
			rules: [
				{
					type: 'iconSet',
					iconSet: '3Arrows',
					thresholds: [
						{ type: 'percent', value: '0' },
						{ type: 'num', value: '3' },
						{ type: 'num', value: 'Limits!$A$1' },
					],
					priority: 1,
					stopIfTrue: true,
					extensionId: '{11111111-2222-4333-8444-555555555555}',
				},
			],
		});
		const original = structuredClone(formats(ctx)[0]!.rules[0]!);
		let result = ctx.dialogs.open('cf-rule', { format: 0, rule: 0 });
		let dialog = await waitForDialog(ctx, 'cf-rule');
		expect(inputByLabel(dialog, 'Icon 2 value').value).toBe('3');
		expect(inputByLabel(dialog, 'Icon 3 value').value).toBe('=Limits!$A$1');
		clickButton(dialog, 'OK');
		await result;
		expect(formats(ctx)[0]!.rules[0]).toEqual(original);

		ctx.workbook()!.refMode = 'R1C1';
		result = ctx.dialogs.open('cf-rule', { format: 0, rule: 0 });
		dialog = await waitForDialog(ctx, 'cf-rule');
		expect(inputByLabel(dialog, 'Icon 3 value').value).toBe('=Limits!R1C1');
		// Without an equals sign it is meant to be a number.
		setValue(inputByLabel(dialog, 'Icon 2 value'), 'Limits!R2C1');
		clickButton(dialog, 'OK');
		await tick();
		expect(ctx.toasts.at(-1)?.message).toBe('Enter a valid number.');
		setValue(inputByLabel(dialog, 'Icon 2 value'), '=Limits!R2C1');
		clickButton(dialog, 'OK');
		await result;
		expect(formats(ctx)[0]!.rules[0]).toMatchObject({
			thresholds: [{}, { type: 'num', value: 'Limits!$A$2' }, { value: 'Limits!$A$1' }],
		});
	});

	it('takes only a number for a limit of the type Number of a colour scale', async () => {
		const ctx = setup();
		const result = ctx.dialogs.open('cf-rule');
		const dialog = await waitForDialog(ctx, 'cf-rule');
		setValue(inputByLabel<HTMLSelectElement>(dialog, 'Minimum type'), 'num');
		setValue(inputByLabel(dialog, 'Minimum value'), '=Limits!$A$1');
		clickButton(dialog, 'OK');
		await tick();
		expect(ctx.toasts.at(-1)?.message).toBe('Enter a valid number.');
		clickButton(dialog, 'Cancel');
		await result;
		expect(formats(ctx)).toHaveLength(0);
	});

	it('builds data bars and icon sets', async () => {
		const ctx = setup();
		let result = ctx.dialogs.open('cf-rule');
		let dialog = await waitForDialog(ctx, 'cf-rule');
		setValue(inputByLabel<HTMLSelectElement>(dialog, 'Format Style'), 'dataBar');
		clickButton(dialog, 'OK');
		await result;
		result = ctx.dialogs.open('cf-rule');
		dialog = await waitForDialog(ctx, 'cf-rule');
		setValue(inputByLabel<HTMLSelectElement>(dialog, 'Format Style'), 'iconSet');
		setValue(inputByLabel<HTMLSelectElement>(dialog, 'Icon Style'), '4Arrows');
		clickButton(dialog, 'OK');
		await result;
		const [bars, icons] = formats(ctx).map((f) => f.rules[0]!);
		expect(bars).toMatchObject({ type: 'dataBar', min: { type: 'min' }, max: { type: 'max' } });
		expect(icons).toMatchObject({ type: 'iconSet', iconSet: '4Arrows' });
		expect(icons?.type === 'iconSet' && icons.thresholds).toHaveLength(4);
	});

	it('builds a cell value rule with the Format... style', async () => {
		const ctx = setup();
		const result = ctx.dialogs.open('cf-rule');
		const dialog = await waitForDialog(ctx, 'cf-rule');
		chooseType(dialog, 'contains');
		setValue(inputByLabel(dialog, 'Value'), '1');
		setValue(inputByLabel(dialog, 'and'), '=C1');
		clickButton(dialog, 'Format...');
		await tick();
		clickButton(dialog, 'OK');
		await result;
		expect(formats(ctx)[0]!.rules[0]).toMatchObject({
			type: 'cellIs',
			operator: 'between',
			formulas: ['1', 'C1'],
			style: { fill: { bgColor: { rgb: 'FFFFFF00' } } },
		});
	});

	it('covers text, blanks, top, average, unique and formula rules', async () => {
		const ctx = setup();
		const add = async (fill: (d: HTMLElement) => void) => {
			const result = ctx.dialogs.open('cf-rule');
			const dialog = await waitForDialog(ctx, 'cf-rule');
			fill(dialog);
			clickButton(dialog, 'OK');
			await result;
			return formats(ctx).at(-1)!.rules[0];
		};
		expect(
			await add((d) => {
				chooseType(d, 'contains');
				setValue(inputByLabel<HTMLSelectElement>(d, 'Cells with'), 'text');
				setValue(inputByLabel<HTMLSelectElement>(d, 'Text operator'), 'endsWith');
				setValue(inputByLabel(d, 'Text'), 'x');
			}),
		).toMatchObject({ type: 'endsWith', text: 'x' });
		expect(
			await add((d) => {
				chooseType(d, 'contains');
				setValue(inputByLabel<HTMLSelectElement>(d, 'Cells with'), 'notContainsErrors');
			}),
		).toMatchObject({ type: 'notContainsErrors' });
		expect(
			await add((d) => {
				chooseType(d, 'top');
				setValue(inputByLabel<HTMLSelectElement>(d, 'Rank'), 'bottom');
				setValue(inputByLabel(d, 'Count'), '4');
			}),
		).toMatchObject({ type: 'top10', rank: 4, bottom: true });
		expect(
			await add((d) => {
				chooseType(d, 'average');
				setValue(inputByLabel<HTMLSelectElement>(d, 'Format values that are:'), 'equalBelow');
			}),
		).toMatchObject({ type: 'aboveAverage', below: true, equalAverage: true });
		expect(
			await add((d) => {
				chooseType(d, 'unique');
				setValue(inputByLabel<HTMLSelectElement>(d, 'Format all:'), 'uniqueValues');
			}),
		).toMatchObject({ type: 'uniqueValues' });
		expect(
			await add((d) => {
				chooseType(d, 'formula');
				setValue(inputByLabel(d, 'Format values where this formula is true:'), '=MOD(ROW(),2)=0');
			}),
		).toMatchObject({ type: 'expression', formula: 'MOD(ROW(),2)=0' });
	});

	it('edits an existing rule in place, keeping its priority', async () => {
		const ctx = setup();
		ctx.session()!.addConditionalFormat(0, {
			ranges: [{ start: { row: 0, col: 0 }, end: { row: 3, col: 0 } }],
			rules: [{ type: 'expression', formula: 'A1>1', style: {}, priority: 1 }],
		});
		const result = ctx.dialogs.open('cf-rule', { format: 0, rule: 0 });
		const dialog = await waitForDialog(ctx, 'cf-rule');
		const input = inputByLabel(dialog, 'Format values where this formula is true:');
		expect(input.value).toBe('=A1>1');
		setValue(input, '=A1>2');
		clickButton(dialog, 'OK');
		await result;
		expect(formats(ctx)).toHaveLength(1);
		expect(formats(ctx)[0]!.rules[0]).toMatchObject({ formula: 'A1>2', priority: 1 });
	});

	it('Escape and Cancel add nothing; an empty formula keeps the dialog open', async () => {
		const ctx = setup();
		const result = ctx.dialogs.open('cf-rule');
		pressKey((await waitForDialog(ctx, 'cf-rule')).querySelector('[role="listbox"]')!, 'Escape');
		expect(await result).toBeUndefined();
		void ctx.dialogs.open('cf-rule');
		const dialog = await waitForDialog(ctx, 'cf-rule');
		chooseType(dialog, 'formula');
		clickButton(dialog, 'OK');
		await tick();
		expect(ctx.toasts).toHaveLength(1);
		clickButton(dialog, 'Cancel');
		expect(formats(ctx)).toEqual([]);
	});
});
