// @vitest-environment jsdom
import { BUILTIN_NUMBER_FORMATS, createWorkbook, getCell, styleAt } from 'ooxml-core/xlsx';
import { afterEach, describe, expect, it } from 'vitest';
import {
	clickButton,
	createTestContext,
	inputByLabel,
	pressKey,
	setValue,
	waitForDialog,
} from '../../commands/test-support';
import { registerRuleDialogs } from '../register-rules';
import { detectCategory, buildCode, DEFAULT_OPTIONS } from 'ooxml-core/xlsx/ui';

afterEach(() => (document.body.innerHTML = ''));

function setup() {
	const ctx = createTestContext(createWorkbook());
	registerRuleDialogs(ctx);
	ctx.session()!.setCellValue(0, 0, 0, 1234.5);
	return ctx;
}

const styleOf = (ctx: ReturnType<typeof setup>, row = 0, col = 0) => {
	const wb = ctx.workbook()!;
	return styleAt(wb, getCell(wb.sheets[0]!, row, col)?.styleId);
};

const option = (root: HTMLElement, value: string) =>
	root.querySelector<HTMLElement>(`[role="option"][data-value="${value}"]`)!;
const sample = (root: HTMLElement) => root.querySelector<HTMLElement>('[data-sample]')!.textContent;

describe('number categories', () => {
	it('detects the category of known codes and falls back to Custom', () => {
		expect(detectCategory('General').category).toBe('general');
		expect(detectCategory('0.00%')).toMatchObject({
			category: 'percentage',
			options: { decimals: 2 },
		});
		expect(detectCategory('#,##0.0').options).toMatchObject({ decimals: 1, thousands: true });
		expect(detectCategory(BUILTIN_NUMBER_FORMATS[44] ?? '').category).toBe('accounting');
		expect(detectCategory('m/d/yyyy').category).toBe('date');
		expect(detectCategory('0.0"kg"').category).toBe('custom');
		expect(buildCode('number', { ...DEFAULT_OPTIONS, decimals: 0, negative: 2 })).toBe('0_);(0)');
	});
});

describe('Format Cells: Number tab', () => {
	it('updates the sample live and applies the code on OK', async () => {
		const ctx = setup();
		const result = ctx.dialogs.open('format-cells');
		const dialog = await waitForDialog(ctx, 'format-cells');
		expect(sample(dialog)).toBe('1234.5');
		option(dialog, 'number').click();
		expect(sample(dialog)).toBe('1234.50');
		setValue(inputByLabel(dialog, 'Decimal places:'), '1');
		expect(sample(dialog)).toBe('1234.5');
		clickButton(dialog, 'OK');
		expect(await result).toBe(true);
		expect(styleOf(ctx).numFmt).toBe('0.0');
		expect(ctx.session()!.undoLabel()).toBe('Format Cells');
	});

	it('edits a custom code', async () => {
		const ctx = setup();
		const result = ctx.dialogs.open('format-cells');
		const dialog = await waitForDialog(ctx, 'format-cells');
		option(dialog, 'custom').click();
		setValue(inputByLabel(dialog, 'Type:'), '0.000');
		expect(sample(dialog)).toBe('1234.500');
		clickButton(dialog, 'OK');
		await result;
		expect(styleOf(ctx).numFmt).toBe('0.000');
	});

	it('opens on the detected or requested category', async () => {
		const ctx = setup();
		ctx
			.session()!
			.applyStyle(0, [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }], { numFmt: '0.00%' });
		void ctx.dialogs.open('format-cells');
		const dialog = await waitForDialog(ctx, 'format-cells');
		expect(option(dialog, 'percentage').getAttribute('aria-selected')).toBe('true');
		clickButton(dialog, 'Cancel');
		const result = ctx.dialogs.open('format-cells', { category: 'accounting' });
		clickButton(await waitForDialog(ctx, 'format-cells'), 'OK');
		await result;
		expect(styleOf(ctx).numFmt).toBe(BUILTIN_NUMBER_FORMATS[44]);
	});

	it('Cancel and Escape change nothing', async () => {
		const ctx = setup();
		const first = ctx.dialogs.open('format-cells');
		const dialog = await waitForDialog(ctx, 'format-cells');
		option(dialog, 'percentage').click();
		clickButton(dialog, 'Cancel');
		expect(await first).toBeUndefined();
		const second = ctx.dialogs.open('format-cells');
		const again = await waitForDialog(ctx, 'format-cells');
		pressKey(again.querySelector('[role="tab"]')!, 'Escape');
		expect(await second).toBeUndefined();
		expect(styleOf(ctx).numFmt).toBe('General');
		expect(ctx.session()!.undoLabel()).not.toBe('Format Cells');
	});

	it('OK without changes leaves the workbook alone', async () => {
		const ctx = setup();
		const before = ctx.workbook()!.styles.length;
		const result = ctx.dialogs.open('format-cells');
		clickButton(await waitForDialog(ctx, 'format-cells'), 'OK');
		await result;
		expect(ctx.workbook()!.styles.length).toBe(before);
	});
});

describe('Format Cells: Alignment and Protection tabs', () => {
	it('applies only the changed alignment fields and merges', async () => {
		const ctx = setup();
		ctx.select('A1:B2');
		const result = ctx.dialogs.open('format-cells', { tab: 'alignment' });
		const dialog = await waitForDialog(ctx, 'format-cells');
		setValue(inputByLabel<HTMLSelectElement>(dialog, 'Horizontal:'), 'center');
		setValue(inputByLabel(dialog, 'Degrees'), '-45');
		inputByLabel(dialog, 'Wrap text').click();
		inputByLabel(dialog, 'Merge cells').click();
		clickButton(dialog, 'OK');
		await result;
		expect(styleOf(ctx).alignment).toEqual({
			horizontal: 'center',
			textRotation: 135,
			wrapText: true,
		});
		expect(ctx.workbook()!.sheets[0]!.merges).toHaveLength(1);
		ctx.session()!.undo();
		expect(ctx.workbook()!.sheets[0]!.merges).toHaveLength(0);
		expect(styleOf(ctx).alignment).toBeUndefined();
	});

	it('sets the text direction, with undo, and goes back to Context', async () => {
		const ctx = setup();
		ctx.select('A1');
		const choose = async (name: string) => {
			const result = ctx.dialogs.open('format-cells', { tab: 'alignment' });
			const dialog = await waitForDialog(ctx, 'format-cells');
			const list = inputByLabel<HTMLSelectElement>(dialog, 'Text direction:');
			const before = list.selectedOptions[0]!.textContent;
			setValue(list, [...list.options].find((option) => option.textContent === name)!.value);
			clickButton(dialog, 'OK');
			await result;
			return before;
		};
		expect(await choose('Right-to-Left')).toBe('Context');
		expect(styleOf(ctx).alignment).toEqual({ readingOrder: 2 });
		expect(await choose('Left-to-Right')).toBe('Right-to-Left');
		expect(styleOf(ctx).alignment).toEqual({ readingOrder: 1 });
		expect(await choose('Context')).toBe('Left-to-Right');
		expect(styleOf(ctx).alignment).toBeUndefined();
		ctx.session()!.undo();
		expect(styleOf(ctx).alignment).toEqual({ readingOrder: 1 });
	});

	it('unlocks cells', async () => {
		const ctx = setup();
		const result = ctx.dialogs.open('format-cells', { tab: 'protection' });
		const dialog = await waitForDialog(ctx, 'format-cells');
		expect(
			dialog
				.querySelector<HTMLElement>('[role="tab"][data-tab="protection"]')
				?.getAttribute('aria-selected'),
		).toBe('true');
		inputByLabel(dialog, 'Locked').click();
		clickButton(dialog, 'OK');
		await result;
		expect(styleOf(ctx).protection).toEqual({ locked: false });
	});

	it('moves between tabs with the arrow keys', async () => {
		const ctx = setup();
		void ctx.dialogs.open('format-cells');
		const dialog = await waitForDialog(ctx, 'format-cells');
		const first = dialog.querySelector<HTMLElement>('[role="tab"]')!;
		pressKey(first, 'ArrowRight');
		expect(
			dialog.querySelector('[role="tab"][aria-selected="true"]')?.getAttribute('data-tab'),
		).toBe('alignment');
	});
});
