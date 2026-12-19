// @vitest-environment jsdom
import { createWorkbook, getCell } from 'ooxml-core/xlsx';
import { afterEach, describe, expect, it } from 'vitest';
import {
	clickButton,
	createTestContext,
	dialogEl,
	inputByLabel,
	pressKey,
	setValue,
} from '../commands/test-support';
import { orderFrom } from './find-replace';
import { registerNavigationDialogs } from './register-navigation';

afterEach(() => (document.body.innerHTML = ''));

function setup() {
	const ctx = createTestContext(createWorkbook({ sheets: ['Sheet1', 'Sheet2'] }));
	registerNavigationDialogs(ctx);
	const s = ctx.session()!;
	s.setCellInput(0, 0, 0, 'apple');
	s.setCellInput(0, 2, 1, 'Apple pie');
	s.setCellInput(0, 4, 0, 'pear');
	s.setCellInput(1, 1, 1, 'apple');
	return ctx;
}

describe('find and replace dialog', () => {
	it('switches replacement controls with the arrow keys on the tab strip', () => {
		const ctx = setup();
		void ctx.dialogs.open('find-replace');
		const dialog = dialogEl(ctx, 'find-replace');
		const find = dialog.querySelector<HTMLButtonElement>('[data-tab="find"]')!;
		const replace = dialog.querySelector<HTMLButtonElement>('[data-tab="replace"]')!;
		const replaceRow = inputByLabel(dialog, 'Replace with:').closest('label')!;
		find.focus();
		pressKey(find, 'ArrowRight');
		expect(replace.getAttribute('aria-selected')).toBe('true');
		expect(replaceRow.hidden).toBe(false);
		expect(ctx.root.activeElement).toBe(replace);
		pressKey(replace, 'ArrowLeft');
		expect(replaceRow.hidden).toBe(true);
		expect(ctx.root.activeElement).toBe(find);
	});

	it('orders matches after the active cell, wrapping', () => {
		const m = (sheet: number, row: number, col: number) => ({ sheet, row, col, text: '' });
		expect(
			orderFrom([m(0, 0, 0), m(0, 2, 1), m(1, 0, 0)], 0, 1, 0, false).map((x) => x.row),
		).toEqual([2, 0, 0]);
	});

	it('Find Next selects the next match on the sheet', async () => {
		const ctx = setup();
		const done = ctx.dialogs.open('find-replace');
		const dialog = dialogEl(ctx, 'find-replace');
		setValue(inputByLabel(dialog, 'Find what:'), 'apple');
		clickButton(dialog, 'Find Next');
		expect(ctx.selection.get().active).toEqual({ row: 2, col: 1 });
		clickButton(dialog, 'Find Next');
		expect(ctx.selection.get().active).toEqual({ row: 0, col: 0 });
		clickButton(dialog, 'Close');
		expect(await done).toBeUndefined();
	});

	it('Find All lists matches across the workbook and selecting one switches sheets', () => {
		const ctx = setup();
		void ctx.dialogs.open('find-replace');
		const dialog = dialogEl(ctx, 'find-replace');
		setValue(inputByLabel(dialog, 'Find what:'), 'apple');
		setValue(inputByLabel<HTMLSelectElement>(dialog, 'Within:'), 'workbook');
		inputByLabel(dialog, 'Match entire cell contents').click();
		clickButton(dialog, 'Find All');
		const rows = dialog.querySelectorAll('.xve-results tbody tr');
		expect(rows.length).toBe(2);
		(rows[1] as HTMLElement).click();
		expect(ctx.activeSheet()).toBe(1);
		expect(ctx.selection.get().active).toEqual({ row: 1, col: 1 });
	});

	it('formats each workbook result relative to its own cell in R1C1', () => {
		const ctx = setup();
		const session = ctx.session()!;
		session.setCellInput(0, 2, 3, '=SUM(A2,$B$1)');
		session.setCellInput(1, 4, 2, '=SUM(A2,$B$1)');
		session.setReferenceStyle('R1C1');
		void ctx.dialogs.open('find-replace');
		const dialog = dialogEl(ctx, 'find-replace');
		setValue(inputByLabel(dialog, 'Find what:'), 'SUM');
		setValue(inputByLabel<HTMLSelectElement>(dialog, 'Within:'), 'workbook');
		clickButton(dialog, 'Find All');
		const rows = Array.from(dialog.querySelectorAll('.xve-results tbody tr'));
		expect(rows.map((row) => Array.from(row.children, (td) => td.textContent))).toEqual([
			['Sheet1', 'R3C4', '=SUM(R[-1]C[-3],R1C2)'],
			['Sheet2', 'R5C3', '=SUM(R[-3]C[-2],R1C2)'],
		]);
		(rows[1] as HTMLElement).click();
		expect(ctx.activeSheet()).toBe(1);
		expect(ctx.selection.get().active).toEqual({ row: 4, col: 2 });
	});

	it('Replace All changes the matching cells and reports the count', async () => {
		const ctx = setup();
		const done = ctx.dialogs.open('find-replace', { tab: 'replace' });
		const dialog = dialogEl(ctx, 'find-replace');
		setValue(inputByLabel(dialog, 'Find what:'), 'apple');
		setValue(inputByLabel(dialog, 'Replace with:'), 'plum');
		clickButton(dialog, 'Replace All');
		const ws = ctx.workbook()!.sheets[0]!;
		expect(getCell(ws, 0, 0)?.value).toBe('plum');
		expect(getCell(ws, 2, 1)?.value).toBe('plum pie');
		expect(getCell(ctx.workbook()!.sheets[1]!, 1, 1)?.value).toBe('apple');
		expect(ctx.toasts.at(-1)?.message).toBe('All done. We made 2 replacements.');
		pressKey(inputByLabel(dialog, 'Find what:'), 'Escape');
		expect(await done).toBe(2);
	});

	describe('data validation', () => {
		function validated(validateReplace: boolean) {
			const ctx = createTestContext(createWorkbook({ sheets: ['Sheet1'] }), { validateReplace });
			registerNavigationDialogs(ctx);
			const s = ctx.session()!;
			s.setCellInput(0, 0, 0, 'a1');
			s.setCellInput(0, 1, 0, 'a2');
			s.setCellInput(0, 2, 0, 'a3');
			ctx.workbook()!.sheets[0]!.dataValidations.push({
				ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
				type: 'whole',
				operator: 'greaterThan',
				formula1: '10',
				showErrorMessage: true,
			});
			return ctx;
		}
		const replaceAllWith = (ctx: ReturnType<typeof validated>, value: string) => {
			void ctx.dialogs.open('find-replace', { tab: 'replace' });
			const dialog = dialogEl(ctx, 'find-replace');
			setValue(inputByLabel(dialog, 'Find what:'), 'a');
			setValue(inputByLabel(dialog, 'Replace with:'), value);
			clickButton(dialog, 'Replace All');
		};

		it('does not apply data validation by default, like Excel', () => {
			const ctx = validated(false);
			replaceAllWith(ctx, '');
			expect(getCell(ctx.workbook()!.sheets[0]!, 0, 0)?.value).toBe(1);
			expect(ctx.toasts.at(-1)?.message).toBe('All done. We made 3 replacements.');
		});

		it('keeps refused matches in a visible Find All list after replacing the rest', () => {
			const ctx = validated(true);
			void ctx.dialogs.open('find-replace', { tab: 'replace' });
			const dialog = dialogEl(ctx, 'find-replace');
			setValue(inputByLabel(dialog, 'Find what:'), 'a');
			clickButton(dialog, 'Find All');
			expect(dialog.querySelectorAll('tbody tr')).toHaveLength(3);
			clickButton(dialog, 'Replace All');
			expect(Array.from(dialog.querySelectorAll('tbody tr'), (tr) => tr.textContent)).toEqual([
				'Sheet1A1a1',
			]);
			expect(ctx.toasts.at(-1)?.message).toBe('All done. We made 2 replacements.');
		});

		it('skips cells whose new value fails validation when the editor opts in', () => {
			const ctx = validated(true);
			replaceAllWith(ctx, '');
			const ws = ctx.workbook()!.sheets[0]!;
			expect(getCell(ws, 0, 0)?.value).toBe('a1');
			expect(getCell(ws, 1, 0)?.value).toBe(2);
			expect(ctx.toasts.map((t) => t.message)).toContain(
				'1 cell(s) were not replaced because the new value does not match their data validation.',
			);
			expect(ctx.toasts.at(-1)?.message).toBe('All done. We made 2 replacements.');
		});
	});

	it('Replace replaces the current match and moves on', () => {
		const ctx = setup();
		void ctx.dialogs.open('find-replace', { tab: 'replace' });
		const dialog = dialogEl(ctx, 'find-replace');
		setValue(inputByLabel(dialog, 'Find what:'), 'apple');
		setValue(inputByLabel(dialog, 'Replace with:'), 'fig');
		clickButton(dialog, 'Find Next');
		clickButton(dialog.querySelector<HTMLElement>('.xve-dialog-footer')!, 'Replace');
		const ws = ctx.workbook()!.sheets[0]!;
		expect(getCell(ws, 2, 1)?.value).toBe('fig pie');
		expect(getCell(ws, 0, 0)?.value).toBe('apple');
	});

	it('opens on Find and disables Replace in read-only mode', () => {
		const ctx = setup();
		ctx.setReadOnly(true);
		void ctx.dialogs.open('find-replace', { tab: 'replace' });
		const tab = dialogEl(ctx, 'find-replace').querySelector<HTMLButtonElement>(
			'[data-tab="replace"]',
		)!;
		expect(tab.disabled).toBe(true);
		const find = dialogEl(ctx, 'find-replace').querySelector<HTMLButtonElement>(
			'[data-tab="find"]',
		)!;
		find.focus();
		for (const key of ['ArrowRight', 'ArrowLeft']) {
			pressKey(find, key);
			expect(tab.getAttribute('aria-selected')).toBe('false');
			expect(ctx.root.activeElement).toBe(find);
		}
	});

	it('Escape closes without changes', async () => {
		const ctx = setup();
		const done = ctx.dialogs.open('find-replace');
		pressKey(inputByLabel(dialogEl(ctx, 'find-replace'), 'Find what:'), 'Escape');
		expect(await done).toBeUndefined();
		expect(ctx.root.querySelector('[data-dialog]')).toBeNull();
	});
});
