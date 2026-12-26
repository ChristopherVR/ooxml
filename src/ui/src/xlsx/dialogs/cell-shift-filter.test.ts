// @vitest-environment jsdom
// Delete cells with Shift cells up asks before a filter turns it into a delete of whole rows.
import { createWorkbook, getCell, parseRange } from 'ooxml-core/xlsx';
import { afterEach, expect, it } from 'vitest';
import {
	clickButton,
	createTestContext,
	dialogEl,
	inputByLabel,
	tick,
} from '../commands/test-support';
import { allCommands } from '../commands/index';
import { registerSimpleDialogs } from './simple';
import { registerToolDialogs } from './register-tools';

afterEach(() => (document.body.innerHTML = ''));

/** Six rows with a filter in A:B that hides row 3, C5:C6 below it and D beside. */
function setup(select: string) {
	const ctx = createTestContext(createWorkbook());
	registerToolDialogs(ctx);
	registerSimpleDialogs(ctx);
	const session = ctx.session()!;
	session.setRangeValues(0, { row: 0, col: 0 }, [
		['Key', 'Qty', 'c', 'far 1'],
		['a', 1, 'c', 'far 2'],
		['b', 2, 'c', 'far 3'],
		['a', 3, 'c', 'far 4'],
		[null, null, 'c', 'far 5'],
		[null, null, 'c', 'far 6'],
	]);
	session.setAutoFilter(0, parseRange('A1:B4')!);
	session.filterColumn(0, 0, ['a']);
	ctx.select(select);
	return ctx;
}
const far = (ctx: ReturnType<typeof setup>) =>
	[0, 1, 2, 3, 4, 5].map((row) => getCell(ctx.workbook()!.sheets[0]!, row, 3)?.value);
async function shiftUp(ctx: ReturnType<typeof setup>) {
	const run = ctx.dialogs.open('delete-cells');
	inputByLabel(dialogEl(ctx, 'delete-cells'), 'Shift cells up').click();
	clickButton(dialogEl(ctx, 'delete-cells'), 'OK');
	await tick();
	return run;
}

it('says how many rows go, also beside the selection, and deletes them on OK', async () => {
	const ctx = setup('C2:C4');
	const run = shiftUp(ctx);
	await tick();
	const question = dialogEl(ctx, 'confirm');
	expect(question.textContent).toContain('entire sheet rows');
	expect(question.textContent).toContain('Rows to delete: 2.');
	expect(far(ctx)).toHaveLength(6);
	clickButton(question, 'OK');
	expect(await run).toBe('up');
	expect(far(ctx)).toEqual(['far 1', 'far 3', 'far 5', 'far 6', undefined, undefined]);
	ctx.session()!.undo();
	expect(far(ctx)[1]).toBe('far 2');
});

it('deletes nothing on Cancel, or when the filter changed while it asked', async () => {
	const ctx = setup('C2:C4');
	void shiftUp(ctx);
	await tick();
	clickButton(dialogEl(ctx, 'confirm'), 'Cancel');
	await tick();
	expect(far(ctx)[1]).toBe('far 2');
	clickButton(dialogEl(ctx, 'delete-cells'), 'OK');
	await tick();
	ctx.session()!.filterColumn(0, 0, undefined);
	clickButton(dialogEl(ctx, 'confirm'), 'OK');
	await tick();
	expect(far(ctx)[1]).toBe('far 2');
	expect(ctx.root.querySelector('[data-dialog="delete-cells"]')).not.toBeNull();
});

it('does not ask without criteria', async () => {
	const ctx = setup('C2:C4');
	ctx.session()!.filterColumn(0, 0, undefined);
	expect(await shiftUp(ctx)).toBe('up');
	expect(ctx.root.querySelector('[data-dialog="confirm"]')).toBeNull();
	expect(far(ctx)[1]).toBe('far 2');
});

it('keeps the hidden rows when Entire row or Delete Sheet Rows deletes the rows around them', async () => {
	const left = ['far 1', 'far 3', 'far 5', 'far 6', undefined, undefined];
	const ctx = setup('C2:C4');
	ctx.commands.registerAll(allCommands());
	const run = ctx.dialogs.open('delete-cells');
	inputByLabel(dialogEl(ctx, 'delete-cells'), 'Entire row').click();
	clickButton(dialogEl(ctx, 'delete-cells'), 'OK');
	expect(await run).toBe('row');
	expect(far(ctx)).toEqual(left);
	ctx.session()!.undo();
	expect(far(ctx)[1]).toBe('far 2');
	await ctx.commands.run('cells.delete-rows');
	expect(far(ctx)).toEqual(left);
});
