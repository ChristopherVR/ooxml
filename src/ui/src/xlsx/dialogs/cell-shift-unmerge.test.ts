// @vitest-environment jsdom
// Insert / Delete cells asks before it unmerges a merged range the band cuts (Excel's prompt).
import { createWorkbook, getCell } from 'ooxml-core/xlsx';
import { afterEach, describe, expect, it } from 'vitest';
import {
	clickButton,
	createTestContext,
	dialogEl,
	inputByLabel,
	tick,
} from '../commands/test-support';
import { registerSimpleDialogs } from './simple';
import { registerToolDialogs } from './register-tools';

afterEach(() => (document.body.innerHTML = ''));

function setup() {
	const ctx = createTestContext(createWorkbook());
	registerToolDialogs(ctx);
	registerSimpleDialogs(ctx);
	ctx.session()!.setCellInput(0, 0, 0, 'x');
	ctx.session()!.merge(0, { start: { row: 2, col: 0 }, end: { row: 2, col: 1 } }, 'merge');
	ctx.select('A1');
	return ctx;
}
const merges = (ctx: ReturnType<typeof setup>) => ctx.workbook()!.sheets[0]!.merges;
const MESSAGE = 'This operation will cause some merged cells to unmerge. Do you want to continue?';

describe('Insert cells over a merged range', () => {
	it('asks first and unmerges on OK', async () => {
		const ctx = setup();
		const run = ctx.dialogs.open('insert-cells');
		inputByLabel(dialogEl(ctx, 'insert-cells'), 'Shift cells down').click();
		clickButton(dialogEl(ctx, 'insert-cells'), 'OK');
		await tick();
		expect(dialogEl(ctx, 'confirm').textContent).toContain(MESSAGE);
		expect(merges(ctx)).toHaveLength(1);
		clickButton(dialogEl(ctx, 'confirm'), 'OK');
		expect(await run).toBe('down');
		expect(merges(ctx)).toHaveLength(0);
		expect(getCell(ctx.workbook()!.sheets[0]!, 1, 0)?.value).toBe('x');
	});

	it('leaves everything untouched on Cancel', async () => {
		const ctx = setup();
		const run = ctx.dialogs.open('insert-cells');
		inputByLabel(dialogEl(ctx, 'insert-cells'), 'Shift cells down').click();
		clickButton(dialogEl(ctx, 'insert-cells'), 'OK');
		await tick();
		clickButton(dialogEl(ctx, 'confirm'), 'Cancel');
		await tick();
		clickButton(dialogEl(ctx, 'insert-cells'), 'Cancel');
		await run;
		expect(merges(ctx)).toHaveLength(1);
		expect(getCell(ctx.workbook()!.sheets[0]!, 0, 0)?.value).toBe('x');
	});

	it('does not ask when the band does not cut a merge', async () => {
		const ctx = setup();
		ctx.select('A1:B1');
		const run = ctx.dialogs.open('insert-cells');
		inputByLabel(dialogEl(ctx, 'insert-cells'), 'Shift cells down').click();
		clickButton(dialogEl(ctx, 'insert-cells'), 'OK');
		expect(await run).toBe('down');
		expect(ctx.root.querySelector('[data-dialog="confirm"]')).toBeNull();
		expect(merges(ctx)[0]?.start.row).toBe(3);
	});
});
