// @vitest-environment jsdom
import { createWorkbook } from 'ooxml-core/xlsx';
import { describe, expect, it } from 'vitest';
import { allCommands } from './index';
import { createTestContext } from './test-support';

// The grid measures the painted window; the command only needs its answer.
const splitAt = (active: { row: number; col: number }) => ({
	split: {
		x: active.col * 960,
		y: active.row * 300,
		activePane: 'bottomRight' as const,
	},
	topLeft: { row: 7, col: 9 },
});

function setup() {
	const ctx = createTestContext(createWorkbook(), { grid: { splitAt } });
	ctx.commands.registerAll(allCommands());
	return ctx;
}

describe('View > Split', () => {
	it('toggles a split at the active cell and removes it again', async () => {
		const ctx = setup();
		const ws = ctx.workbook()!.sheets[0]!;
		ctx.select('C4');
		await ctx.commands.run('view.split');
		expect(ws.view.split).toEqual({ x: 1920, y: 900, activePane: 'bottomRight' });
		expect(ws.view.topLeft).toEqual({ row: 7, col: 9 });
		expect(ctx.commands.get('view.split')?.checked?.(ctx)).toBe(true);
		await ctx.commands.run('view.split');
		expect(ws.view.split).toBeUndefined();
	});

	it('undoes as one step', async () => {
		const ctx = setup();
		const ws = ctx.workbook()!.sheets[0]!;
		ctx.select('B2');
		await ctx.commands.run('view.split');
		expect(ctx.session()!.undoLabel()).toBe('Split window');
		ctx.session()!.undo();
		expect(ws.view.split).toBeUndefined();
	});

	it('freezes the visible rows and columns of a scrolled window', async () => {
		const ctx = createTestContext(createWorkbook(), {
			grid: { splitAt, firstVisible: () => ({ row: 49, col: 3 }) },
		});
		ctx.commands.registerAll(allCommands());
		const ws = ctx.workbook()!.sheets[0]!;
		ctx.select('F55');
		await ctx.commands.run('view.freeze-panes');
		expect(ws.view.freeze).toEqual({ rows: 5, cols: 2, start: { row: 49, col: 3 } });
		await ctx.commands.run('view.freeze-panes');
		expect(ws.view.freeze).toBeUndefined();
		await ctx.commands.run('view.freeze-top-row');
		expect(ws.view.freeze).toEqual({ rows: 1, cols: 0, start: { row: 49, col: 0 } });
		await ctx.commands.run('view.freeze-first-column');
		expect(ws.view.freeze).toEqual({ rows: 0, cols: 1, start: { row: 0, col: 3 } });
	});

	it('freezes half of the window when the active cell is its first cell or outside it', async () => {
		// Excel 16 shows D50:AG96 and freezes 23 rows and 15 columns (excel-view-behaviour.json).
		const ctx = createTestContext(createWorkbook(), {
			grid: {
				firstVisible: () => ({ row: 49, col: 3 }),
				lastVisible: () => ({ row: 95, col: 32 }),
			},
		});
		ctx.commands.registerAll(allCommands());
		const ws = ctx.workbook()!.sheets[0]!;
		const half = { rows: 23, cols: 15, start: { row: 49, col: 3 } };
		for (const cell of ['D50', 'A1', 'F10', 'B55', 'F500', 'CA55']) {
			ctx.select(cell);
			await ctx.commands.run('view.freeze-panes');
			expect(ws.view.freeze, cell).toEqual(half);
			await ctx.commands.run('view.freeze-panes');
			expect(ws.view.freeze, cell).toBeUndefined();
		}
		// In the first row or column of the window only the other axis freezes.
		ctx.select('F50');
		await ctx.commands.run('view.freeze-panes');
		expect(ws.view.freeze).toEqual({ rows: 0, cols: 2, start: { row: 0, col: 3 } });
	});

	it('freezes hidden rows and columns with the first one that shows', async () => {
		const ctx = setup();
		const ws = ctx.workbook()!.sheets[0]!;
		ws.rowInfo.set(0, { hidden: true });
		ws.rowInfo.set(1, { hidden: true });
		ws.columns.push({ min: 0, max: 0, hidden: true });
		await ctx.commands.run('view.freeze-top-row');
		expect(ws.view.freeze).toEqual({ rows: 3, cols: 0 });
		await ctx.commands.run('view.freeze-first-column');
		expect(ws.view.freeze).toEqual({ rows: 0, cols: 2 });
	});

	it('excludes Freeze Panes in both directions', async () => {
		const ctx = setup();
		const ws = ctx.workbook()!.sheets[0]!;
		ctx.select('C4');
		await ctx.commands.run('view.freeze-panes');
		expect(ws.view.freeze).toEqual({ rows: 3, cols: 2 });
		await ctx.commands.run('view.split');
		expect(ws.view.freeze).toBeUndefined();
		expect(ws.view.split).toBeDefined();
		await ctx.commands.run('view.freeze-top-row');
		expect(ws.view.split).toBeUndefined();
		expect(ws.view.freeze).toEqual({ rows: 1, cols: 0 });
	});
});
