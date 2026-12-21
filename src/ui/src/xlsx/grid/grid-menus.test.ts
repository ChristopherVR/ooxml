// @vitest-environment jsdom
// A row or column header context menu acts on the rows or columns the click is inside: the clicked
// header, or the selection when the click is inside a selected whole-row or whole-column range. A
// selection that is not a whole row (a column, a part of a row) is not "the rows" of a row-header
// click, and a whole-row selection does not stay selected for a click on a row outside it, so
// Delete from the menu removed every row, or the wrong ones.
import { createWorkbook, MAX_COL, MAX_ROW } from 'ooxml-core/xlsx';
import type { CellRange } from 'ooxml-core/xlsx';
import { afterEach, describe, expect, it } from 'vitest';
import { GridView } from './grid-view';
import { wireMenus } from './grid-menus';
import { createTestContext, type TestContext } from './test-context';

let dispose: (() => void) | undefined;
afterEach(() => {
	dispose?.();
	dispose = undefined;
	document.body.replaceChildren();
});

function setup() {
	const ctx = createTestContext(createWorkbook());
	const container = document.createElement('div');
	ctx.root.append(container);
	const view = new GridView(ctx, container);
	const unwire = wireMenus(view, () => {});
	dispose = () => {
		unwire();
		view.destroy();
	};
	return { ctx, view };
}

const rows = (from: number, to: number): CellRange => ({
	start: { row: from, col: 0 },
	end: { row: to, col: MAX_COL },
});
const cols = (from: number, to: number): CellRange => ({
	start: { row: 0, col: from },
	end: { row: MAX_ROW, col: to },
});
const block = (r0: number, c0: number, r1: number, c1: number): CellRange => ({
	start: { row: r0, col: c0 },
	end: { row: r1, col: c1 },
});

function select(ctx: TestContext, ...ranges: CellRange[]): void {
	const first = ranges[0]!;
	ctx.selection.set({ active: first.start, anchor: first.start, ranges });
}

/** Right-clicks the header of a 0-based row, or of a 0-based column. */
function rightClick(view: GridView, at: { row: number } | { col: number }): void {
	const g = view.geometry;
	const clientX = 'col' in at ? g.colX(at.col) + 5 : g.headerW / 2;
	const clientY = 'row' in at ? g.rowY(at.row) + 5 : g.headerH / 2;
	view.view.dispatchEvent(
		new MouseEvent('contextmenu', { bubbles: true, cancelable: true, button: 2, clientX, clientY }),
	);
}

describe('a header context menu acts on the rows or columns the click is inside', () => {
	it('a row-header click with a column selected selects only the clicked row', () => {
		const { ctx, view } = setup();
		select(ctx, cols(1, 1));
		rightClick(view, { row: 2 });
		expect(ctx.selection.get().ranges).toEqual([rows(2, 2)]);
		expect(ctx.selection.get().active).toEqual({ row: 2, col: 0 });
	});

	it('a column-header click with rows selected selects only the clicked column', () => {
		const { ctx, view } = setup();
		select(ctx, rows(1, 2));
		rightClick(view, { col: 2 });
		expect(ctx.selection.get().ranges).toEqual([cols(2, 2)]);
	});

	it('a row-header click with a part of a row selected selects the whole clicked row', () => {
		const { ctx, view } = setup();
		select(ctx, block(2, 0, 2, 3));
		rightClick(view, { row: 2 });
		expect(ctx.selection.get().ranges).toEqual([rows(2, 2)]);
	});

	it('a row-header click outside a whole-row selection selects only the clicked row', () => {
		const { ctx, view } = setup();
		select(ctx, rows(1, 3));
		rightClick(view, { row: 9 });
		expect(ctx.selection.get().ranges).toEqual([rows(9, 9)]);
	});

	it('a column-header click outside a whole-column selection selects only the clicked column', () => {
		const { ctx, view } = setup();
		select(ctx, cols(1, 2));
		rightClick(view, { col: 4 });
		expect(ctx.selection.get().ranges).toEqual([cols(4, 4)]);
	});

	it('a row-header click directly after the last selected row selects only that row', () => {
		const { ctx, view } = setup();
		select(ctx, rows(1, 3));
		rightClick(view, { row: 4 });
		expect(ctx.selection.get().ranges).toEqual([rows(4, 4)]);
	});

	it('a row-header click inside a whole-row selection keeps the selection', () => {
		const { ctx, view } = setup();
		select(ctx, rows(1, 3));
		rightClick(view, { row: 2 });
		expect(ctx.selection.get().ranges).toEqual([rows(1, 3)]);
	});

	it('a column-header click inside a whole-column selection keeps the selection', () => {
		const { ctx, view } = setup();
		select(ctx, cols(1, 3));
		rightClick(view, { col: 2 });
		expect(ctx.selection.get().ranges).toEqual([cols(1, 3)]);
	});

	it('never leaves a whole column first for a row command in a mixed selection', () => {
		const { ctx, view } = setup();
		select(ctx, cols(1, 1), rows(2, 3));
		rightClick(view, { row: 2 });
		expect(ctx.selection.get().ranges).toEqual([rows(2, 3)]);
	});

	it('never leaves every column selected for a column command after Select All', () => {
		const { ctx, view } = setup();
		select(ctx, rows(0, MAX_ROW));
		rightClick(view, { col: 3 });
		expect(ctx.selection.get().ranges).toEqual([cols(3, 3)]);
	});

	it('puts the clicked group first for commands that use the first range', () => {
		const { ctx, view } = setup();
		select(ctx, cols(1, 1), cols(4, 5));
		rightClick(view, { col: 5 });
		expect(ctx.selection.get().ranges).toEqual([cols(4, 5), cols(1, 1)]);
		expect(ctx.selection.get().active).toEqual({ row: 0, col: 4 });
	});

	it('a click on a cell leaves the selection alone', () => {
		const { ctx, view } = setup();
		select(ctx, cols(1, 1));
		view.view.dispatchEvent(
			new MouseEvent('contextmenu', {
				bubbles: true,
				cancelable: true,
				button: 2,
				clientX: view.geometry.colX(5) + 5,
				clientY: view.geometry.rowY(5) + 5,
			}),
		);
		expect(ctx.selection.get().ranges).toEqual([cols(1, 1)]);
	});
});
