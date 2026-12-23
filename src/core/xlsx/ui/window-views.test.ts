import { describe, expect, it } from 'vitest';
import { peer } from '../collab/test-support/peers';
import { createEditSession, createWorkbook } from '../index';
import { arrangeWindows, SheetWindowViews, shownSheetIndex } from './window-views';

function open() {
	const book = createWorkbook({ sheets: ['One', 'Two'] });
	const session = createEditSession(book);
	const changes: [number, string][] = [];
	const views = new SheetWindowViews(
		(index) => book.sheets[index],
		(sheet, label) => changes.push([sheet, label]),
	);
	return { book, session, views, changes, sheet: book.sheets[0]! };
}

describe('views of a further window', () => {
	it('keeps its panes, zoom and mode out of the workbook and its undo steps', () => {
		const { session, views, changes, sheet } = open();
		views.copy(sheet, sheet.view);
		views.setFreeze(0, { rows: 2, cols: 0 });
		views.setViewState(0, { zoom: 150, mode: 'pageBreakPreview' });
		views.setSheetView(0, { showGridLines: false });
		expect(views.viewOf(sheet)).toMatchObject({
			freeze: { rows: 2, cols: 0 },
			zoom: 150,
			mode: 'pageBreakPreview',
			showGridLines: false,
		});
		expect(sheet.view.freeze).toBeUndefined();
		expect(sheet.view.zoom).toBe(100);
		expect(session.canUndo()).toBe(false);
		expect(changes.map(([, label]) => label)).toEqual(['Freeze panes', 'View', 'Sheet view']);
	});

	it('is not changed by an undo of the first window', () => {
		const { session, views, sheet } = open();
		session.setFreeze(0, { rows: 1, cols: 1 });
		views.copy(sheet, sheet.view);
		views.setSplit(0, { x: 900, y: 0 });
		session.undo();
		expect(sheet.view.freeze).toBeUndefined();
		expect(views.viewOf(sheet).split).toMatchObject({ x: 900, y: 0 });
	});

	it('moves its frozen pane with inserted rows, their undo and their redo', () => {
		const { session, views, sheet } = open();
		views.copy(sheet, sheet.view);
		views.setFreeze(0, { rows: 3, cols: 0 });
		session.insertRows(0, 1, 2);
		expect(views.viewOf(sheet).freeze).toEqual({ rows: 5, cols: 0 });
		session.undo();
		expect(views.viewOf(sheet).freeze).toEqual({ rows: 3, cols: 0 });
		session.redo();
		expect(views.viewOf(sheet).freeze).toEqual({ rows: 5, cols: 0 });
		session.insertRows(1, 0, 4);
		expect(views.viewOf(sheet).freeze).toEqual({ rows: 5, cols: 0 });
	});

	it('moves its frozen pane with every edit that moves the one of the first window', () => {
		const { session, views, sheet } = open();
		session.setFreeze(0, { rows: 4, cols: 2 });
		views.copy(sheet, sheet.view);
		const both = () => {
			expect(views.viewOf(sheet).freeze).toEqual(sheet.view.freeze);
			return views.viewOf(sheet).freeze;
		};
		session.batch('Two edits', () => {
			session.insertRows(0, 0, 1);
			session.deleteColumns(0, 0, 1);
		});
		expect(both()).toEqual({ rows: 5, cols: 1 });
		session.undo();
		expect(both()).toEqual({ rows: 4, cols: 2 });
		session.redo();
		expect(both()).toEqual({ rows: 5, cols: 1 });
		// A table that loses its last row keeps an empty one, so no single shift describes the edit.
		for (const [row, text] of ['Kind', 'Fruit'].entries()) session.setCellInput(0, row, 0, text);
		const area = { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } };
		session.createTable(0, area, true);
		session.deleteRows(0, 1, 2);
		expect(both()?.rows).toBeLessThan(5);
		session.undo();
		expect(both()).toEqual({ rows: 5, cols: 1 });
	});

	it('goes back with an edit that fails, and keeps a pane set after the edit', () => {
		const { session, views, sheet } = open();
		views.copy(sheet, sheet.view);
		views.setFreeze(0, { rows: 2, cols: 0 });
		expect(() =>
			session.batch('Fails', () => {
				session.insertRows(0, 0, 1);
				throw new Error('no');
			}),
		).toThrow('no');
		expect(views.viewOf(sheet).freeze).toEqual({ rows: 2, cols: 0 });
		session.insertRows(0, 0, 1);
		views.setFreeze(0, { rows: 7, cols: 0 });
		session.undo();
		expect(views.viewOf(sheet).freeze).toEqual({ rows: 7, cols: 0 });
		views.release();
		session.insertRows(0, 0, 1);
		expect(views.viewOf(sheet).freeze).toEqual({ rows: 7, cols: 0 });
	});

	it('moves its frozen pane back with a shared undo, and again with its redo', () => {
		const a = peer(createWorkbook({ sheets: ['One'] }), undefined, 1);
		const [sheet] = a.edit.workbook.sheets;
		const views = new SheetWindowViews(
			() => sheet,
			() => undefined,
		);
		views.copy(sheet!, sheet!.view);
		views.setFreeze(0, { rows: 2, cols: 0 });
		const rows = () => views.viewOf(sheet!).freeze?.rows;
		a.edit.setCellInput(0, 5, 0, 'x');
		a.edit.insertRows(0, 0, 3);
		a.edit.setCellInput(0, 9, 0, 'y');
		expect(rows()).toBe(5);
		a.room.undo();
		expect(rows()).toBe(5);
		a.room.undo();
		expect(rows()).toBe(2);
		a.room.redo();
		expect(rows()).toBe(5);
		a.room.undo();
		expect(rows()).toBe(2);
	});
});

describe('arranging windows', () => {
	it('fills the area without a gap', () => {
		for (const arrangement of ['tiled', 'horizontal', 'vertical'] as const)
			for (let count = 1; count <= 16; count++) {
				const boxes = arrangeWindows(count, arrangement);
				expect(boxes).toHaveLength(count);
				const area = boxes.reduce((sum, box) => sum + box.width * box.height, 0);
				expect(area).toBeCloseTo(10_000, 3);
			}
	});

	it('stacks, sets side by side and cascades', () => {
		expect(arrangeWindows(2, 'horizontal').map((box) => box.top)).toEqual([0, 50]);
		expect(arrangeWindows(2, 'vertical').map((box) => box.left)).toEqual([0, 50]);
		const cascade = arrangeWindows(3, 'cascade');
		expect(cascade[2]!.left).toBeGreaterThan(cascade[1]!.left);
		expect(cascade[2]!.left + cascade[2]!.width).toBeCloseTo(100);
		expect(arrangeWindows(0, 'tiled')).toEqual([]);
	});

	it('shows another sheet when the one of a window is gone or hidden', () => {
		const { book, sheet } = open();
		expect(shownSheetIndex(book.sheets, book.sheets[1])).toBe(1);
		sheet.state = 'hidden';
		expect(shownSheetIndex(book.sheets, sheet)).toBe(1);
		expect(shownSheetIndex(book.sheets, undefined)).toBe(1);
	});
});
