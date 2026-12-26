// Frozen panes that start below or right of A1: Excel freezes the rows and columns visible in a
// scrolled window and saves the window's first cell in `sheetView/@topLeftCell` (ECMA-376 Part 1,
// 18.3.1.87 and 18.3.1.66: `xSplit` and `ySplit` count the frozen columns and rows).
import { describe, expect, it } from 'vitest';
import { createEditSession } from './edit/session';
import { freezeFrom } from './freeze';
import { createGridMetrics, createWorksheet, visibleCells } from './index';
import { navigate } from './layout/navigate';
import { GridGeometry, scrollToReveal } from './ui/grid/geometry';
import { createWorkbook } from './workbook';
import { miniPackage, roundTrip, ws } from './write/mini-package-fixtures';

const FROZEN =
	'<sheetViews><sheetView workbookViewId="0" topLeftCell="D50">' +
	'<pane xSplit="2" ySplit="5" topLeftCell="H90" activePane="bottomRight" state="frozen"/>' +
	'</sheetView></sheetViews>';
const book = (views: string) => miniPackage({ sheets: [{ name: 'S', xml: ws('', views) }] });
const freeze = { rows: 5, cols: 2, start: { row: 49, col: 3 } };

describe('panes frozen in a scrolled window', () => {
	it('reads the first frozen cell and writes it back after a view edit', async () => {
		const { wb, part, again } = await roundTrip(await book(FROZEN), (workbook) => {
			workbook.sheets[0]!.view.zoom = 120;
		});
		expect(wb.sheets[0]!.view).toMatchObject({ freeze, topLeft: { row: 89, col: 7 } });
		const xml = (await part('xl/worksheets/sheet1.xml')) ?? '';
		expect(xml).toMatch(/<sheetView [^>]*topLeftCell="D50"/);
		expect(xml).toMatch(/<pane xSplit="2" ySplit="5" topLeftCell="H90"/);
		expect(again.sheets[0]!.view.freeze).toEqual(freeze);
	});

	it('never writes a scrolling pane that starts inside the frozen cells', async () => {
		const { part } = await roundTrip(await book(''), (workbook) => {
			workbook.sheets[0]!.view.freeze = { rows: 5, cols: 0, start: { row: 49, col: 0 } };
		});
		const xml = (await part('xl/worksheets/sheet1.xml')) ?? '';
		expect(xml).toMatch(/<sheetView [^>]*topLeftCell="A50"/);
		expect(xml).toMatch(/<pane ySplit="5" topLeftCell="A55" activePane="bottomLeft"/);
	});

	it('ignores the first cell of an axis without frozen cells', async () => {
		const rows = FROZEN.replace(' xSplit="2"', '').replace('bottomRight', 'bottomLeft');
		const { wb } = await roundTrip(await book(rows));
		expect(wb.sheets[0]!.view.freeze).toEqual({ rows: 5, cols: 0, start: { row: 49, col: 0 } });
	});

	it('grows and shrinks at its boundary when rows are inserted or deleted, as in Excel', () => {
		const wb = createWorkbook();
		const session = createEditSession(wb);
		session.setFreeze(0, freeze);
		expect(wb.sheets[0]!.view.freeze).toEqual(freeze);
		session.insertRows(0, 10, 2);
		// Excel keeps the window's first cell (D50) and moves the boundary with its cells.
		expect(wb.sheets[0]!.view.freeze).toEqual({ rows: 7, cols: 2, start: { row: 49, col: 3 } });
		session.insertRows(0, 53, 1);
		expect(wb.sheets[0]!.view.freeze).toEqual({ rows: 8, cols: 2, start: { row: 49, col: 3 } });
		session.deleteRows(0, 47, 4);
		expect(wb.sheets[0]!.view.freeze).toEqual({ rows: 4, cols: 2, start: { row: 49, col: 3 } });
		session.insertRows(0, 60, 1);
		expect(wb.sheets[0]!.view.freeze).toEqual({ rows: 4, cols: 2, start: { row: 49, col: 3 } });
		// One row stays frozen when every frozen one goes.
		session.deleteRows(0, 39, 21);
		expect(wb.sheets[0]!.view.freeze).toEqual({ rows: 1, cols: 2, start: { row: 49, col: 3 } });
	});

	it('paints and hits the frozen cells at the top left of the window', () => {
		const sheet = createWorksheet('S', 1);
		sheet.view.freeze = freeze;
		const m = createGridMetrics(sheet, { zoom: 100 });
		const g = new GridGeometry({
			metrics: m,
			freeze,
			headerW: 30,
			headerH: 20,
			width: 530,
			height: 320,
			scrollLeft: 0,
			scrollTop: m.rowHeight(60) * 3,
		});
		expect(g.rowY(49)).toBe(20);
		expect(g.colX(3)).toBe(30);
		expect(g.frozenH).toBe(m.rowTop(54) - m.rowTop(49));
		expect(g.hit(31, 21)).toEqual({ area: 'cell', row: 49, col: 3 });
		// Three rows are scrolled away below the frozen ones.
		expect(g.rowAtY(20 + g.frozenH + 1)).toBe(57);
		expect(g.rowY(57)).toBe(20 + g.frozenH);
		expect(g.origin('main')).toEqual({ ox: m.colLeft(5), oy: m.rowTop(57) });
		expect(g.origin('corner')).toEqual({ ox: m.colLeft(3), oy: m.rowTop(49) });
		const cells = visibleCells(m, { scrollLeft: 0, scrollTop: 0, width: 500, height: 300 }, freeze);
		expect(cells.frozenRows).toEqual([49, 50, 51, 52, 53]);
		expect(cells.frozenCols).toEqual([3, 4]);
		expect(cells.rows[0]).toBe(54);
		expect(cells.cols[0]).toBe(5);
		expect(scrollToReveal(g, 54, 5)).toEqual({ left: 0, top: 0 });
	});

	it('moves a start back so that a row and column can still scroll', () => {
		expect(freezeFrom(5, 2, { row: 1_048_575, col: 16_383 })).toEqual({
			rows: 5,
			cols: 2,
			start: { row: 1_048_570, col: 16_381 },
		});
		expect(freezeFrom(5, 0, { row: 1_048_571, col: 9 })).toEqual({
			rows: 5,
			cols: 0,
			start: { row: 1_048_570, col: 0 },
		});
	});

	it('sends Ctrl+Home to the first scrolling cell', () => {
		const sheet = createWorksheet('S', 1);
		sheet.view.freeze = freeze;
		expect(navigate(sheet, { row: 80, col: 9 }, 'ctrlHome')).toEqual({ row: 54, col: 5 });
	});
});
