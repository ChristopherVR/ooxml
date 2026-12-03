// @vitest-environment jsdom
import { createWorkbook, putCell } from 'ooxml-core/xlsx';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { mountGrid } from './index';
import { GridView } from './grid-view';
import { createTestContext } from './test-context';

let dispose: (() => void) | undefined;
afterEach(() => {
	dispose?.();
	dispose = undefined;
	document.body.replaceChildren();
});

const frame = () => new Promise((resolve) => setTimeout(resolve, 60));

describe('switching between a frozen and a split window', () => {
	it('moves the painted planes without rebuilding an unchanged visible window', () => {
		const wb = createWorkbook();
		const ws = wb.sheets[0]!;
		putCell(ws, 0, 0, { value: 'Visible' });
		putCell(ws, 100, 0, { value: 'Later' });
		const ctx = createTestContext(wb);
		const container = document.createElement('div');
		ctx.root.append(container);
		const view = new GridView(ctx, container);
		dispose = () => view.destroy();
		const { cells, lines, overlay, plane } = view.quads.main;
		const paints = [cells, lines, overlay, view.rowHeaders.scroll.layer].map((layer) =>
			vi.spyOn(layer, 'render'),
		);
		try {
			const visible = view.visible;
			const node = cells.nodeAt(0, 0);
			expect(node?.textContent).toContain('Visible');
			view.scroller.scrollTop = 1;
			view.paint();
			expect(view.visible).toBe(visible);
			expect(cells.nodeAt(0, 0)).toBe(node);
			expect(plane.style.transform).toBe('translate3d(0px, -1px, 0px)');
			expect(view.rowHeaders.scroll.layer.element.style.transform).toBe(
				'translate3d(0px, -1px, 0px)',
			);
			for (const paint of paints) expect(paint).not.toHaveBeenCalled();

			view.scroller.scrollTop = view.metrics.rowTop(100);
			view.paint();
			expect(cells.nodeAt(100, 0)?.textContent).toContain('Later');
			for (const paint of paints) expect(paint).toHaveBeenCalledTimes(1);
		} finally {
			for (const paint of paints) paint.mockRestore();
		}
	});

	it('moves a split plane on a one-pixel scroll even when its visible cells stay the same', () => {
		const wb = createWorkbook();
		const ws = wb.sheets[0]!;
		putCell(ws, 0, 0, { value: 'Top left' });
		ws.view.split = { x: 1500, y: 615 };
		const ctx = createTestContext(wb);
		const container = document.createElement('div');
		ctx.root.append(container);
		const view = new GridView(ctx, container);
		dispose = () => view.destroy();
		const visible = view.visible;
		const { plane } = view.quads.corner;
		const { headerW, headerH } = view.geometry;
		view.view.dispatchEvent(
			new WheelEvent('wheel', { clientX: headerW + 1, clientY: headerH + 1, deltaY: 1 }),
		);
		view.paint();
		expect(view.visible).toBe(visible);
		expect(plane.style.transform).toBe('translate3d(0px, -1px, 0px)');
	});

	it('keeps the scrolling pane where it was', async () => {
		const wb = createWorkbook();
		const ws = wb.sheets[0]!;
		for (let r = 0; r < 200; r++) putCell(ws, r, 0, { value: `r${r}` });
		ws.view.freeze = { rows: 1, cols: 1 };
		const ctx = createTestContext(wb);
		const container = document.createElement('div');
		ctx.root.append(container);
		dispose = mountGrid(ctx, container);
		const scroller = ctx.root.querySelector<HTMLElement>('.xg-scroller')!;
		const fire = async () => {
			scroller.dispatchEvent(new Event('scroll'));
			await frame();
		};
		scroller.scrollTop = 200;
		await fire();
		// Frozen scroll is relative to the frozen row (20 px): the pane's top is at 220.
		delete ws.view.freeze;
		ws.view.split = { x: 1500, y: 600 };
		await fire();
		// The grid repositions on its next frame; a loaded runner can take longer than one wait.
		await vi.waitFor(() => expect(scroller.scrollTop).toBe(220), { timeout: 2000 });
		// And back: the scroll becomes relative to the frozen edge again.
		delete ws.view.split;
		ws.view.freeze = { rows: 1, cols: 1 };
		await fire();
		await vi.waitFor(() => expect(scroller.scrollTop).toBe(200), { timeout: 2000 });
	});

	it('writes the scrolled first cells into the sheet view', async () => {
		const wb = createWorkbook();
		const ws = wb.sheets[0]!;
		ws.view.split = { x: 1500, y: 600 };
		const ctx = createTestContext(wb);
		const container = document.createElement('div');
		ctx.root.append(container);
		dispose = mountGrid(ctx, container);
		const scroller = ctx.root.querySelector<HTMLElement>('.xg-scroller')!;
		scroller.scrollTop = 200;
		scroller.dispatchEvent(new Event('scroll'));
		await frame();
		expect(ws.view.topLeft).toEqual({ row: 10, col: 0 });
		expect(ws.view.split?.topLeft).toEqual({ row: 0, col: 0 });
	});
});
