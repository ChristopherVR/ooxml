// @vitest-environment jsdom
// A right-to-left sheet in the grid: painting, pointer, keyboard and popups follow the screen,
// while the cells and anchors of the model stay as they are.
import {
	createWorkbook,
	getValue,
	putCell,
	type ImageObject,
	type Worksheet,
} from 'ooxml-core/xlsx';
import { afterEach, describe, expect, it } from 'vitest';
import type { GridView } from './grid-view';
import { mountGrid } from './index';
import { createTestContext, type TestContext } from './test-context';

const WIDTH = 800;
let dispose: (() => void) | undefined;
afterEach(() => {
	dispose?.();
	dispose = undefined;
	document.body.replaceChildren();
});

function mount(setUp: (sheet: Worksheet) => void = () => {}) {
	const wb = createWorkbook();
	const sheet = wb.sheets[0]!;
	sheet.view.rightToLeft = true;
	setUp(sheet);
	const ctx = createTestContext(wb);
	const container = document.createElement('div');
	ctx.root.append(container);
	dispose = mountGrid(ctx, container);
	const { view } = ctx.grid() as unknown as { view: GridView };
	view.paint();
	return { ctx, sheet, view };
}

const active = (ctx: TestContext) => ctx.selection.get().active;
const left = (node: Element | null | undefined) => parseFloat((node as HTMLElement).style.left);
const pointer = (type: string, x: number, y: number) =>
	new MouseEvent(type, { clientX: x, clientY: y, button: 0, bubbles: true, cancelable: true });
/** Presses, moves and releases at view positions; the view is at the page's origin in jsdom. */
const drag = (view: GridView, on: Element, from: [number, number], to: [number, number]) => {
	on.dispatchEvent(pointer('pointerdown', ...from));
	view.view.dispatchEvent(pointer('pointermove', ...to));
	view.view.dispatchEvent(pointer('pointerup', ...to));
};
const press = (view: GridView, key: string, init: KeyboardEventInit = {}) =>
	view.root
		.querySelector('textarea')!
		.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...init }));

const picture = (col: number): ImageObject =>
	({
		kind: 'image',
		name: 'P',
		partName: 'xl/media/p.png',
		contentType: 'image/png',
		anchor: {
			from: { row: 2, col, colOffset: 0, rowOffset: 0 },
			ext: { cx: 64 * 9525, cy: 40 * 9525 },
		},
	}) as unknown as ImageObject;

describe('a right-to-left sheet in the grid', () => {
	it('puts the headings and column A at the right edge', () => {
		const { view } = mount((sheet) => putCell(sheet, 0, 0, { value: 'first' }));
		const { geometry: g } = view;
		expect(view.root.hasAttribute('data-rtl')).toBe(true);
		expect(left(view.corner)).toBe(WIDTH - g.headerW);
		expect(left(view.rowHeaders.scroll.box)).toBe(WIDTH - g.headerW);
		expect(left(view.quads.main.box)).toBe(0);
		// Column A's cell is just before the plane's origin, which is at the headings.
		expect(left(view.quads.main.cells.nodeAt(0, 0))).toBe(-view.metrics.colWidth(0));
		expect(view.quads.main.plane.style.transform).toBe(
			`translate3d(${WIDTH - g.headerW}px, 0px, 0px)`,
		);
		expect(g.hit(WIDTH - g.headerW - 5, 100)).toMatchObject({ area: 'cell', col: 0 });
	});

	it('scrolls to later columns with the negative offsets of a right-to-left scroller', () => {
		const { view } = mount((sheet) => putCell(sheet, 0, 60, { value: 'far' }));
		view.reveal(0, 40);
		expect(view.scrollX).toBeGreaterThan(0);
		expect(view.scroller.scrollLeft).toBe(-view.scrollX);
		view.paint();
		const box = view.geometry.rangeBox({ start: { row: 0, col: 40 }, end: { row: 0, col: 40 } });
		expect(box.x).toBeGreaterThanOrEqual(0);
		expect(box.x + box.w).toBeLessThan(WIDTH);
	});

	it('keeps the frozen columns at the headings', () => {
		const { view } = mount((sheet) => (sheet.view.freeze = { rows: 0, cols: 2 }));
		const { geometry: g } = view;
		expect(left(view.quads.left.box)).toBe(WIDTH - g.headerW - g.frozenW);
		expect(left(view.quads.main.box)).toBe(0);
		view.scrollX = 128;
		view.paint();
		expect(view.geometry.hit(WIDTH - g.headerW - 5, 100).col).toBe(0);
		expect(view.geometry.hit(WIDTH - g.headerW - g.frozenW - 5, 100).col).toBe(4);
	});

	it('turns with the sheet view and stays at the same columns', () => {
		const { ctx, sheet, view } = mount((s) => putCell(s, 0, 60, { value: 'far' }));
		view.reveal(0, 40);
		const { scrollX } = view;
		ctx.session()!.setSheetView(0, { rightToLeft: false });
		expect(view.root.hasAttribute('data-rtl')).toBe(false);
		expect(left(view.corner)).toBe(0);
		expect(view.scroller.scrollLeft).toBe(scrollX);
		// A change that names no structure, as from a collaborator, turns it back.
		sheet.view = { ...sheet.view, rightToLeft: true };
		ctx.notify({ kind: 'remote', structural: false });
		expect(view.root.hasAttribute('data-rtl')).toBe(true);
		expect(view.scroller.scrollLeft).toBe(-scrollX);
		expect(left(view.corner)).toBe(WIDTH - view.geometry.headerW);
		expect(left(view.rowHeaders.scroll.box)).toBe(WIDTH - view.geometry.headerW);
	});

	it('moves with the arrows as they point, with Tab and Home along the columns', () => {
		const { ctx, view } = mount();
		press(view, 'ArrowLeft');
		expect(active(ctx)).toEqual({ row: 0, col: 1 });
		press(view, 'ArrowLeft', { shiftKey: true });
		expect(ctx.selection.get().ranges[0]).toEqual({
			start: { row: 0, col: 1 },
			end: { row: 0, col: 2 },
		});
		press(view, 'ArrowRight');
		expect(active(ctx)).toEqual({ row: 0, col: 0 });
		press(view, 'Tab');
		expect(active(ctx)).toEqual({ row: 0, col: 1 });
		press(view, 'Home');
		expect(active(ctx)).toEqual({ row: 0, col: 0 });
	});

	it('selects, fills and resizes by what is under the pointer', () => {
		const { ctx, sheet, view } = mount((s) => putCell(s, 0, 0, { value: 7 }));
		const x = (col: number) => view.geometry.colX(col) + 30;
		const y = view.geometry.headerH + 10;
		drag(view, view.view, [x(1), y], [x(3), y + 20]);
		expect(ctx.selection.get().ranges[0]).toEqual({
			start: { row: 0, col: 1 },
			end: { row: 1, col: 3 },
		});
		drag(view, view.view, [x(0), y], [x(0), y]);
		view.paint();
		const handle = view.root.querySelector<HTMLElement>('.xg-q [data-handle="fill"]')!;
		// The handle is at the bottom left corner of A1.
		expect(left(handle)).toBe(-view.metrics.colWidth(0) - 3);
		drag(view, handle, [x(0), y], [x(2), y]);
		expect(getValue(sheet, 0, 2)).toBe(7);
		// The border at the left of column A makes it wider when it is dragged to the left.
		const border = view.geometry.colX(0);
		const width = view.metrics.colWidth(0);
		drag(view, view.view, [border, 5], [border - 36, 5]);
		expect(view.metrics.colWidth(0)).toBe(width + 36);
	});

	it('moves a picture with the pointer and keeps it out of the headings', () => {
		const { ctx, sheet, view } = mount((s) => s.drawings.push(picture(2)));
		const node = view.root.querySelector<HTMLElement>('.xg-obj')!;
		expect(left(node)).toBe(-192);
		const move = (by: number) => {
			node.dispatchEvent(pointer('pointerdown', 400, 100));
			node.dispatchEvent(pointer('pointermove', 400 + by, 100));
			node.dispatchEvent(pointer('pointerup', 400 + by, 100));
		};
		move(-64);
		expect(sheet.drawings[0]!.anchor.from).toMatchObject({ row: 2, col: 3, colOffset: 0 });
		press(view, 'ArrowRight');
		expect(sheet.drawings[0]!.anchor.from).toMatchObject({ col: 2, colOffset: 60 * 9525 });
		move(900);
		expect(sheet.drawings[0]!.anchor.from).toMatchObject({ col: 0, colOffset: 0 });
		expect(ctx.selection.get().drawing).toBe(0);
	});

	it('puts filter buttons and the list arrow at the trailing side of their cells', () => {
		const at = { start: { row: 0, col: 1 }, end: { row: 3, col: 2 } };
		const { ctx, view } = mount((sheet) => {
			sheet.autoFilter = { range: at };
			sheet.dataValidations.push({
				ranges: [{ start: { row: 5, col: 1 }, end: { row: 5, col: 1 } }],
				type: 'list',
				formula1: '"a,b"',
			} as never);
		});
		const buttons = [...view.root.querySelectorAll('.xg-fb')];
		expect(buttons.map(left)).toEqual([1, 2].map((col) => view.geometry.colX(col) + 1));
		ctx.selection.set({ active: { row: 5, col: 1 } });
		view.paint();
		const arrow = view.root.querySelector<HTMLElement>('.xg-dd')!;
		expect(arrow.hidden).toBe(false);
		expect(left(arrow) + parseFloat(arrow.style.width)).toBe(view.geometry.colX(1) - 1);
	});

	it('edits over the cell and grows to the left', () => {
		const { ctx, view } = mount();
		ctx.selection.set({ active: { row: 1, col: 1 } });
		const grid = ctx.grid()!;
		grid.beginEdit?.();
		const host = view.root.querySelector<HTMLElement>('.xg-editor-host')!;
		const end = view.geometry.colX(1) + view.metrics.colWidth(1);
		expect(left(host) + parseFloat(host.style.width)).toBe(end + 1);
	});

	it('puts the active cell for magnifiers over the painted one beside the scroll bar', () => {
		const { ctx, view } = mount();
		// The vertical scroll bar of a right-to-left sheet is at the left, before the cells.
		Object.defineProperty(view.scroller, 'offsetWidth', { value: WIDTH + 15 });
		Object.defineProperty(view.scroller, 'clientWidth', { value: WIDTH });
		ctx.selection.set({ active: { row: 1, col: 1 } });
		view.paint();
		const id = view.root.querySelector('textarea')!.getAttribute('aria-activedescendant')!;
		const cell = view.root.querySelector(`#${id}`);
		expect(left(cell)).toBe(view.geometry.colX(1) + 15);
	});

	it('reads the cells to assistive technology in the order of the columns', () => {
		const { view } = mount((sheet) => {
			putCell(sheet, 0, 0, { value: 'one' });
			putCell(sheet, 0, 1, { value: 'two' });
		});
		view.paint();
		const row = view.root.querySelector('[role="row"][aria-rowindex="1"]');
		const cells = [...(row?.querySelectorAll('[role="gridcell"]') ?? [])];
		expect(cells.map((cell) => cell.getAttribute('aria-colindex')).slice(0, 2)).toEqual(['1', '2']);
	});
});
