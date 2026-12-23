// @vitest-environment jsdom
import type { TablePptxElement } from 'ooxml-core/pptx';
import { afterEach, beforeAll, expect, it, vi } from 'vitest';

import { loadOnDemand } from '../on-demand-loader';
import { applyRibbonGalleryItem, buildRibbonGallery, createTableBorderPen } from '../render';
import { registerPptxWebControls } from '../web-components';

beforeAll(async () => {
	registerPptxWebControls();
	// The ribbon button loads the tool on first use; have it ready, however busy the machine is.
	await loadOnDemand();
}, 120_000);
afterEach(() => document.body.replaceChildren());

const box = (x: number, y: number, width: number, height: number) =>
	new DOMRect(x, y, width, height);
const element: TablePptxElement = {
	id: 't1',
	type: 'table',
	x: 0,
	y: 0,
	width: 200,
	height: 80,
	tableData: {
		columnWidths: [0.5, 0.5],
		rows: [0, 1].map(() => ({ height: 40, cells: [{ text: '' }, { text: '' }] })),
	},
};

async function open() {
	document.body.innerHTML = `<div data-pptx-editor-chrome><div id="ribbon"></div><div data-pptx-viewport>
		<div aria-roledescription="slide"><div data-element-id="t1"><table><tr><td></td></tr><tr><td></td></tr></table></div></div></div></div>`;
	const root = document.querySelector<HTMLElement>('[data-pptx-editor-chrome]')!;
	const table = document.querySelector('table')!;
	table.getBoundingClientRect = () => box(100, 100, 200, 80);
	[...table.rows].forEach((row, i) => {
		row.getBoundingClientRect = () => box(100, 100 + i * 40, 200, 40);
	});
	const ctx = { element, tablePen: createTableBorderPen() };
	const gallery = document.createElement('pptx-ui-ribbon-gallery');
	gallery.descriptor = buildRibbonGallery('tableDrawTable', ctx);
	const picks: Array<{ itemId: string; action?: string }> = [];
	gallery.addEventListener('gallery-pick', (event) => picks.push((event as CustomEvent).detail));
	document.querySelector('#ribbon')!.append(gallery);
	applyRibbonGalleryItem('tableDrawTable', 'run', ctx);
	await vi.waitFor(() => expect(root.hasAttribute('data-pptx-table-tool')).toBe(true));
	const cell = document.querySelector('td')!;
	const pointer = (type: string, x: number, y: number, target: EventTarget = cell) => {
		const event = new MouseEvent(type, {
			clientX: x,
			clientY: y,
			button: 0,
			bubbles: true,
			cancelable: true,
		});
		Object.defineProperty(event, 'pointerId', { value: 7 });
		target.dispatchEvent(event);
		return event;
	};
	const escape = () =>
		window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', cancelable: true }));
	return { root, ctx, gallery, picks, pointer, escape, cell };
}

it('turns a drag over the table into one stroke and keeps it from the canvas', async () => {
	const { root, picks, pointer, cell } = await open();
	const selected = vi.fn<() => void>();
	for (const type of ['pointerdown', 'mousedown', 'click']) cell.addEventListener(type, selected);
	expect(pointer('pointerdown', 150, 100).defaultPrevented).toBe(true);
	pointer('mousedown', 150, 100);
	pointer('pointermove', 150, 140);
	expect(document.querySelector('body > svg line')?.getAttribute('y2')).toBe('140');
	pointer('pointerup', 150, 180);
	pointer('click', 150, 180);
	expect(selected).not.toHaveBeenCalled();
	expect(document.querySelector('body > svg')).toBeNull();
	expect(picks).toHaveLength(1);
	expect(JSON.parse(picks[0]!.action!)).toEqual({
		elementId: 't1',
		stroke: [0.25, 0, 0.25, 1],
		rows: [0, 0.5, 1],
		snap: [0.03, 0.075],
	});
	pointer('pointerdown', 600, 600);
	pointer('pointerup', 620, 640);
	expect(picks).toHaveLength(1);
	expect(root.getAttribute('data-pptx-table-tool')).toBe('draw');
});

it('drops the stroke on Escape, then ends the tool', async () => {
	const { root, ctx, picks, pointer, escape } = await open();
	pointer('pointerdown', 150, 100);
	escape();
	pointer('pointerup', 150, 180);
	expect(picks).toHaveLength(0);
	expect(ctx.tablePen.tool()).toBe('draw');
	escape();
	expect(ctx.tablePen.tool()).toBeNull();
	expect(root.hasAttribute('data-pptx-table-tool')).toBe(false);
	expect(pointer('pointerdown', 150, 100).defaultPrevented).toBe(false);
});

it('ends when the button leaves the page', async () => {
	const { root, ctx, gallery } = await open();
	gallery.remove();
	expect(ctx.tablePen.tool()).toBeNull();
	expect(root.hasAttribute('data-pptx-table-tool')).toBe(false);
});

it('makes a table of a rectangle dragged where no table is', async () => {
	const { picks, ctx, pointer } = await open();
	const slide = document.querySelector<HTMLElement>('[aria-roledescription="slide"]')!;
	slide.getBoundingClientRect = () => box(50, 50, 800, 450);
	pointer('pointerdown', 600, 400);
	pointer('pointermove', 500, 300);
	const outline = document.querySelector<SVGElement>('body > svg rect')!;
	expect(outline.style.display).toBe('');
	expect(outline.getAttribute('width')).toBe('100');
	// It ends beyond the slide's left edge, so the table stops there.
	pointer('pointerup', 20, 300);
	expect(picks).toHaveLength(1);
	const { action } = picks[0]!;
	expect(JSON.parse(action!)).toEqual({ rect: [0, 250, 550, 100], tables: { t1: 200 } });
	const half = { ...ctx, element: { ...element, width: 100 } };
	const result = applyRibbonGalleryItem('tableDrawTable', 'stroke', half, action);
	expect(result).toMatchObject({
		kind: 'insertElement',
		element: { type: 'table', x: 0, y: 125, width: 275, height: 50 },
	});
	expect(applyRibbonGalleryItem('tableEraser', 'stroke', half, action)).toBeNull();
});
