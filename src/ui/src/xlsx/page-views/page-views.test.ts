// @vitest-environment jsdom
import {
	createEditSession,
	createGridMetrics,
	createWorkbook,
	type EditSession,
	getCell,
	pageBreakPreview,
	pageViewCellRect,
	pageViewLayout,
	pictureAnchorAt,
	putCell,
	type Workbook,
} from 'ooxml-core/xlsx';
import { embeddableOfficePackageFormat } from 'ooxml-core/opc';
import { bindWorkbookSession, type WorkbookCollabHost } from 'ooxml-core/xlsx/collab';
import { columnHeaderHeight } from 'ooxml-core/xlsx/ui';
import { afterEach, describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';
import { applyAccessibilityOptions } from '../../chrome/accessibility-preferences';
import { mountGrid } from '../grid/index';
import { createTestContext } from '../grid/test-context';
import { setViewMode } from '../commands/view';
import { mountPageViews } from './index';
import { tiffTestPicture } from '../../tiff-picture.fixtures';

let dispose: (() => void)[] = [];
afterEach(() => {
	for (const fn of dispose) fn();
	dispose = [];
	document.body.replaceChildren();
});
const frame = () => new Promise((resolve) => setTimeout(resolve, 60));

function filled(): Workbook {
	const wb = createWorkbook();
	for (let r = 0; r < 12; r++) putCell(wb.sheets[0]!, r, 0, { value: r + 1 });
	return wb;
}

it('marks the row and the column of the active cell on its page when Focus Cell is on', async () => {
	const { ctx } = setup(filled());
	setViewMode(ctx, 'pageLayout');
	await frame();
	const bands = () => [...ctx.root.querySelectorAll<HTMLElement>('.xpl-focus-band')];
	ctx.selection.set({ ranges: [{ start: { row: 2, col: 0 }, end: { row: 2, col: 0 } }] });
	expect(bands()).toHaveLength(0);
	applyAccessibilityOptions({ focusCell: true }, ['focusCell']);
	try {
		ctx.selection.set({ ranges: [{ start: { row: 3, col: 0 }, end: { row: 3, col: 0 } }] });
		const [row, column] = bands();
		const cell = ctx.root.querySelector<HTMLElement>('.xpl-active')!.style;
		expect([row!.style.top, row!.style.height]).toEqual([cell.top, cell.height]);
		expect([column!.style.left, column!.style.width]).toEqual([cell.left, cell.width]);
		expect(Number.parseFloat(row!.style.width)).toBeGreaterThan(Number.parseFloat(cell.width));
		expect(row!.style.clipPath).toContain('polygon');
	} finally {
		applyAccessibilityOptions({ focusCell: false }, ['focusCell']);
	}
});

function setup(wb: Workbook) {
	const ctx = createTestContext(wb);
	const host = document.createElement('div');
	ctx.root.append(host);
	dispose.push(mountGrid(ctx, host));
	const views = mountPageViews(ctx, host, () => 'Book1.xlsx');
	dispose.push(() => views.destroy());
	return { ctx, host };
}

/** Shares the workbook of `session` in a room, and returns the session of a colleague in it. */
function share(session: EditSession): EditSession {
	const join = (doc: Y.Doc, edit: EditSession) => {
		const host = {
			doc,
			synced: true,
			canWrite: () => true,
			on: () => () => undefined,
			updatePresence: () => undefined,
			peers: () => [],
		} as unknown as WorkbookCollabHost;
		const room = bindWorkbookSession(host, edit);
		dispose.push(() => room.dispose());
	};
	const [mine, theirs] = [new Y.Doc(), new Y.Doc()];
	join(mine, session);
	Y.applyUpdate(theirs, Y.encodeStateAsUpdate(mine));
	const colleague = createEditSession(createWorkbook());
	join(theirs, colleague);
	for (const [from, to] of [
		[mine, theirs],
		[theirs, mine],
	] as const)
		from.on('update', (update: Uint8Array, origin: unknown) => {
			if (origin !== 'network') Y.applyUpdate(to, update, 'network');
		});
	return colleague;
}

const pointer = (target: Element, type: string, x: number, y: number, init: object = {}) =>
	target.dispatchEvent(
		new MouseEvent(type, {
			bubbles: true,
			cancelable: true,
			clientX: x,
			clientY: y,
			button: 0,
			...init,
		}),
	);

describe('Page Layout view', () => {
	it('shows pages with header and footer placeholders and hides the grid', async () => {
		const wb = filled();
		const { ctx, host } = setup(wb);
		expect(host.dataset.view).toBe('normal');
		setViewMode(ctx, 'pageLayout');
		await frame();
		expect(host.dataset.view).toBe('pageLayout');
		expect(wb.sheets[0]!.view.mode).toBe('pageLayout');
		const pages = ctx.root.querySelectorAll('.xpl-page');
		expect(pages).toHaveLength(1);
		expect(ctx.root.querySelector('.xpl-header .xpl-placeholder')!.textContent).toBe('Add header');
		expect(ctx.root.querySelector('.xpl-footer .xpl-placeholder')!.textContent).toBe('Add footer');
		expect(ctx.root.querySelector('.xpl-inner')!.textContent).toContain('12');
		expect(ctx.root.querySelector('.xpl-colhdr')!.textContent).toBe('A');
		setViewMode(ctx, undefined);
		await frame();
		expect(host.dataset.view).toBe('normal');
		expect(ctx.root.querySelector<HTMLElement>('.xpl-root')!.hidden).toBe(true);
	});

	it('shows a TIFF header picture from a PNG of it once that is ready', async () => {
		const wb = filled();
		const sheet = wb.sheets[0]!;
		(wb as { source?: unknown }).source = {
			parts: new Map([['xl/media/image1.tif', tiffTestPicture()]]),
		};
		sheet.pageSetup = { ...sheet.pageSetup, header: '&L&G' };
		sheet.headerFooterImages = {
			LH: { partName: 'xl/media/image1.tif', contentType: 'image/tiff', widthPt: 30, heightPt: 15 },
		};
		const { ctx } = setup(wb);
		setViewMode(ctx, 'pageLayout');
		await frame();
		const picture = () => ctx.root.querySelector<HTMLImageElement>('.xpl-header img');
		await vi.waitFor(() =>
			expect(picture()?.getAttribute('src')).toMatch(/^data:image\/png;base64,iVBORw0KGgo/u),
		);
		expect(picture()!.style.width).toBe('40px');
	});

	it('edits a header, saves it to the page setup and renders the field codes', async () => {
		const wb = filled();
		const { ctx } = setup(wb);
		setViewMode(ctx, 'pageLayout');
		await frame();
		const page = pageViewLayout(wb, 0).pages[0]!;
		const root = ctx.root.querySelector('.xpl-root')!;
		pointer(
			root,
			'pointerdown',
			page.header.x + page.header.width / 2 + 24,
			page.header.y + 24 + 3,
		);
		const inputs = ctx.root.querySelectorAll<HTMLInputElement>('.xpl-band-input');
		expect(inputs).toHaveLength(3);
		inputs[1]!.value = 'Page &P of &N';
		inputs[0]!.value = '&A';
		inputs[1]!.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
		expect(wb.sheets[0]!.pageSetup?.header).toBe('&L&A&CPage &P of &N');
		await frame();
		const text = [...ctx.root.querySelectorAll('.xpl-header .xpl-section')].map(
			(n) => n.textContent,
		);
		expect(text).toEqual(['Sheet1', 'Page 1 of 1', '']);
		ctx.session()!.undo();
		await frame();
		expect(ctx.root.querySelector('.xpl-header .xpl-placeholder')).not.toBeNull();
	});

	it('selects and edits a cell, and shows Click to add data on an empty sheet', async () => {
		const wb = filled();
		const { ctx } = setup(wb);
		setViewMode(ctx, 'pageLayout');
		await frame();
		const layout = pageViewLayout(wb, 0);
		const metrics = createGridMetrics(wb.sheets[0]!, { zoom: 100 });
		const rect = pageViewCellRect(layout, metrics, 1, 2, 0)!;
		const root = ctx.root.querySelector('.xpl-root')!;
		pointer(root, 'pointerdown', rect.x + 24 + 3, rect.y + 24 + 3);
		expect(ctx.selection.get().active).toEqual({ row: 2, col: 0 });
		pointer(root, 'dblclick', rect.x + 24 + 3, rect.y + 24 + 3);
		const input = ctx.root.querySelector<HTMLInputElement>('.xpl-edit')!;
		expect(input.value).toBe('3');
		input.value = '42';
		input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
		expect(wb.sheets[0]!.rows.get(2)?.get(0)?.value).toBe(42);
		expect(ctx.selection.get().active).toEqual({ row: 3, col: 0 });

		const empty = setup(createWorkbook());
		setViewMode(empty.ctx, 'pageLayout');
		await frame();
		expect(empty.ctx.root.querySelector('.xpl-blank')!.textContent).toBe('Click to add data');
	});

	it('shows a right-to-left sheet from the right and moves as the arrows point', async () => {
		const wb = filled();
		wb.sheets[0]!.view.rightToLeft = true;
		const { ctx } = setup(wb);
		setViewMode(ctx, 'pageLayout');
		await frame();
		const root = ctx.root.querySelector<HTMLElement>('.xpl-root')!;
		root.scrollTo = () => undefined;
		expect(root.hasAttribute('data-rtl')).toBe(true);
		const [a, b] = [...ctx.root.querySelectorAll<HTMLElement>('.xpl-colhdr')];
		expect([a!.textContent, b!.textContent]).toEqual(['A', 'B']);
		expect(parseFloat(a!.style.left)).toBeGreaterThan(parseFloat(b!.style.left));
		const row = ctx.root.querySelector<HTMLElement>('.xpl-rowhdr')!;
		expect(parseFloat(row.style.left)).toBeGreaterThan(parseFloat(a!.style.left));
		const layout = pageViewLayout(wb, 0);
		const metrics = createGridMetrics(wb.sheets[0]!, { zoom: 100 });
		const rect = pageViewCellRect(layout, metrics, 1, 2, 1)!;
		pointer(root, 'pointerdown', rect.x + 24 + 3, rect.y + 24 + 3);
		expect(ctx.selection.get().active).toEqual({ row: 2, col: 1 });
		const key = (name: string) =>
			root.dispatchEvent(new KeyboardEvent('keydown', { key: name, bubbles: true }));
		key('ArrowLeft');
		expect(ctx.selection.get().active).toEqual({ row: 2, col: 2 });
		key('ArrowRight');
		key('ArrowRight');
		expect(ctx.selection.get().active).toEqual({ row: 2, col: 0 });
	});

	it('does not ask for data on an empty sheet of a read-only workbook', async () => {
		const { ctx } = setup(createWorkbook());
		ctx.setReadOnly(true);
		setViewMode(ctx, 'pageLayout');
		await frame();
		expect(ctx.root.querySelector('.xpl-page')).not.toBeNull();
		expect(ctx.root.querySelector('.xpl-blank')).toBeNull();
	});

	it('saves the cell or the header being edited when the view is left', async () => {
		const wb = filled();
		const { ctx } = setup(wb);
		setViewMode(ctx, 'pageLayout');
		await frame();
		const root = ctx.root.querySelector('.xpl-root')!;
		root.dispatchEvent(new KeyboardEvent('keydown', { key: 'F2', bubbles: true }));
		ctx.root.querySelector<HTMLInputElement>('.xpl-edit')!.value = '42';
		setViewMode(ctx, undefined);
		expect(getCell(wb.sheets[0]!, 0, 0)?.value).toBe(42);
		expect(ctx.root.querySelector('.xpl-edit')).toBeNull();

		setViewMode(ctx, 'pageLayout');
		await frame();
		const { header } = pageViewLayout(wb, 0).pages[0]!;
		pointer(root, 'pointerdown', header.x + header.width / 2 + 24, header.y + 24 + 3);
		ctx.root.querySelectorAll<HTMLInputElement>('.xpl-band-input')[1]!.value = 'Title';
		setViewMode(ctx, undefined);
		expect(wb.sheets[0]!.pageSetup?.header).toBe('&CTitle');
	});

	it('saves a header to its sheet when a colleague inserts or deletes one meanwhile', async () => {
		const wb = filled();
		const { ctx } = setup(wb);
		const colleague = share(ctx.session()!);
		const [own] = wb.sheets;
		const edit = async (text: string, meanwhile: () => void) => {
			await frame();
			const root = ctx.root.querySelector('.xpl-root')!;
			const { header } = pageViewLayout(wb, ctx.activeSheet()).pages[0]!;
			pointer(root, 'pointerdown', header.x + header.width / 2 + 24, header.y + 24 + 3);
			const input = ctx.root.querySelectorAll<HTMLInputElement>('.xpl-band-input')[1]!;
			input.value = text;
			meanwhile();
			input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
		};
		setViewMode(ctx, 'pageLayout');
		await edit('Title', () => {
			colleague.addSheet('New', 0);
			expect(wb.sheets.indexOf(own!)).toBe(1);
			expect(ctx.activeSheet()).toBe(1);
			expect(ctx.root.querySelectorAll('.xpl-band-input')).toHaveLength(3);
		});
		expect(own!.pageSetup?.header).toBe('&CTitle');
		expect(wb.sheets[0]!.pageSetup).toBeUndefined();

		await edit('Gone', () => colleague.deleteSheet(1));
		expect(wb.sheets.map(({ name }) => name)).toEqual(['New']);
		expect(own!.pageSetup?.header).toBe('&CTitle');
		expect(wb.sheets[0]!.pageSetup).toBeUndefined();
		expect(ctx.root.querySelector('.xpl-band-input')).toBeNull();
	});
});

describe('Page Break Preview', () => {
	it('paints the break lines and watermarks and moves a break by dragging', async () => {
		const wb = filled();
		wb.sheets[0]!.pageSetup = {
			printArea: { start: { row: 0, col: 0 }, end: { row: 11, col: 2 } },
		};
		const { ctx } = setup(wb);
		ctx.session()!.setPageBreak(0, 'row', 5);
		setViewMode(ctx, 'pageBreakPreview');
		// Page Break Preview opens at 60% as in Excel; the geometry below is measured at 100%.
		ctx.grid()!.setZoom(100);
		await frame();
		const layer = ctx.root.querySelector<HTMLElement>('.xgpb-layer')!;
		expect(layer.hidden).toBe(false);
		expect(layer.querySelectorAll('.xgpb-mark')).toHaveLength(2);
		expect(layer.querySelector('.xgpb-mark')!.textContent).toBe('Page 1');
		expect(layer.querySelectorAll('.xgpb-line.xgpb-manual')).toHaveLength(1);
		const handle = layer.querySelector<HTMLElement>('.xgpb-grab.xgpb-row:not(:first-of-type)')!;
		expect(handle).not.toBeNull();
		const metrics = createGridMetrics(wb.sheets[0]!, { zoom: 100 });
		const y = columnHeaderHeight(100) + metrics.rowTop(8) + 2;
		const handles = [...layer.querySelectorAll<HTMLElement>('.xgpb-grab.xgpb-row')];
		const line = handles.find(
			(node) =>
				Math.abs(parseFloat(node.style.top) - (columnHeaderHeight(100) + metrics.rowTop(5) - 4)) <
				1,
		)!;
		pointer(line, 'pointerdown', 100, 100);
		pointer(line, 'pointermove', 100, y);
		pointer(line, 'pointerup', 100, y);
		expect(pageBreakPreview(wb, 0).lines.filter((l) => l.axis === 'row')).toEqual([
			{ axis: 'row', before: 8, manual: true },
		]);
		ctx.session()!.undo();
		expect(pageBreakPreview(wb, 0).lines.filter((l) => l.axis === 'row')).toEqual([
			{ axis: 'row', before: 5, manual: true },
		]);
	});

	it('hides the layer in Normal view', async () => {
		const { ctx } = setup(filled());
		await frame();
		expect(ctx.root.querySelector<HTMLElement>('.xgpb-layer')!.hidden).toBe(true);
	});
});

const clipboardEvent = (type: 'copy' | 'cut' | 'paste', data: Record<string, string> = {}) => {
	const store: Record<string, string> = { ...data };
	const event = new Event(type, { bubbles: true, cancelable: true });
	Object.defineProperty(event, 'clipboardData', {
		value: {
			setData: (kind: string, value: string) => (store[kind] = value),
			getData: (kind: string) => store[kind] ?? '',
		},
	});
	return { event, store };
};

describe('Page Layout view clipboard', () => {
	it('copies, shows the marching ants, pastes and undoes through the grid clipboard', async () => {
		const wb = filled();
		const { ctx } = setup(wb);
		setViewMode(ctx, 'pageLayout');
		await frame();
		const root = ctx.root.querySelector<HTMLElement>('.xpl-root')!;
		root.scrollTo = () => undefined;
		ctx.selection.set({ ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }] });
		const copy = clipboardEvent('copy');
		root.dispatchEvent(copy.event);
		expect(copy.event.defaultPrevented).toBe(true);
		expect(copy.store['text/plain']).toMatch(/^1\s+2\s*$/);
		expect(ctx.root.querySelectorAll('.xpl-ants')).toHaveLength(1);
		ctx.selection.set({ ranges: [{ start: { row: 4, col: 2 }, end: { row: 4, col: 2 } }] });
		const paste = clipboardEvent('paste', { 'text/plain': copy.store['text/plain']! });
		root.dispatchEvent(paste.event);
		expect(getCell(wb.sheets[0]!, 5, 2)?.value).toBe(2);
		expect(getCell(wb.sheets[0]!, 4, 2)?.value).toBe(1);
		ctx.session()!.undo();
		expect(getCell(wb.sheets[0]!, 4, 2)).toBeUndefined();
	});

	it('copies on the Ctrl+C key press itself, where a native copy event may not fire', async () => {
		const wb = filled();
		const { ctx } = setup(wb);
		setViewMode(ctx, 'pageLayout');
		await frame();
		const root = ctx.root.querySelector<HTMLElement>('.xpl-root')!;
		root.scrollTo = () => undefined;
		ctx.selection.set({ ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }] });
		const key = new KeyboardEvent('keydown', {
			key: 'c',
			ctrlKey: true,
			bubbles: true,
			cancelable: true,
		});
		root.dispatchEvent(key);
		expect(key.defaultPrevented).toBe(true);
		expect(ctx.root.querySelectorAll('.xpl-ants')).toHaveLength(1);
	});

	it('cuts, clears the ants on Escape and ignores events from a cell editor inside it', async () => {
		const wb = filled();
		const { ctx } = setup(wb);
		setViewMode(ctx, 'pageLayout');
		await frame();
		const root = ctx.root.querySelector<HTMLElement>('.xpl-root')!;
		root.scrollTo = () => undefined;
		ctx.selection.set({ ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }] });
		const cut = clipboardEvent('cut');
		root.dispatchEvent(cut.event);
		expect(cut.store['text/plain']).toMatch(/^1\s*$/);
		expect(ctx.root.querySelectorAll('.xpl-ants')).toHaveLength(1);
		root.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
		expect(ctx.root.querySelectorAll('.xpl-ants')).toHaveLength(0);
		const input = doc().createElement('input');
		root.append(input);
		const inner = clipboardEvent('copy');
		input.dispatchEvent(inner.event);
		expect(inner.event.defaultPrevented).toBe(false);
	});

	it('cuts the cell, not an embedded file selected earlier in Normal view', async () => {
		const wb = filled();
		const { ctx } = setup(wb);
		const drawing = ctx.session()!.insertLocalObject(0, {
			kind: 'object',
			name: 'Report.xlsx',
			format: embeddableOfficePackageFormat('xlsx')!,
			bytes: Uint8Array.of(1),
			preview: Uint8Array.of(2),
			anchor: pictureAnchorAt({ row: 2, col: 1 }, 80, 40),
		});
		ctx.selection.set({ drawing, drawings: [drawing] });
		setViewMode(ctx, 'pageLayout');
		await frame();
		const root = ctx.root.querySelector<HTMLElement>('.xpl-root')!;
		const cut = clipboardEvent('cut');
		root.dispatchEvent(cut.event);
		expect(cut.store['text/plain']).toMatch(/^1\s*$/);
		const key = (repeat: boolean) =>
			root.dispatchEvent(
				new KeyboardEvent('keydown', { key: 'x', ctrlKey: true, repeat, cancelable: true }),
			);
		expect([key(false), key(true)]).toEqual([false, false]);
		await frame();
		expect(wb.sheets[0]!.drawings).toHaveLength(1);
	});

	it('keeps each view own zoom and the slider edits the view shown', async () => {
		const wb = filled();
		const { ctx } = setup(wb);
		const view = () => wb.sheets[0]!.view;
		ctx.grid()!.setZoom(120);
		expect(view().zoom).toBe(120);
		setViewMode(ctx, 'pageLayout');
		await frame();
		expect(ctx.grid()!.zoom()).toBe(100);
		ctx.grid()!.setZoom(150);
		expect(view().otherZooms).toEqual({ normal: 120 });
		setViewMode(ctx, 'pageBreakPreview');
		expect(ctx.grid()!.zoom()).toBe(60);
		setViewMode(ctx, undefined);
		expect(ctx.grid()!.zoom()).toBe(120);
		setViewMode(ctx, 'pageLayout');
		expect(ctx.grid()!.zoom()).toBe(150);
		// Zoom and view switches are not undo steps, as in Excel.
		expect(ctx.session()!.canUndo()).toBe(false);
		expect(ctx.grid()!.zoom()).toBe(150);
	});
});
const doc = () => document;
