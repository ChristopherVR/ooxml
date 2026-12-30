import { afterEach, expect, it, vi } from 'vitest';
import { createEditSession, createWorkbook } from 'ooxml-core/xlsx';
import { createTestContext } from './test-context';
import { GridView } from './grid-view';
import { drawingKeyDown } from './drawing-keys';
import { DrawingLayer } from './drawings';
import { loadChartPainter } from './chart-painter';
import { PNG_SIGNATURE, tiffTestPicture } from '../../tiff-picture.fixtures';

afterEach(() => document.body.replaceChildren());
it.each(['pointercancel', 'lostpointercapture', 'Escape'])(
	'restores a drawing without editing its anchor on %s',
	(reason) => {
		const wb = createWorkbook();
		const anchor = {
			from: { row: 0, col: 0, rowOffset: 0, colOffset: 0 },
			ext: { cx: 952500, cy: 476250 },
		};
		wb.sheets[0]!.drawings.push({ kind: 'unsupported', anchor, description: 'test shape' });
		const ctx = createTestContext(wb);
		const container = document.createElement('div');
		ctx.root.append(container);
		const view = new GridView(ctx, container);
		const layer = new DrawingLayer(view);
		layer.render();
		const node = container.querySelector<HTMLElement>('.xg-obj')!;
		const left = node.style.left;
		const pointer = (type: string, x: number) =>
			node.dispatchEvent(
				new PointerEvent(type, { pointerId: 1, button: 0, clientX: x, clientY: 20, bubbles: true }),
			);
		pointer('pointerdown', 20);
		pointer('pointermove', 60);
		expect(node.style.left).not.toBe(left);
		if (reason === 'Escape')
			document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape' }));
		else pointer(reason, 60);
		pointer('pointerup', 60);
		expect(node.style.left).toBe(left);
		expect(ctx.workbook()!.sheets[0]!.drawings[0]!.anchor).toEqual(anchor);
		layer.destroy();
		view.destroy();
	},
);

it('does not move, nudge or delete a drawing on a protected sheet', () => {
	const wb = createWorkbook();
	const anchor = {
		from: { row: 0, col: 0, rowOffset: 0, colOffset: 0 },
		ext: { cx: 952500, cy: 476250 },
	};
	const [sheet] = wb.sheets;
	sheet!.drawings.push({ kind: 'unsupported', anchor, description: 'test shape' });
	sheet!.protection = { sheet: true };
	const ctx = createTestContext(wb);
	const container = document.createElement('div');
	ctx.root.append(container);
	const view = new GridView(ctx, container);
	const layer = new DrawingLayer(view);
	layer.render();
	const node = container.querySelector<HTMLElement>('.xg-obj')!;
	const drag = () => {
		for (const [type, x] of [
			['pointerdown', 20],
			['pointermove', 60],
			['pointerup', 60],
		] as const)
			node.dispatchEvent(
				new PointerEvent(type, { pointerId: 1, button: 0, clientX: x, clientY: 20, bubbles: true }),
			);
	};
	drag();
	layer.render();
	layer.nudge(4, 0);
	drawingKeyDown(ctx, layer, new KeyboardEvent('keydown', { key: 'Delete' }));
	expect(ctx.workbook()!.sheets[0]!.drawings).toHaveLength(1);
	expect(ctx.workbook()!.sheets[0]!.drawings[0]!.anchor).toEqual(anchor);
	sheet!.protection.allow = ['objects'];
	drag();
	expect(ctx.workbook()!.sheets[0]!.drawings[0]!.anchor).not.toEqual(anchor);
	layer.destroy();
	view.destroy();
});

it('uses source crop geometry when painting an Excel picture', () => {
	const wb = createWorkbook();
	wb.sheets[0]!.drawings.push({
		kind: 'image',
		partName: 'xl/media/image1.png',
		contentType: 'image/png',
		anchor: {
			from: { row: 0, col: 0, rowOffset: 0, colOffset: 0 },
			ext: { cx: 952500, cy: 476250 },
		},
		crop: { cropLeft: 0.25, cropRight: 0.25 },
	});
	const ctx = createTestContext(wb);
	const container = document.createElement('div');
	ctx.root.append(container);
	const view = new GridView(ctx, container);
	const layer = new DrawingLayer(view);
	layer.render();
	const img = container.querySelector<HTMLImageElement>('.xg-obj img')!;
	expect(img.style.width).toBe('200px');
	expect(img.style.left).toBe('-50px');
	expect(img.parentElement?.style.overflow).toBe('hidden');
	layer.destroy();
	view.destroy();
});

it('shows an SVG picture from an opaque-origin data URL, never a blob of this origin', () => {
	const wb = createWorkbook();
	const svg = new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg"/>');
	(wb as { source?: unknown }).source = { parts: new Map([['xl/media/image1.svg', svg]]) };
	wb.sheets[0]!.drawings.push({
		kind: 'image',
		partName: 'xl/media/image1.svg',
		contentType: 'image/svg+xml',
		anchor: {
			from: { row: 0, col: 0, rowOffset: 0, colOffset: 0 },
			ext: { cx: 952500, cy: 476250 },
		},
	});
	const ctx = createTestContext(wb);
	const container = document.createElement('div');
	ctx.root.append(container);
	const view = new GridView(ctx, container);
	const layer = new DrawingLayer(view);
	layer.render();
	const img = container.querySelector<HTMLImageElement>('.xg-obj img')!;
	expect(img.getAttribute('src')?.startsWith('data:image/svg+xml;base64,')).toBe(true);
	layer.destroy();
	view.destroy();
});

it('shows a TIFF picture from a PNG of it, and keeps the TIFF in the file', async () => {
	const blobs: Blob[] = [];
	vi.spyOn(URL, 'createObjectURL').mockImplementation((blob) => {
		blobs.push(blob as Blob);
		return `blob:picture-${blobs.length}`;
	});
	vi.spyOn(URL, 'revokeObjectURL').mockImplementation(() => undefined);
	const wb = createWorkbook();
	const tiff = tiffTestPicture();
	const parts = new Map([['xl/media/image1.tif', tiff]]);
	(wb as { source?: unknown }).source = { parts };
	wb.sheets[0]!.drawings.push({
		kind: 'image',
		partName: 'xl/media/image1.tif',
		contentType: 'image/tiff',
		anchor: {
			from: { row: 0, col: 0, rowOffset: 0, colOffset: 0 },
			ext: { cx: 952500, cy: 476250 },
		},
	});
	const ctx = createTestContext(wb);
	const container = document.createElement('div');
	ctx.root.append(container);
	const view = new GridView(ctx, container);
	const layer = new DrawingLayer(view);
	layer.render();
	await vi.waitFor(() =>
		expect(container.querySelector('.xg-obj img')?.getAttribute('src')).toBe('blob:picture-1'),
	);
	expect(blobs.map((blob) => blob.type)).toEqual(['image/png']);
	expect([...new Uint8Array(await blobs[0]!.arrayBuffer()).slice(0, 8)]).toEqual(PNG_SIGNATURE);
	expect(parts.get('xl/media/image1.tif')).toBe(tiff);
	layer.destroy();
	view.destroy();
	vi.restoreAllMocks();
});

it('names a chart by its alt text and offers its data to assistive technology', async () => {
	// An editor shows a workbook with a chart once the chart painter has loaded.
	await loadChartPainter();
	const wb = createWorkbook();
	wb.sheets[0]!.drawings.push({
		kind: 'chart',
		chartType: 'column',
		title: 'Sales',
		description: 'Sales doubled in the second week',
		showLegend: false,
		series: [{ name: 'Week', categories: ['One', 'Two'], values: [10, 20] }],
		anchor: {
			from: { row: 0, col: 2, rowOffset: 0, colOffset: 0 },
			ext: { cx: 2857500, cy: 1428750 },
		},
	});
	const ctx = createTestContext(wb);
	const container = document.createElement('div');
	ctx.root.append(container);
	const view = new GridView(ctx, container);
	const layer = new DrawingLayer(view);
	layer.render();
	const node = container.querySelector<HTMLElement>('.xg-chart')!;
	expect(node.getAttribute('role')).toBe('img');
	expect(node.getAttribute('aria-label')).toBe('Sales doubled in the second week');
	const describedBy = node.getAttribute('aria-describedby')!;
	expect(node.querySelector(`#${describedBy}`)?.textContent).toBe('Week: One 10; Two 20.');
	layer.destroy();
	view.destroy();
});

it('paints the shapes laid over a chart on top of the chart', async () => {
	await loadChartPainter();
	const wb = createWorkbook();
	const frame = { x: 0, y: 0, width: 914400, height: 457200 };
	wb.sheets[0]!.drawings.push({
		kind: 'chart',
		chartType: 'column',
		title: 'Sales & stock',
		showLegend: false,
		series: [{ name: 'Week', categories: ['One', 'Two'], values: [10, 20] }],
		anchor: {
			from: { row: 0, col: 2, rowOffset: 0, colOffset: 0 },
			ext: { cx: 2857500, cy: 1428750 },
		},
		userShapes: [
			{
				from: { x: 0.1, y: 0.1 },
				to: { x: 0.5, y: 0.3 },
				node: {
					kind: 'group',
					geometry: 'group',
					frame,
					childFrame: frame,
					children: [
						{
							kind: 'shape',
							geometry: 'wedgeRectCallout',
							frame,
							fill: { kind: 'solid', color: { kind: 'srgb', value: 'FFC000', transforms: [] } },
						},
					],
				},
			},
		],
	});
	const ctx = createTestContext(wb);
	const container = document.createElement('div');
	ctx.root.append(container);
	const view = new GridView(ctx, container);
	const layer = new DrawingLayer(view);
	layer.render();
	const svg = container.querySelector('.xg-chart svg')!;
	const overlay = svg.querySelector('[data-chart-user-shapes]');
	expect(overlay).not.toBeNull();
	expect(svg.namespaceURI).toBe('http://www.w3.org/2000/svg');
	expect(svg.querySelector('title')?.textContent).toBe('Sales & stock');
	expect(overlay?.namespaceURI).toBe(svg.namespaceURI);
	// Drawn after the chart's own content, so it sits on top of the bars.
	expect(svg.lastElementChild).toBe(overlay);
	expect(overlay?.querySelector('path')?.getAttribute('fill')?.toUpperCase()).toBe('#FFC000');
	layer.destroy();
	view.destroy();
});

it('paints a chart met before the chart engine as its frame, then the chart once it loads', async () => {
	// A blank workbook has not loaded the engine or the painter; a collaborator's chart can still
	// arrive. The engine registry is shared on globalThis, so the test unloads it and puts the kit
	// back; fresh modules start without the painter.
	const state = (globalThis as Record<symbol, { kit?: unknown; loading?: unknown }>)[
		Symbol.for('ooxml-core.xlsx.chartEngine.v1')
	]!;
	const { kit, loading } = state;
	state.kit = undefined;
	state.loading = undefined;
	try {
		const wb = createWorkbook();
		wb.sheets[0]!.drawings.push({
			kind: 'chart',
			chartType: 'column',
			title: 'Sales',
			showLegend: false,
			series: [{ name: 'Week', categories: ['One', 'Two'], values: [10, 20] }],
			anchor: {
				from: { row: 0, col: 2, rowOffset: 0, colOffset: 0 },
				ext: { cx: 2857500, cy: 1428750 },
			},
		});
		vi.resetModules();
		const [{ createTestContext }, { GridView }, { DrawingLayer }] = await Promise.all([
			import('./test-context'),
			import('./grid-view'),
			import('./drawings'),
		]);
		const ctx = createTestContext(wb);
		const container = document.createElement('div');
		ctx.root.append(container);
		const view = new GridView(ctx, container);
		const layer = new DrawingLayer(view);
		layer.render();
		const frame = container.querySelector<HTMLElement>('.xg-chart')!;
		expect(frame.getAttribute('aria-label')).toBe('Sales');
		expect(frame.querySelector('svg')).toBeNull();
		await vi.waitFor(() => expect(container.querySelector('.xg-chart svg')).not.toBeNull());
		layer.destroy();
		view.destroy();
	} finally {
		state.kit ??= kit;
		state.loading = loading;
	}
});

it('paints a shape met before the shape geometry as its box, then the shape once it loads', async () => {
	// A blank workbook has not loaded the geometry; a collaborator's shape can still arrive. The
	// registry is shared on globalThis, so the test unloads it and puts the kit back.
	const state = (globalThis as Record<symbol, { kit?: unknown; loading?: unknown }>)[
		Symbol.for('ooxml-core.xlsx.geometryEngine.v1')
	]!;
	const { kit, loading } = state;
	state.kit = undefined;
	state.loading = undefined;
	try {
		const wb = createWorkbook();
		createEditSession(wb).addShape(
			0,
			{ from: { row: 0, col: 0, rowOffset: 0, colOffset: 0 }, ext: { cx: 952500, cy: 952500 } },
			{ kind: 'preset', preset: 'star5', name: 'Star' },
		);
		const ctx = createTestContext(wb);
		const container = document.createElement('div');
		ctx.root.append(container);
		const view = new GridView(ctx, container);
		const layer = new DrawingLayer(view);
		layer.render();
		const outline = () => container.querySelector('.xg-obj svg path')?.getAttribute('d') ?? '';
		expect(outline()).toMatch(/^M0 0 H/);
		await vi.waitFor(() => expect(outline()).not.toMatch(/^M0 0 H/));
		expect(outline()).toMatch(/^M/);
		layer.destroy();
		view.destroy();
	} finally {
		state.kit ??= kit;
		state.loading = loading;
	}
});

it('exposes each picture once, named by its alt text or else its name', () => {
	const wb = createWorkbook();
	const anchor = {
		from: { row: 0, col: 0, rowOffset: 0, colOffset: 0 },
		ext: { cx: 952500, cy: 476250 },
	};
	const picture = {
		kind: 'image',
		partName: 'xl/media/image1.png',
		contentType: 'image/png',
		anchor,
	} as const;
	wb.sheets[0]!.drawings.push(
		{ ...picture, name: 'Picture 1', description: 'Sales picture alt' },
		// Inset fill rectangles are painted as SVG rather than as an <img>.
		{ ...picture, name: 'Picture 2', layout: { fillRect: { l: 0.1, t: 0, r: 0, b: 0 } } },
	);
	(wb as { source?: unknown }).source = {
		parts: new Map([['xl/media/image1.png', new Uint8Array([137, 80, 78, 71])]]),
	};
	const ctx = createTestContext(wb);
	const container = document.createElement('div');
	ctx.root.append(container);
	const view = new GridView(ctx, container);
	const layer = new DrawingLayer(view);
	layer.render();
	// What assistive technology sees: images not hidden and not inside another image.
	const images = [...container.querySelectorAll<HTMLElement>('[role="img"], img')]
		.filter((node) => !node.closest('[aria-hidden="true"]'))
		.filter((node) => !node.parentElement?.closest('[role="img"]'))
		.map((node) => node.getAttribute('aria-label') ?? node.getAttribute('alt'));
	expect(images).toEqual(['Sales picture alt', 'Picture 2']);
	layer.destroy();
	view.destroy();
});
