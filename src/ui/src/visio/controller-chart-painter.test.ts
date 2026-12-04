import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import type { VisioDocument, VisioShape } from 'ooxml-core/visio';
import { demoDocument } from 'ooxml-core/visio/ui';
import { gridChartWorkbook, parseChartGrid, readEmbeddedChart } from 'ooxml-core/xlsx/ui';

// The chart painter's state lives in its module: each test starts from a fresh, unloaded copy.
beforeEach(() => vi.resetModules());
afterEach(() => vi.resetModules());

const editor = async () => {
	throw new Error('not used');
};

async function withChart(): Promise<VisioDocument> {
	const document = structuredClone(demoDocument);
	const bytes = (await gridChartWorkbook(
		parseChartGrid('Month\tSales\nJan\t10\nFeb\t20'),
		'column',
		{
			title: 'Quarter one',
		},
	))!;
	const chart = (await readEmbeddedChart(bytes))!;
	const host = document.pages[0]!.shapes[0]!;
	document.pages[0]!.shapes[0] = {
		...host,
		kind: 'foreign',
		embeddedObject: { bytes, chart: chart.view },
	} as VisioShape;
	return document;
}

it('a drawing without a chart opens without loading the chart painter', async () => {
	const { ViewerController } = await import('./controller');
	const painter = await import('./chart-painter');
	const controller = new ViewerController(
		async () => structuredClone(demoDocument),
		() => {},
		editor,
	);
	await controller.load(new Uint8Array([1]));
	expect(controller.state.document).not.toBeNull();
	expect(painter.visioChartPainterReady()).toBe(false);
	controller.destroy();
});

it('a drawing with a chart loads the painter before it shows, so the chart draws at once', async () => {
	const document = await withChart();
	const { ViewerController } = await import('./controller');
	const painter = await import('./chart-painter');
	const { renderPage } = await import('./render-svg');
	const controller = new ViewerController(
		async () => document,
		() => {},
		editor,
	);
	await controller.load(new Uint8Array([1]));
	expect(painter.visioChartPainterReady()).toBe(true);
	const { svg, dispose } = renderPage(
		controller.state.document!,
		controller.state.document!.pages[0]!,
	);
	expect(svg.querySelector('[data-embedded-chart]')).not.toBeNull();
	expect(svg.querySelector('[data-chart-pending]')).toBeNull();
	expect(svg.querySelector('[data-embedded-chart] title')?.textContent).toBe('Quarter one');
	dispose();
	controller.destroy();
});
