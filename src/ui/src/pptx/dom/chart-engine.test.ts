// @vitest-environment happy-dom
import type { PptxElement } from 'ooxml-core/pptx';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { createTranslator } from '../i18n/translator';
import {
	deckHasPptxCharts,
	hasPptxCharts,
	loadPptxChartEngine,
	onPptxChartEngine,
	pptxChartEngine,
	renderLazyChartElement,
} from './chart-engine';
import { createLazyChartRegistry } from './elements';
import type { ElementRenderContext } from './types';

const STATE = Symbol.for('ooxml-ui.pptx.chart-engine');
type Scope = typeof globalThis & { [STATE]?: unknown };
let saved: unknown;

// The engine state is shared through `globalThis`; each test starts without a loaded engine and
// the state another file left is put back afterwards.
beforeEach(() => {
	saved = (globalThis as Scope)[STATE];
	delete (globalThis as Scope)[STATE];
});
afterEach(() => {
	if (saved === undefined) delete (globalThis as Scope)[STATE];
	else (globalThis as Scope)[STATE] = saved;
});

function context(): ElementRenderContext {
	const registry = createLazyChartRegistry();
	const result: ElementRenderContext = {
		document,
		slide: { id: 'slide-1', rId: 'rId1', slideNumber: 1, elements: [] },
		canvasSize: { width: 1280, height: 720 },
		scale: 1,
		mediaDataUrls: new Map<string, string>(),
		t: createTranslator(),
		smartArt3D: false,
		surfaceChart3D: false,
		barChart3D: false,
		lineChart3D: false,
		areaChart3D: false,
		pieChart3D: false,
		presenting: false,
		registry,
		renderElement(element, zIndex) {
			return registry.resolve(element.type)(element, zIndex, result);
		},
	};
	return result;
}

const chart: PptxElement = {
	type: 'chart',
	id: 'el-chart',
	x: 40,
	y: 50,
	width: 400,
	height: 300,
	chartData: {
		chartType: 'bar',
		categories: ['Q1', 'Q2'],
		series: [{ name: 'North', values: [10, 20] }],
	},
};
const shape = { type: 'shape', id: 'el-shape', x: 0, y: 0, width: 10, height: 10 } as PptxElement;
const group = (children: PptxElement[]) =>
	({ type: 'group', id: 'el-group', x: 0, y: 0, width: 10, height: 10, children }) as PptxElement;

describe('pptx chart engine', () => {
	it('finds a chart on a slide, in a group or on a layout', () => {
		expect(hasPptxCharts([shape])).toBe(false);
		expect(hasPptxCharts([group([shape, group([chart])])])).toBe(true);
		expect(deckHasPptxCharts([{ elements: [shape] }, {}])).toBe(false);
		expect(deckHasPptxCharts([{ elements: [shape] }], [undefined, [chart]])).toBe(true);
	});

	it('draws a pending frame, loads the engine and draws the chart once it is in', async () => {
		const listener = vi.fn();
		const unsubscribe = onPptxChartEngine(listener);
		const frame = renderLazyChartElement(chart, 3, context());
		expect(frame?.dataset.chartPending).toBe('true');
		expect(frame?.dataset.elementId).toBe('el-chart');
		expect(frame?.querySelector('svg')).toBeNull();

		const engine = await loadPptxChartEngine();
		expect(listener).toHaveBeenCalledWith(engine);
		expect(pptxChartEngine()).toBe(engine);
		unsubscribe();

		const drawn = renderLazyChartElement(chart, 3, context());
		expect(drawn?.dataset.chartPending).toBeUndefined();
		expect(drawn?.querySelector('svg')).not.toBeNull();
	});

	it('draws nothing for an element that is not a chart', () => {
		expect(renderLazyChartElement(shape, 0, context())).toBeNull();
	});
});
