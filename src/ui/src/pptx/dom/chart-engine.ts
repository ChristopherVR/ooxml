/**
 * The DOM renderer's chart engine (the chart view model, its SVG projection, on-canvas chart
 * editing and the 3D chart scene), loaded when a deck has a chart or a chart is drawn.
 *
 * Element renderers are synchronous, so a viewer prepares the engine before it draws a deck that
 * has charts ({@link loadPptxChartEngine}, {@link hasPptxCharts}). A chart drawn before the engine
 * is in (a chart inserted, pasted or received from a collaborator) gets its positioned frame,
 * starts the load, and the viewer repaints when the engine arrives ({@link onPptxChartEngine}).
 * The state lives on `globalThis` so every published entry of `ooxml-ui/pptx` sees one engine.
 */
import type { PptxElement } from 'ooxml-core/pptx';

import { getContainerStyle } from '../render/element-style';
import { createEl } from './dom';
import type { ElementRenderer } from './types';

/** What the engine module exports. */
export type PptxChartEngine = typeof import('./chart-engine-entry');

interface ChartEngineState {
	engine?: PptxChartEngine;
	loading?: Promise<PptxChartEngine>;
	readonly listeners: Set<(engine: PptxChartEngine) => void>;
}

const STATE = Symbol.for('ooxml-ui.pptx.chart-engine');

function state(): ChartEngineState {
	const scope = globalThis as typeof globalThis & { [STATE]?: ChartEngineState };
	scope[STATE] ??= { listeners: new Set() };
	return scope[STATE];
}

/** The chart engine when it has loaded, else `undefined`. */
export function pptxChartEngine(): PptxChartEngine | undefined {
	return state().engine;
}

/**
 * Load the chart engine (once). Listeners registered with {@link onPptxChartEngine} run when it
 * arrives. A failed load is retried by the next call.
 */
export function loadPptxChartEngine(): Promise<PptxChartEngine> {
	const current = state();
	if (current.engine) return Promise.resolve(current.engine);
	current.loading ??= import('./chart-engine-entry').then(
		(engine) => {
			current.engine = engine;
			current.loading = undefined;
			for (const listener of [...current.listeners]) listener(engine);
			return engine;
		},
		(error: unknown) => {
			current.loading = undefined;
			throw error;
		},
	);
	return current.loading;
}

/** Calls `listener` when the engine loads (not when it has already). Returns the removal. */
export function onPptxChartEngine(listener: (engine: PptxChartEngine) => void): () => void {
	const { listeners } = state();
	listeners.add(listener);
	return () => {
		listeners.delete(listener);
	};
}

/** Whether any of `elements` (groups included) is a chart. */
export function hasPptxCharts(elements: Iterable<PptxElement> | undefined): boolean {
	if (!elements) return false;
	for (const element of elements) {
		if (element.type === 'chart') return true;
		if (element.type === 'group' && hasPptxCharts(element.children)) return true;
	}
	return false;
}

/**
 * Whether a deck's slides (and the layout and master elements drawn with them) have a chart.
 */
export function deckHasPptxCharts(
	slides: Iterable<{ elements?: PptxElement[] | undefined }>,
	templates?: Iterable<readonly PptxElement[] | undefined>,
): boolean {
	for (const slide of slides) if (hasPptxCharts(slide.elements)) return true;
	for (const elements of templates ?? []) if (hasPptxCharts(elements)) return true;
	return false;
}

/**
 * The `chart` renderer that draws through the engine once it has loaded. Before then it draws
 * the chart's positioned frame and starts the load; the viewer repaints when it arrives.
 */
export const renderLazyChartElement: ElementRenderer = (element, zIndex, context) => {
	const engine = pptxChartEngine();
	if (engine) return engine.renderChartElement(element, zIndex, context);
	if (element.type !== 'chart') return null;
	loadPptxChartEngine().catch(() => undefined);
	const frame = createEl(
		context.document,
		'div',
		'pptxv-element pptxv-chart',
		getContainerStyle(element, zIndex),
	);
	frame.dataset.elementId = element.id;
	frame.dataset.chartPending = 'true';
	return frame;
};
