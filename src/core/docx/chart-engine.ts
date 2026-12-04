// Word paints a chart with the shared chart engine, which a document without a chart never
// downloads. Layout is synchronous, so the painter is loaded ahead of it: loading a document with
// a chart in a program that includes this module (`parse.ts`, through the loader registered
// below), inserting one and exporting one wait for `loadDocxChartPainter`. A chart
// that reaches layout before that (one a collaborator or a paste brought in) is drawn as its
// labelled frame while the painter loads; `onDocxChartPainter` tells the editor to lay out again.
import type { XmlElement } from '../xml/index';
import { appendSvg } from '../drawingml/svg-elements';
import type { DocxChart } from './chart-model';
import type { DocxChartPaint } from './chart-paint';
import type { TextMeasurer } from './layout/measure';
import type { DocumentModel } from './model';
import type { ThemeCatalog } from './theme-model';
import { hasDocxCharts, registerDocxChartPainterLoader } from './chart-model';
import { sharedRecord } from './shared-state';

type Painter = typeof import('./chart-paint');

/**
 * Shared by every copy of this module: the published entries (`ooxml-core/docx`, `/docx/ui`,
 * `/docx/layout`) are bundles of their own, and the painter one loads must paint in the others.
 */
const state = sharedRecord('docx.chartPainter.v1', () => ({
	painter: undefined as Painter | undefined,
	loading: undefined as Promise<Painter> | undefined,
	listeners: new Set<() => void>(),
}));

/** Loads the chart painter once; resolves when charts paint synchronously. */
export function loadDocxChartPainter(): Promise<void> {
	state.loading ??= import('./chart-paint').then((loaded) => {
		state.painter = loaded;
		for (const listener of [...state.listeners]) listener();
		return loaded;
	});
	return state.loading.then(() => undefined);
}

// A program that paints charts loads the painter with every document that has one (`parse.ts`).
registerDocxChartPainterLoader(loadDocxChartPainter);

/** Loads the chart painter when `model` holds a chart; a document without one loads nothing. */
export async function prepareDocxChartPainter(model: DocumentModel): Promise<void> {
	if (!state.painter && hasDocxCharts(model)) await loadDocxChartPainter();
}

/** Whether charts paint now (the painter has loaded). */
export const docxChartPainterReady = (): boolean => state.painter !== undefined;

/** Calls `listener` once the painter has loaded (charts drawn as frames until then can repaint). */
export function onDocxChartPainter(listener: () => void): () => void {
	state.listeners.add(listener);
	return () => state.listeners.delete(listener);
}

/** The frame of a chart the painter has not loaded for yet; asks for the painter. */
function pending(chart: DocxChart | undefined): DocxChartPaint {
	void loadDocxChartPainter();
	return { label: chart?.title ? `Chart: ${chart.title}` : 'Chart' };
}

/** `docxChartPaint` once the painter has loaded; until then the chart's labelled frame. */
export function paintDocxChart(
	chart: DocxChart | undefined,
	widthPx: number,
	heightPx: number,
	theme?: ThemeCatalog,
	altText?: string,
	measurer?: TextMeasurer,
	shortDateFormat?: string,
): DocxChartPaint {
	if (!chart) return { label: 'Chart' };
	const { painter } = state;
	return painter
		? painter.docxChartPaint(chart, widthPx, heightPx, theme, altText, measurer, shortDateFormat)
		: pending(chart);
}

/** `appendGroupedChart` once the painter has loaded; until then the chart's labelled frame. */
export function appendDocxGroupedChart(
	parent: XmlElement,
	...args: Parameters<Painter['appendGroupedChart']> extends [XmlElement, ...infer Rest]
		? Rest
		: never
): void {
	const { painter } = state;
	if (painter) {
		painter.appendGroupedChart(parent, ...args);
		return;
	}
	const [chart, width, height] = args;
	appendSvg(parent, 'rect', { width, height, fill: 'none', stroke: '#767676' });
	appendSvg(parent, 'text', { x: 8, y: 18, 'font-size': 12 }).textContent = pending(chart).label;
}
