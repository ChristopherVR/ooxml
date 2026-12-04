// Visio draws an embedded chart with the shared chart engine, which a drawing without a chart never
// downloads. Drawing is synchronous, so the painter is loaded ahead of it: the controller waits for
// `prepareVisioCharts` between parsing a drawing and showing it, and Insert > Chart loads it with
// its dialogs. A chart that is drawn before that (one a collaborator, a paste or `setDocument`
// brought in) shows its labelled frame while the painter loads; `onVisioChartPainter` tells the
// viewer to draw the page again.
import type { renderChartSvg } from 'ooxml-core/chart';
import type { VisioDocument, VisioShape } from 'ooxml-core/visio';

type Painter = typeof renderChartSvg;

let painter: Painter | undefined;
let loading: Promise<void> | undefined;
const listeners = new Set<() => void>();

/** Loads the chart painter once; resolves when charts draw synchronously. */
export function loadVisioChartPainter(): Promise<void> {
	loading ??= import('ooxml-core/chart').then(
		(loaded) => {
			painter = loaded.renderChartSvg;
			// The painter never unloads: nobody needs to hear about it again.
			const waiting = [...listeners];
			listeners.clear();
			for (const listener of waiting) listener();
		},
		(error: unknown) => {
			// Offline or a failed chunk: charts keep their frames and a later call tries again.
			loading = undefined;
			throw error;
		},
	);
	return loading;
}

/** The chart painter once it has loaded, else undefined (and the load is started). */
export function visioChartPainter(): Painter | undefined {
	if (!painter) void loadVisioChartPainter().catch(() => undefined);
	return painter;
}

/** Whether charts draw now (the painter has loaded). */
export const visioChartPainterReady = (): boolean => painter !== undefined;

/**
 * Calls `listener` once the painter has loaded (charts drawn as frames until then can repaint);
 * nothing when it already has. The returned function stops listening.
 */
export function onVisioChartPainter(listener: () => void): () => void {
	if (painter) return () => {};
	listeners.add(listener);
	return () => listeners.delete(listener);
}

function holdsChart(shapes: readonly VisioShape[]): boolean {
	return shapes.some((shape) => shape.embeddedObject !== undefined || holdsChart(shape.children));
}

/** Whether any page of `document` has an embedded chart. */
export const hasVisioCharts = (document: VisioDocument): boolean =>
	document.pages.some((page) => holdsChart(page.shapes));

/**
 * Loads the chart painter when `document` holds a chart, so its pages draw the charts at once; a
 * drawing without one loads nothing and gets undefined. Hosts that call `renderPage` themselves
 * wait for this first.
 */
export function prepareVisioCharts(document: VisioDocument): Promise<void> | undefined {
	return painter || !hasVisioCharts(document) ? undefined : loadVisioChartPainter();
}
