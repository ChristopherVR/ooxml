// Visio draws an embedded chart with the shared chart engine, and works out bevels, lights, depths
// and glows point by point. A drawing with neither never downloads either. Drawing is synchronous, so what it
// needs is loaded ahead of it: the controller waits for `prepareVisioCharts` between parsing a drawing
// and showing it, and Insert > Chart loads the painter with its dialogs. What is drawn before that (a
// collaborator, a paste, a preset or `setDocument` brought it in) shows a labelled frame or the flat
// shape while the rest loads; `onVisioChartPainter` tells the viewer to draw the page again.
import type { renderChartSvg } from 'ooxml-core/chart';
import type { VisioDocument, VisioShape } from 'ooxml-core/visio';
import { hasVisioSolids, loadVisioSolids, visioSolids } from 'ooxml-core/visio/ui';

type Painter = typeof renderChartSvg;

/** What was drawn before its painter had loaded. */
export const PENDING_PAINT = '[data-chart-pending],[data-solid-pending]';

let painter: Painter | undefined;
const listeners = new Set<() => void>();

/** Runs `load` once, and again after it failed (offline, a missing chunk). */
function once(load: () => Promise<void>): () => Promise<void> {
	let loading: Promise<void> | undefined;
	return () =>
		(loading ??= load().then(
			() => {
				for (const listener of [...listeners]) listener();
			},
			(error: unknown) => {
				loading = undefined;
				throw error;
			},
		));
}
/** Loads the chart painter once; resolves when charts draw synchronously. */
export const loadVisioChartPainter = once(async () => {
	painter = (await import('ooxml-core/chart')).renderChartSvg;
});
type SolidPainter = typeof import('./render-solid');
let solids: SolidPainter | undefined;
/** Load the SVG painter alongside the geometry and lights of the first 3-D drawing. */
export const loadSolidPainter = once(async () => {
	const [draw] = await Promise.all([import('./render-solid'), loadVisioSolids()]);
	solids = draw;
});

const decoders = {
	jpeg: once(() => visioSolids()!.loadSolidPictureDecoder('jpeg')),
	gif: once(() => visioSolids()!.loadSolidPictureDecoder('gif')),
};
/** A beveled photograph needs the colours of its pixels before the shape can be drawn. */
function pictureDecoder(shape: VisioShape) {
	const kind = shape.image && visioSolids()?.solidPictureDecoder(shape);
	return kind && decoders[kind];
}

/** Mark the flat placeholder for another paint when the painter or a picture decoder is ready. */
export function solidPainter(
	shape: VisioShape,
	projected: boolean,
	group: SVGElement,
): SolidPainter | undefined {
	if (!projected && !shape.style.bevel && !shape.style.glow) return undefined;
	const pending = solids ? pictureDecoder(shape) : loadSolidPainter;
	if (pending) {
		group.setAttribute('data-solid-pending', '');
		void pending().catch(() => undefined);
	}
	return solids;
}

/** The chart painter once it has loaded, else undefined (and the load is started). */
export function visioChartPainter(): Painter | undefined {
	if (!painter) void loadVisioChartPainter().catch(() => undefined);
	return painter;
}

/** Whether charts draw now (the painter has loaded). */
export const visioChartPainterReady = (): boolean => painter !== undefined;

/**
 * Calls `listener` when a painter has loaded (what was drawn without it can repaint); nothing when
 * all have already. The returned function stops listening.
 */
export function onVisioChartPainter(listener: () => void): () => void {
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
 * Loads what the charts and 3-D shapes of `document` are drawn with, so its pages draw them at once; a
 * drawing without any loads nothing and gets undefined. Hosts that call `renderPage` themselves wait
 * for this first.
 */
export function prepareVisioCharts(document: VisioDocument): Promise<void> | undefined {
	const loads: Promise<void>[] = [];
	if (!painter && hasVisioCharts(document)) loads.push(loadVisioChartPainter());
	if (solids) {
		const pictures = preparePictures(document);
		if (pictures) loads.push(pictures);
	} else if (hasVisioSolids(document)) {
		loads.push(loadSolidPainter().then(() => preparePictures(document)));
	}
	return loads.length ? Promise.all(loads).then(() => undefined) : undefined;
}

function preparePictures(document: VisioDocument): Promise<void> | undefined {
	const loads = new Set<() => Promise<void>>();
	const visit = (shape: VisioShape) => {
		const load = pictureDecoder(shape);
		if (load) loads.add(load);
		shape.children.forEach(visit);
	};
	for (const page of document.pages) page.shapes.forEach(visit);
	if (loads.size) return Promise.all([...loads].map((load) => load())).then(() => undefined);
	return undefined;
}
