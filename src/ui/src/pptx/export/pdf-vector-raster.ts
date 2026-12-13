/**
 * Draw one element of a mounted slide as a picture, on its own: everything else on the stage
 * is hidden (`visibility`) for the capture, so the picture holds only that element (or only its
 * box, or only its text shadow) over a transparent background and can sit between vector items.
 * The capture uses the same raster pipeline as the picture export (`foreignObject` first, then
 * the binding's html2canvas driver); the live stage is put back exactly as it was.
 */
import { drawableToPdfImage } from '../../export/pdf-image';
import type { PdfImageResource } from 'ooxml-core/pdf/write';
import { maxCanvasAreaFor, releaseCanvas } from '../render/canvas-area-cap';
import { computeExportTilePlan } from '../render/export-tile-plan';
import { getMaxCanvasDimension } from './canvas-size-probe';
import type {
	ExternalFontFaceCssResult,
	FontStyleDocumentLike,
	LinkStyleDocumentLike,
} from '../render/foreign-object-font-embed';
import { buildForeignObjectSvgBody } from '../render/foreign-object-svg-document';
import type { RasterSourceRect, RasterStrategyOptions } from './rasterize-element-strategy';
import { RASTER_TIMEOUT_MS, settleWithin } from './pdf-vector-timeout';
import { rasterizeWindow } from './rasterize-element-strategy';

/**
 * `subtree` draws the element and its descendants; `self` its own box without its children;
 * `shadow` only the shadow of its own text (glyphs and box made transparent).
 */
export type IsolatedRasterMode = 'subtree' | 'self' | 'shadow';

export interface IsolatedRasterOptions {
	/** Device pixels per CSS px. */
	scale: number;
	html2canvasFallback?: RasterStrategyOptions['html2canvasFallback'];
	/** The document's external font CSS, when collected once for a whole export. */
	externalFonts?: () => Promise<ExternalFontFaceCssResult>;
}

interface Saved {
	el: HTMLElement | SVGElement;
	property: string;
	value: string;
	priority: string;
}

function setStyle(saved: Saved[], el: Element, property: string, value: string): void {
	const styled = el as HTMLElement;
	if (!styled.style) return;
	saved.push({
		el: styled,
		property,
		value: styled.style.getPropertyValue(property),
		priority: styled.style.getPropertyPriority(property),
	});
	styled.style.setProperty(property, value, 'important');
}

function restore(saved: Saved[]): void {
	for (const { el, property, value, priority } of saved.reverse()) {
		if (value) el.style.setProperty(property, value, priority);
		else el.style.removeProperty(property);
	}
}

/**
 * Isolate `target` on the live stage the way a capture of it in `mode` sees it (everything else
 * hidden; for `self` and `shadow` its children too; for `shadow` its glyphs and box transparent).
 * Returns the function that puts the stage back exactly as it was.
 */
export function isolateLive(
	stage: HTMLElement,
	target: Element,
	mode: IsolatedRasterMode,
): () => void {
	const saved: Saved[] = [];
	try {
		hideAllBut(saved, stage, target, mode);
	} catch (error) {
		restore(saved);
		throw error;
	}
	return () => restore(saved);
}

function hideAllBut(
	saved: Saved[],
	stage: HTMLElement,
	target: Element,
	mode: IsolatedRasterMode,
): void {
	if (target !== stage) setStyle(saved, stage, 'visibility', 'hidden');
	setStyle(saved, target, 'visibility', 'visible');
	if (mode !== 'subtree')
		for (const child of Array.from(target.children)) setStyle(saved, child, 'visibility', 'hidden');
	// A `visibility` an element declares in its own style beats the hidden stage it inherits
	// from (renderers declare `visible` on every shape), so each one outside what the picture
	// draws is hidden too.
	for (const el of Array.from(stage.querySelectorAll('*'))) {
		if (el === target || el.parentElement === target) continue;
		if (mode === 'subtree' && target.contains(el)) continue;
		const declared = (el as HTMLElement).style?.getPropertyValue('visibility');
		if (declared && declared !== 'hidden') setStyle(saved, el, 'visibility', 'hidden');
	}
	if (mode === 'shadow') {
		setStyle(saved, target, 'color', 'transparent');
		setStyle(saved, target, '-webkit-text-fill-color', 'transparent');
		// Longhands only: a shorthand reads back empty when only a longhand was set inline, so
		// restoring it would drop the live element's own value.
		setStyle(saved, target, 'background-color', 'transparent');
		setStyle(saved, target, 'background-image', 'none');
		for (const side of ['top', 'right', 'bottom', 'left'])
			setStyle(saved, target, `border-${side}-color`, 'transparent');
		setStyle(saved, target, 'box-shadow', 'none');
		setStyle(saved, target, 'text-decoration-color', 'transparent');
	}
}

const noFallback: RasterStrategyOptions['html2canvasFallback'] = () =>
	Promise.reject(new Error('No picture fallback for this capture.'));

/** One piece of an isolated capture, placed in `rect`'s stage px relative to its origin. */
export interface IsolatedRasterTile {
	image: PdfImageResource;
	x: number;
	y: number;
	width: number;
	height: number;
}

/**
 * Capture `target` within `rect` (stage px, as painted). `undefined` when no strategy could
 * produce readable pixels.
 */
export async function rasterizeIsolated(
	stage: HTMLElement,
	target: Element,
	mode: IsolatedRasterMode,
	rect: RasterSourceRect,
	naturalWidth: number,
	naturalHeight: number,
	options: IsolatedRasterOptions,
): Promise<PdfImageResource | undefined> {
	const tiles = await rasterizeIsolatedTiles(
		stage,
		target,
		mode,
		rect,
		naturalWidth,
		naturalHeight,
		{
			...options,
			maxCanvasDim: Number.POSITIVE_INFINITY,
		},
	);
	return tiles?.[0]?.image;
}

/**
 * {@link rasterizeIsolated}, split into several pictures when the capture is larger than the
 * browser's canvas cap (`maxCanvasDim`, probed once per session by default), the way the PNG and
 * picture exports tile: a PDF page places each tile where it belongs, so a high-resolution
 * picture of a slide is never clamped or lost to a canvas the browser refuses to allocate.
 * `undefined` when any tile could not be captured.
 */
export async function rasterizeIsolatedTiles(
	stage: HTMLElement,
	target: Element,
	mode: IsolatedRasterMode,
	rect: RasterSourceRect,
	naturalWidth: number,
	naturalHeight: number,
	options: IsolatedRasterOptions & { maxCanvasDim?: number },
): Promise<IsolatedRasterTile[] | undefined> {
	const doc = stage.ownerDocument;
	const output = {
		width: Math.max(1, Math.round(rect.width * options.scale)),
		height: Math.max(1, Math.round(rect.height * options.scale)),
	};
	const maxDim = options.maxCanvasDim ?? getMaxCanvasDimension();
	const plan = computeExportTilePlan(
		output.width,
		output.height,
		maxDim,
		Number.isFinite(maxDim) ? maxCanvasAreaFor(maxDim) : Number.POSITIVE_INFINITY,
	);
	const sx = output.width / Math.max(rect.width, Number.EPSILON);
	const sy = output.height / Math.max(rect.height, Number.EPSILON);
	let restoreLive = () => {};
	try {
		restoreLive = isolateLive(stage, target, mode);
		// Bounded, so a stalled font or image fetch cannot hang the export; the finally below then
		// restores the live stage either way.
		const work = (async () => {
			const body = await buildForeignObjectSvgBody(
				stage,
				doc as Document & FontStyleDocumentLike & LinkStyleDocumentLike,
				{
					width: naturalWidth,
					untransformedRoot: true,
					height: naturalHeight,
					...(options.externalFonts ? { externalFonts: options.externalFonts() } : {}),
				},
			);
			const tiles: IsolatedRasterTile[] = [];
			for (const tile of plan.tiles) {
				const placed = plan.tiled
					? { x: tile.x / sx, y: tile.y / sy, width: tile.width / sx, height: tile.height / sy }
					: { x: 0, y: 0, width: rect.width, height: rect.height };
				const { canvas } = await rasterizeWindow(
					body,
					{ ...placed, x: rect.x + placed.x, y: rect.y + placed.y },
					{ width: tile.width, height: tile.height },
					undefined,
					{
						html2canvasFallback: options.html2canvasFallback ?? noFallback,
						onStrategyFailed: () => undefined,
					},
				);
				const image = await drawableToPdfImage(doc, canvas, canvas.width, canvas.height, 8192);
				releaseCanvas(canvas);
				if (!image) return undefined;
				tiles.push({ image, ...placed });
			}
			return tiles;
		})();
		return await settleWithin(work, RASTER_TIMEOUT_MS * plan.tiles.length, undefined);
	} catch {
		return undefined;
	} finally {
		restoreLive();
	}
}
