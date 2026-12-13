/**
 * summary-zoom.ts: the framework-neutral tile model for an Office 2016 Summary
 * Zoom container, consumed by all five bindings.
 *
 * Every caption this module produces reaches the DOM (as a tile subtitle or an
 * `aria-label`), so it takes the binding's translator rather than hard-coding
 * English. The parameter is optional purely so existing callers keep
 * compiling; a viewer that omits it renders a French deck's zoom tiles in
 * English.
 *
 * @module render/summary-zoom
 */
import type { PptxSlide, ZoomPptxElement } from 'ooxml-core/pptx';
import { SvgExporter } from 'ooxml-core/pptx/converter';
import type { CanvasSize } from '../types';
import { isSafeImageSrc } from './resource-src';

/** Resolves a `pptx.*` key, interpolating `{{...}}` params when given. */
export type SummaryZoomTranslate = (key: string, params?: Record<string, string>) => string;

export interface SummaryZoomTargetInfo {
	slideNumber?: number | undefined;
	sectionName?: string | undefined;
	backgroundColor?: string | undefined;
	livePreview?: (transparent: boolean) => string | undefined;
}

export type SummaryZoomTargetLookup = (
	targetSlideIndex: number,
) => SummaryZoomTargetInfo | undefined;

const livePreviews = new WeakMap<
	PptxSlide,
	{
		width: number;
		height: number;
		opaque?: string | undefined;
		transparent?: string | undefined;
	}
>();

/** Deck context shared by the Zoom tiles and the five native renderers. */
export function zoomTargetInfo(
	slide: PptxSlide | undefined,
	canvas?: CanvasSize,
): SummaryZoomTargetInfo | undefined {
	if (!slide) return undefined;
	return {
		slideNumber: slide.slideNumber,
		...(slide.sectionName ? { sectionName: slide.sectionName } : {}),
		...(slide.backgroundColor ? { backgroundColor: slide.backgroundColor } : {}),
		...(canvas
			? { livePreview: (transparent: boolean) => livePreview(slide, canvas, transparent) }
			: {}),
	};
}

function livePreview(
	slide: PptxSlide,
	canvas: CanvasSize,
	transparent: boolean,
): string | undefined {
	const { width, height } = canvas;
	if (!(width > 0 && height > 0)) return undefined;
	let previews = livePreviews.get(slide);
	if (!previews || previews.width !== width || previews.height !== height) {
		previews = { width, height };
		livePreviews.set(slide, previews);
	}
	const kind = transparent ? 'transparent' : 'opaque';
	if (Object.hasOwn(previews, kind)) return previews[kind];
	try {
		const svg = SvgExporter.exportSlide(slide, width, height, {
			transparentBackground: transparent,
		});
		previews[kind] = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
	} catch {
		previews[kind] = undefined;
	}
	return previews[kind];
}

/** Custom covers are immutable. Slide previews follow the current edited deck. */
export function zoomPreviewSource(
	zoom: Pick<ZoomPptxElement, 'zoomImageType' | 'zoomShowBackground' | 'imageData'>,
	target: SummaryZoomTargetInfo | undefined,
): string | undefined {
	const source =
		(zoom.zoomImageType === 'preview'
			? target?.livePreview?.(zoom.zoomShowBackground === false)
			: undefined) ?? zoom.imageData;
	return isSafeImageSrc(source) ? source : undefined;
}

export interface SummaryZoomTileView {
	key: string;
	sectionId: string;
	targetSlideIndex: number;
	label: string;
	slideLabel: string;
	imageSrc?: string;
	backgroundColor: string;
	style: Record<string, string>;
	ariaLabel: string;
	/** This tile's own `zmPr/@returnToParent`; see {@link ZoomPptxElement.returnToParent}. */
	returnToParent: boolean;
	/** This tile's own `zmPr/@transitionDur` in milliseconds; see {@link ZoomPptxElement.transitionDurationMs}. */
	transitionDurationMs?: number;
}

export interface SummaryZoomView {
	layout: 'grid' | 'fixed';
	containerStyle: Record<string, string>;
	tiles: SummaryZoomTileView[];
	ariaLabel: string;
}

/**
 * Build the ordered, framework-neutral tile model for a Summary Zoom container.
 *
 * @param translate - The binding's translator; omit for English.
 */
export function buildSummaryZoomView(
	element: ZoomPptxElement,
	lookup?: SummaryZoomTargetLookup,
	translate?: SummaryZoomTranslate,
): SummaryZoomView | undefined {
	if (element.zoomType !== 'summary' || !element.summaryTargets?.length) {
		return undefined;
	}
	const layout = element.summaryLayout ?? 'grid';
	const columns = Math.max(1, Math.ceil(Math.sqrt(element.summaryTargets.length)));
	const tiles = element.summaryTargets.map((target, index): SummaryZoomTileView => {
		const targetInfo = lookup?.(target.targetSlideIndex);
		const label = target.title || targetInfo?.sectionName || target.sectionId;
		const slideNumber = targetInfo?.slideNumber ?? target.targetSlideIndex + 1;
		return {
			key: `${target.sectionId}:${index}`,
			sectionId: target.sectionId,
			targetSlideIndex: target.targetSlideIndex,
			label,
			slideLabel: translate
				? translate('pptx.zoom.slideNumber', { number: String(slideNumber) })
				: `Slide ${slideNumber}`,
			imageSrc: zoomPreviewSource(target, targetInfo),
			backgroundColor:
				target.zoomShowBackground === false
					? 'transparent'
					: (targetInfo?.backgroundColor ?? '#f0f0f0'),
			style:
				layout === 'fixed'
					? fixedTileStyle(element, target.x, target.y, target.width, target.height)
					: { position: 'relative', minWidth: '0', minHeight: '0' },
			ariaLabel: translate
				? translate('pptx.zoom.ariaLabelSummaryTile', {
						section: label,
						number: String(slideNumber),
					})
				: `Zoom to section ${label}, slide ${slideNumber}`,
			// `CT_ZoomObjectProperties/@returnToParent`'s schema default is `true`
			// when absent (see `ZoomPptxElement.returnToParent`'s doc comment), so
			// this reads the effective value, not `Boolean(target.returnToParent)`.
			returnToParent: target.returnToParent !== false,
			transitionDurationMs: target.transitionDurationMs,
		};
	});
	return {
		layout,
		containerStyle:
			layout === 'fixed'
				? { position: 'relative', width: '100%', height: '100%' }
				: {
						display: 'grid',
						gridTemplateColumns: `repeat(${columns}, minmax(0, 1fr))`,
						gap: '4px',
						width: '100%',
						height: '100%',
					},
		tiles,
		ariaLabel: translate
			? translate('pptx.zoom.ariaLabelSummary', { count: String(tiles.length) })
			: `Summary Zoom with ${tiles.length} sections`,
	};
}

/** Resolve a tile activation to its slide target without relying on DOM state. */
export function resolveSummaryZoomNavigation(
	view: SummaryZoomView | undefined,
	tileIndex: number,
): number | undefined {
	if (!view || !Number.isInteger(tileIndex) || tileIndex < 0) {
		return undefined;
	}
	return view.tiles[tileIndex]?.targetSlideIndex;
}

function fixedTileStyle(
	element: ZoomPptxElement,
	x: number,
	y: number,
	width: number,
	height: number,
): Record<string, string> {
	const safeWidth = Math.max(element.width, 1);
	const safeHeight = Math.max(element.height, 1);
	return {
		position: 'absolute',
		left: percent((x - element.x) / safeWidth),
		top: percent((y - element.y) / safeHeight),
		width: percent(width / safeWidth),
		height: percent(height / safeHeight),
	};
}

function percent(value: number): string {
	return `${Math.round(value * 100_000) / 1_000}%`;
}
