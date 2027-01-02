/**
 * Shape-following outer shadow and glow.
 *
 * A rectangle (or an ellipse / round rectangle, whose `border-radius` is part of
 * its own box) paints its outer shadow and glow as `box-shadow`. Every other
 * preset, and every custom geometry, paints its fill as a CSS `clip-path` on the
 * same element, and `clip-path` is applied AFTER `filter` and `box-shadow`, so
 * it removed the shadow and the glow along with the corners of the box. A shape
 * with no fill was worse: its `box-shadow` is the shadow of the invisible box,
 * where PowerPoint shadows only the outline.
 *
 * Such a shape now paints like this:
 *
 * - the container loses its clip-path (the geometry cascade answers `none`),
 * - the fill is painted by the per-sub-path SVG overlay (`subpath-fill-overlay`),
 *   which is clipped by nothing,
 * - the outer shadow and the glow are ONE SVG `<filter>` on the container
 *   (`filter: url(#shape-fx-<id>)`) computed from the painted alpha: fill,
 *   outline and text together, so they follow the silhouette and a hollow shape
 *   shadows its outline only.
 *
 * The profiles are the rectangle's (`effect-profile.ts`): a shadow is a Gaussian
 * of deviation `0.327 * blurRad`; a glow is the silhouette grown by `0.417 * rad`
 * (a ring of offset copies, since `feMorphology` is a square kernel and would
 * grow diagonal edges by 1.41x) and blurred with deviation `rad / 6`.
 *
 * Only shapes whose other paint stays out of the way qualify: the container's
 * `box-shadow` and background must carry no 3-D paint (a bevel, extrusion, material
 * or light), and the fill must be one that can move to the overlay or the fill layer.
 * The shadow and glow of the line itself are not drawn on a clipped shape: its
 * clip-path always cut them off, and drawn on the box they would follow the box.
 *
 * An effect DAG with siblings, blends or offsets (`effectDagPaint` of the style) is one filter
 * too, of every element kind; it then stands for all the effects of the element.
 *
 * @module render/silhouette-effects
 */
import type { EffectPaintGraph, PptxElement, ShapeStyle } from 'ooxml-core/pptx';
import { effectPaintGraphOf, hasShapeProperties, isImageLikeElement } from 'ooxml-core/pptx';
import { hasReflection } from 'ooxml-core/pptx/editor/render/effect-placement';
import {
	buildSilhouetteFilterMarkup,
	resolveGlow,
	resolveInnerShadow,
	resolveOuterShadowLayers,
} from 'ooxml-core/pptx/editor/render/silhouette-filter';
import type { SilhouetteEffectParams } from 'ooxml-core/pptx/editor/render/silhouette-filter';

import { buildEffectGraphFilterMarkup } from './effect-graph-filter';
import { resolveBaseShapeGeometry } from './shape-geometry-base';
import { silhouetteMorphFor } from './silhouette-morph-registry';
import { getSubpathGeometry } from './subpath-geometry';
import { svgIdToken } from './svg-id';
import { getComputed3dStyle } from './visual-3d';

export {
	buildSilhouetteFilterMarkup,
	MORPH_PROGRESS_VAR,
	resolveGlow,
	resolveInnerShadow,
	resolveOuterShadowLayers,
} from 'ooxml-core/pptx/editor/render/silhouette-filter';
export type {
	SilhouetteEffectParams,
	SilhouetteGlow,
	SilhouetteInnerShadow,
	SilhouetteMorphSide,
	SilhouetteShadowLayer,
} from 'ooxml-core/pptx/editor/render/silhouette-filter';

/** What a binding needs to apply the effects of one shape. */
export interface SilhouetteEffects {
	readonly filterId: string;
	/** The `filter` value that applies it. */
	readonly cssReference: string;
	/** The `<filter>` markup, to inject next to the soft-edge filter. */
	readonly filterMarkup: string;
	/** The filter also paints the inner shadow, so the box-shadow must not. */
	readonly paintsInnerShadow: boolean;
	/** The filter is an effect graph: no other effect of the element itself may be painted. */
	readonly paintsAll?: boolean;
}

/** The id of the filter a shape's silhouette effects are painted with. */
export function getSilhouetteFilterId(elementId: string): string {
	return `shape-fx-${svgIdToken(elementId)}`;
}

/** Whether a style paints no fill (the fill overlay would paint nothing either). */
function paintsNoFill(style: ShapeStyle | undefined): boolean {
	return (
		!style || !style.fillColor || style.fillColor === 'transparent' || style.fillMode === 'none'
	);
}

/** Fill modes the SVG overlay can paint (a solid colour, or none). */
function overlayCanPaintFill(style: ShapeStyle | undefined): boolean {
	const mode = style?.fillMode;
	return mode === undefined || mode === 'solid' || mode === 'none';
}

/** Fill modes painted by a clipped child layer (gradient, pattern, picture). */
function isLayerFillMode(style: ShapeStyle | undefined): boolean {
	const mode = style?.fillMode;
	return mode === 'gradient' || mode === 'pattern' || mode === 'image';
}

/**
 * Whether the 3-D settings of a shape draw anything. Many shapes carry a front camera, which
 * draws nothing.
 */
function paints3d(element: PptxElement): boolean {
	const style = getComputed3dStyle(element);
	return (
		style !== undefined &&
		[
			style.transform,
			style.perspective,
			style.extrusionBoxShadow,
			style.boxShadow,
			style.background,
			style.backgroundImage,
			style.filter,
			style.opacity,
		].some((paint) => paint !== undefined)
	);
}

/** The effect parameters of a shape that paints them as a silhouette, or `undefined`. */
export function getSilhouetteEffectParams(
	element: PptxElement,
): SilhouetteEffectParams | undefined {
	if (element.type !== 'shape' || !hasShapeProperties(element)) {
		return undefined;
	}
	const style = element.shapeStyle;
	if (!style) {
		return undefined;
	}
	const graph = effectGraphCandidate(element);
	const shadows = graph ? [] : resolveOuterShadowLayers(style, element.rotation);
	const glow = graph ? undefined : resolveGlow(style);
	const innerShadow = graph ? undefined : resolveInnerShadow(style);
	const reflected = hasReflection(style);
	if (shadows.length === 0 && !glow && !innerShadow && !reflected && !graph) {
		return undefined;
	}
	// Anything else that rides on the container's box-shadow would draw across
	// the whole box once the clip is gone.
	if (paints3d(element)) {
		return undefined;
	}
	const layerFill = isLayerFillMode(style);
	if (!layerFill && !overlayCanPaintFill(style)) {
		return undefined;
	}
	const geometry = resolveBaseShapeGeometry(element);
	if ((style.lineShadowColor || style.lineGlowColor) && geometry.kind !== 'clipPath') {
		return undefined;
	}
	// A gradient, pattern or picture fill moves to a clipped child layer, which
	// only a clipped shape needs; the others keep their box-shadow.
	if (layerFill && geometry.kind !== 'clipPath') {
		return undefined;
	}
	if (geometry.kind === 'bare' || geometry.kind === 'strokeOnly' || geometry.kind === 'lineEdge') {
		return undefined;
	}
	// A filled rectangle, ellipse or round rectangle already has the right
	// `box-shadow`; it is only wrong when the box is not the shape (a clip-path) or
	// when there is no fill to shadow.
	// A translucent fill shows the shadow through it, which a box-shadow (painted
	// outside the box only) cannot.
	const translucent = typeof style.fillOpacity === 'number' && style.fillOpacity < 0.999;
	if (geometry.kind !== 'clipPath' && !paintsNoFill(style) && !translucent) {
		return undefined;
	}
	// The fill of a clipped shape moves to the SVG overlay, which needs geometry.
	if (
		geometry.kind === 'clipPath' &&
		!layerFill &&
		!paintsNoFill(style) &&
		!getSubpathGeometry(element, true)
	) {
		return undefined;
	}
	// An inner shadow rides on the silhouette only where the clip-path removed the
	// box it was painted in (a clipped shape with a fill to shade).
	const inner =
		innerShadow && geometry.kind === 'clipPath' && !paintsNoFill(style) ? innerShadow : undefined;
	// Nothing left that the box-shadow cannot paint. A reflection lies outside the clip-path.
	const unclips = (reflected || graph !== undefined) && geometry.kind === 'clipPath';
	if (shadows.length === 0 && !glow && !inner && !unclips) {
		return undefined;
	}
	return { shadows, ...(glow ? { glow } : {}), ...(inner ? { inner } : {}) };
}

/**
 * The effect graph of an element that holds nothing a graph filter would paint twice or over its
 * box: 3-D paint, or effects of the line itself. The one list of effects is painted there.
 */
function effectGraphCandidate(element: PptxElement): EffectPaintGraph | undefined {
	const style =
		element.type === 'group'
			? element.groupEffectStyle
			: hasShapeProperties(element)
				? element.shapeStyle
				: undefined;
	const graph = effectPaintGraphOf(style);
	return graph && !style?.lineShadowColor && !style?.lineGlowColor && !paints3d(element)
		? graph
		: undefined;
}

/** The effect graph of an element whose container is not clipped, or need not be. */
function effectGraphOf(element: PptxElement): EffectPaintGraph | undefined {
	const graph = effectGraphCandidate(element);
	// A picture clips its surface inside the container, and a group clips nothing.
	if (!graph || isImageLikeElement(element) || element.type === 'group') {
		return graph;
	}
	const { kind } = resolveBaseShapeGeometry(element);
	if (kind === 'clipPath') {
		return usesSilhouetteEffects(element) ? graph : undefined;
	}
	return kind === 'none' || kind === 'borderRadius' ? graph : undefined;
}

/**
 * The silhouette effects of a shape, or `undefined` when its shadow and glow
 * ride on its `box-shadow` as before.
 */
export function getSilhouetteEffects(element: PptxElement): SilhouetteEffects | undefined {
	const graph = effectGraphOf(element);
	const graphMarkup =
		graph && buildEffectGraphFilterMarkup(getSilhouetteFilterId(element.id), graph, element);
	if (graphMarkup) {
		const filterId = getSilhouetteFilterId(element.id);
		return {
			filterId,
			cssReference: `url(#${filterId})`,
			filterMarkup: graphMarkup,
			paintsInnerShadow: true,
			paintsAll: true,
		};
	}
	const params = getSilhouetteEffectParams(element);
	if (!params || (!params.shadows.length && !params.glow && !params.inner)) {
		return undefined;
	}
	const filterId = getSilhouetteFilterId(element.id);
	return {
		filterId,
		cssReference: `url(#${filterId})`,
		filterMarkup: buildSilhouetteFilterMarkup(
			filterId,
			element.width,
			element.height,
			params,
			silhouetteMorphFor(element.id, params),
		),
		paintsInnerShadow: params.inner !== undefined,
	};
}

/**
 * Whether the fill of a shape with silhouette effects is painted by the SVG
 * overlay: it was clipped by a clip-path, and has a fill to paint.
 */
export function silhouetteFillsOverlay(element: PptxElement): boolean {
	if (!usesSilhouetteEffects(element) || !hasShapeProperties(element)) {
		return false;
	}
	return (
		resolveBaseShapeGeometry(element).kind === 'clipPath' &&
		!paintsNoFill(element.shapeStyle) &&
		!isLayerFillMode(element.shapeStyle)
	);
}

/**
 * Whether the fill of a shape with silhouette effects is a CSS background on a
 * clipped child layer (`silhouette-fill-layer`): a gradient, pattern or picture
 * fill, which an SVG path cannot paint. The clip applies to the layer before the
 * container's filter, so the filter still sees the silhouette.
 */
export function silhouetteFillsLayer(element: PptxElement): boolean {
	return (
		hasShapeProperties(element) &&
		isLayerFillMode(element.shapeStyle) &&
		usesSilhouetteEffects(element)
	);
}

/** Whether a shape paints its outer shadow and glow as a silhouette. */
export function usesSilhouetteEffects(element: PptxElement): boolean {
	return getSilhouetteEffectParams(element) !== undefined;
}
