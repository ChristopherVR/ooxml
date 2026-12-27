import { normalizeStShapeType } from 'ooxml-core/geometry';
import { cssDrawingUrl } from 'ooxml-core/opc';
import type { PptxElement } from 'ooxml-core/pptx';

import type { CssStyleMap } from './element-style-transform';
import { getPictureShadowFilter } from './picture-frame';
import { getResolvedShapeClipPath, isIdentityRectClip } from './shape-geometry';
import { buildStrokeOutline } from './stroke-outline';
import { escapeSvgAttr } from './visual-effects';

/** Clip the artwork itself so the media transport can still appear beneath it. */
export function mediaArtworkClipPath(element: PptxElement, fullscreen = false): string | undefined {
	if (element.type !== 'media' || fullscreen || isIdentityRectClip(element)) return undefined;
	return normalizeStShapeType(element.shapeType) === 'ellipse'
		? 'ellipse(50% 50%)'
		: getResolvedShapeClipPath(element);
}

const HAIRLINE = { strokeWidth: 1, strokeColor: '#000000', strokeFillMode: 'solid' };

/**
 * The outline and the outer shadow of a video, as one layer over it. A video clips itself, so it can
 * carry neither; the shadow leaves the video free.
 */
export function mediaFrameStyle(element: PptxElement, fullscreen = false): CssStyleMap | undefined {
	if (element.type !== 'media' || element.mediaType !== 'video' || fullscreen) return undefined;
	const { width, height, shapeStyle: style } = element;
	const asPicture = (over: object = {}) =>
		({ ...element, type: 'picture', shapeStyle: { ...style, ...over } }) as PptxElement;
	const outline = buildStrokeOutline(asPicture());
	const shadow = getPictureShadowFilter(asPicture());
	// The path of the frame, which a video without an outline has as well.
	const d = (outline ?? (shadow ? buildStrokeOutline(asPicture(HAIRLINE)) : undefined))?.d;
	if (!d) return undefined;
	const line = outline ? (style?.strokeWidth ?? 0) : 0;
	const reach = Math.hypot(style?.shadowOffsetX ?? 0, style?.shadowOffsetY ?? 0);
	const margin = Math.ceil(line + (shadow ? 2 * (style?.shadowBlur ?? 0) + reach : 0));
	const area = `x="${-margin}" y="${-margin}" width="${width + 2 * margin}" height="${height + 2 * margin}"`;
	const svg = [
		`<svg xmlns="http://www.w3.org/2000/svg" viewBox="${-margin} ${-margin} ${width + 2 * margin} ${height + 2 * margin}">`,
		shadow &&
			`<mask id="m" maskUnits="userSpaceOnUse" ${area}><rect ${area} fill="#fff"/><path d="${d}"/></mask><g mask="url(#m)"><path d="${d}" style="filter:${shadow}"/></g>`,
		outline &&
			`<path d="${d}" fill="none" stroke="${escapeSvgAttr((outline.paint ? style?.strokeColor : outline.stroke) ?? 'none')}" stroke-width="${line}" stroke-dasharray="${outline.dashArray ?? 'none'}" stroke-linecap="${outline.lineCap}" stroke-linejoin="${outline.lineJoin}"/>`,
		'</svg>',
	];
	return {
		position: 'absolute',
		inset: `${-margin}px`,
		pointerEvents: 'none',
		background: `${cssDrawingUrl(svg.filter(Boolean).join(''))} 0 0 / 100% 100%`,
	};
}
