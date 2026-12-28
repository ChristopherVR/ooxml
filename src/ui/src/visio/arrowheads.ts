import {
	visioOpenArrowPath,
	visioFilledArrow,
	layoutVisioArrowPath,
	visioArrowApart,
	visioArrowPlacement,
	type VisioFilledArrow,
	type VisioGeometryEnd,
	type VisioMatrix,
	type VisioStyle,
} from 'ooxml-core/visio';
import { safeColor, svgElement, uniqueId } from './render-svg';
import type { RenderResources } from './render-resources';

/** One line end as drawn: a glyph in local y-up inches, with its tip at the origin. */
export interface ArrowGlyph {
	side: 'start' | 'end';
	path: string;
	/** A solid glyph; otherwise an outline drawn with the line's own stroke. */
	filled: boolean;
	/** How far the tip lies beyond the end of the (cut back) line. */
	setback: number;
}

/**
 * The glyph of a BeginArrow/EndArrow code. Codes 1 to 45 are Visio's built-in line ends, drawn from
 * measured glyphs. Code 254 names a line end from a master, which the core has drawn as outlines of
 * the geometry (`custom-patterns.ts`).
 */
function glyphOf(
	code: number,
	size: number,
	lineWidth: number,
	builtIn: VisioFilledArrow | undefined,
): Pick<ArrowGlyph, 'path' | 'filled'> | undefined {
	if (builtIn) return builtIn;
	const path = visioOpenArrowPath(code, size, lineWidth);
	return path === undefined ? undefined : { path, filled: false };
}

/**
 * Draw a line's arrowheads as markers and cut the line back under them. Returns the glyphs, for the
 * effects that follow the shape's outline. Where the core finds no room for the setbacks (a line
 * shorter than its arrowheads), the line stays whole and the glyphs keep their size, as in Visio.
 */
export function applyArrowheads(
	path: SVGPathElement,
	style: VisioStyle,
	defs: SVGDefsElement,
	warnings: Set<string>,
	resources?: RenderResources,
	ends?: readonly [VisioGeometryEnd, VisioGeometryEnd],
	/** The core has drawn the custom patterns of this path, its line ends (254) included. */
	patterned = false,
	/** Takes the glyphs that a stray move-to carries: a marker gets no direction from one. */
	apart: SVGPathElement[] = [],
	/** The gradient of the arrowheads, in the coordinates of the shape. A marker has others. */
	gradient?: string,
): ArrowGlyph[] {
	const sizes = { start: style.startArrowSize ?? 2, end: style.endArrowSize ?? 2 };
	const builtIn = {
		start: visioFilledArrow(style.startArrow, sizes.start, style.lineWidth),
		end: visioFilledArrow(style.endArrow, sizes.end, style.lineWidth),
	};
	// Visio sets the line back the same way for every line cap; the core walks routed and curved
	// paths as well as straight ones.
	const layout =
		builtIn.start || builtIn.end
			? layoutVisioArrowPath(path.getAttribute('d') ?? '', builtIn.start, builtIn.end, ends)
			: undefined;
	if (layout) path.setAttribute('d', layout.path);
	const drawn: ArrowGlyph[] = [];
	for (const side of ['start', 'end'] as const) {
		const code = side === 'start' ? style.startArrow : style.endArrow;
		if (!code) continue;
		const glyph = glyphOf(code, sizes[side], style.lineWidth, builtIn[side]);
		if (!glyph) {
			if (!patterned || code !== 254)
				warnings.add(`Arrowhead style ${code} is not rendered in this build.`);
			continue;
		}
		const setback = builtIn[side] ? (layout?.[`${side}Setback`] ?? 0) : 0;
		const arrow: ArrowGlyph = { side, path: glyph.path, filled: glyph.filled, setback };
		drawn.push(arrow);
		const d = path.getAttribute('d') ?? '';
		const place = (gradient || visioArrowApart(d, side)) && visioArrowPlacement(d, side, setback);
		if (place) {
			const alone = glyphPath(arrow, style, gradient);
			alone.setAttribute('d', placedGlyph(arrow, place));
			alone.setAttribute('pointer-events', 'none');
			apart.push(alone);
			continue;
		}
		path.setAttribute(`marker-${side}`, `url(#${arrowMarker(arrow, style, defs, resources)})`);
	}
	return drawn;
}

/** The id of a marker for the glyph, shared by the lines of a page that draw the same one. */
function arrowMarker(
	arrow: ArrowGlyph,
	style: VisioStyle,
	defs: SVGDefsElement,
	resources: RenderResources | undefined,
): string {
	const color = safeColor(style.lineColor);
	const opacity = String(style.lineOpacity);
	const key = `${arrow.side}|${arrow.setback}|${arrow.filled ? 1 : 0}|${arrow.path}|${color}|${style.lineWidth}|${opacity}`;
	const existing = resources?.cachedMarker(key);
	if (existing) return existing;
	const marker = svgElement('marker');
	marker.id = uniqueId('visio-arrow');
	for (const [name, value] of [
		['viewBox', '-1 -1 2 2'],
		['refX', String(arrow.setback ? -arrow.setback : 0)],
		['refY', '0'],
		['markerWidth', '2'],
		['markerHeight', '2'],
		['markerUnits', 'userSpaceOnUse'],
		['orient', 'auto-start-reverse'],
		['overflow', 'visible'],
	] as const)
		marker.setAttribute(name, value);
	marker.append(glyphPath(arrow, style));
	defs.append(marker);
	resources?.rememberMarker(key, marker.id);
	return marker.id;
}

/** The path data of a glyph where it is drawn. */
export const placedGlyph = ({ path }: ArrowGlyph, [a, b, c, d, e, f]: VisioMatrix): string =>
	path.replace(/(-?[\d.]+(?:e-?\d+)?) (-?[\d.]+(?:e-?\d+)?)/g, (_, x, y) =>
		[a * x + c * y + e, b * x + d * y + f].map((value) => +value.toFixed(9)).join(' '),
	);

function glyphPath(
	arrow: ArrowGlyph,
	style: VisioStyle,
	color = safeColor(style.lineColor),
): SVGPathElement {
	const glyph = svgElement('path');
	glyph.setAttribute('d', arrow.path);
	if (arrow.filled) {
		glyph.setAttribute('fill', color);
		glyph.setAttribute('stroke', 'none');
	} else {
		// Drawn with the line's own stroke, with round caps whatever the line's cap.
		glyph.setAttribute('fill', 'none');
		glyph.setAttribute('stroke', color);
		glyph.setAttribute('stroke-width', String(style.lineWidth));
		glyph.setAttribute('stroke-linecap', 'round');
		glyph.setAttribute('stroke-linejoin', 'round');
	}
	glyph.setAttribute('opacity', String(style.lineOpacity));
	return glyph;
}
