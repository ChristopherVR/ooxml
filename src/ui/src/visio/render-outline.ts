import type { VisioStyle } from 'ooxml-core/visio';
import {
	VISIO_MITER_LIMIT,
	extendedOutline,
	joinedOutline,
	visioCompoundPath,
	type VisioCompoundBudget,
	visioDashedOutline,
	visioOutlinePen,
	type VisioLineContext,
} from 'ooxml-core/visio/ui';
import { svgElement } from './render-svg';

/** One outline of a shape with its fill, pen and dashes. */
export function outlinePath(
	d: string,
	style: VisioStyle,
	fill: string,
	stroke: string,
	context: VisioLineContext & { warnings: Set<string> },
	/** Its pattern is drawn beside it (`render-pattern.ts`). */
	patterned = false,
): SVGPathElement {
	const path = svgElement('path');
	const pen = visioOutlinePen(style, context);
	// Visio rounds the corners of a line with round caps only.
	const sharp = style.lineCap === 'butt' || style.lineCap === 'square';
	if (style.fillPattern) path.setAttribute('shape-rendering', 'crispEdges');
	const drawn = stroke === 'none' ? d : extendedOutline(d);
	// The corner where a closed outline starts is one like the others.
	path.setAttribute('d', sharp ? joinedOutline(drawn) : drawn);
	path.setAttribute('fill', fill);
	path.setAttribute('fill-opacity', String(style.fillOpacity));
	path.setAttribute('stroke', stroke);
	path.setAttribute('stroke-width', pen.attributes['stroke-width']!);
	if (pen.style) path.style.cssText = pen.style;
	path.setAttribute('stroke-opacity', String(style.lineOpacity));
	path.setAttribute('stroke-linejoin', sharp ? 'miter' : 'round');
	if (sharp) path.setAttribute('stroke-miterlimit', String(VISIO_MITER_LIMIT));
	path.setAttribute('stroke-linecap', pen.attributes['stroke-linecap'] ?? style.lineCap ?? 'round');
	if (stroke !== 'none' && style.linePattern > 1) {
		const dash = pen.attributes['stroke-dasharray'];
		if (dash) {
			path.setAttribute('stroke-dasharray', dash);
			// The strands of a compound line are cut into dashes of their own.
			const outline = style.lineCompound
				? { path: drawn, closed: false, offset: 0 }
				: visioDashedOutline(drawn, style);
			if (outline.closed) path.setAttribute('d', outline.path);
			if (outline.offset) path.setAttribute('stroke-dashoffset', String(outline.offset));
		} else if (!patterned)
			context.warnings.add('An unresolved line pattern is shown as a solid stroke.');
	}
	return path;
}

/**
 * The strands of a double, thick-thin or triple line along the outline of `base`, as one area in the
 * paint of the line. Nothing for a plain line, and for one that is a pixel wide in Visio.
 */
export function strandsPath(
	base: SVGPathElement,
	style: VisioStyle,
	stroke: string,
	context: VisioLineContext & { warnings: Set<string>; strands: VisioCompoundBudget },
): SVGPathElement | undefined {
	if (!style.lineCompound || style.lineWidth < 1.5 * (context.hairline ?? 0)) return undefined;
	const d = visioCompoundPath(base.getAttribute('d') ?? '', style, context.strands);
	if (!d) {
		if (d === undefined && style.lineWidth > 0)
			context.warnings.add(
				'A double or triple line that is too detailed is shown as a plain line.',
			);
		return undefined;
	}
	const path = svgElement('path');
	path.setAttribute('d', d);
	path.setAttribute('fill', stroke);
	path.setAttribute('fill-opacity', String(style.lineOpacity));
	path.setAttribute('stroke', 'none');
	return path;
}

/** What is left of a compound line on the screen where it is under one and a half pixels wide. */
export function thinLine(
	base: SVGPathElement,
	{ lineWidth, lineOpacity }: VisioStyle,
	stroke: string,
): SVGPathElement {
	const line = svgElement('path');
	line.dataset.geometry = 'mark';
	line.setAttribute('d', base.getAttribute('d') ?? '');
	line.setAttribute('fill', 'none');
	line.setAttribute('stroke', stroke);
	line.setAttribute('stroke-opacity', String(lineOpacity));
	line.setAttribute('pointer-events', 'none');
	line.style.strokeWidth = `calc(1px * max(0, min(var(--vv-hairline, 0), (1.5 * var(--vv-hairline, 0) - ${lineWidth}) * 1000000)))`;
	return line;
}
