import type { VisioStyle } from 'ooxml-core/visio';
import {
	visioLineDashLengths,
	visioSvgStrokeStyle,
	visioThinLine,
	type VisioLineContext,
	type VisioThinLine,
} from 'ooxml-core/visio/ui';
import { svgElement } from './render-svg';

/** Set the width of a line, and what keeps it visible on the screen. */
export function thinLine(path: SVGPathElement, { width, style }: VisioThinLine): void {
	path.setAttribute('stroke-width', String(width));
	if (style) path.style.cssText = style;
}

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
	const pen = context.static && !context.hairline ? visioSvgStrokeStyle(style) : style;
	if (style.fillPattern) path.setAttribute('shape-rendering', 'crispEdges');
	path.setAttribute('d', d);
	path.setAttribute('fill', fill);
	path.setAttribute('fill-opacity', String(style.fillOpacity));
	path.setAttribute('stroke', stroke);
	thinLine(path, visioThinLine(pen.lineWidth, context));
	path.setAttribute('stroke-opacity', String(style.lineOpacity));
	path.setAttribute('stroke-linejoin', 'round');
	path.setAttribute('stroke-linecap', style.lineCap ?? 'round');
	if (stroke !== 'none' && style.linePattern > 1) {
		const dash = visioLineDashLengths(pen);
		if (dash) path.setAttribute('stroke-dasharray', dash.join(' '));
		else if (!patterned)
			context.warnings.add('An unresolved line pattern is shown as a solid stroke.');
	}
	return path;
}
