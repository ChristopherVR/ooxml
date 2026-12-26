import type { VisioStyle } from 'ooxml-core/visio';
import { visioLineDashLengths, visioSvgStrokeStyle } from 'ooxml-core/visio/ui';
import { svgElement } from './render-svg';

/** One outline of a shape with its fill, pen and dashes. */
export function outlinePath(
	d: string,
	style: VisioStyle,
	fill: string,
	stroke: string,
	context: { interactive: boolean; static: boolean; warnings: Set<string> },
	/** Its pattern is drawn beside it (`render-pattern.ts`). */
	patterned = false,
): SVGPathElement {
	const path = svgElement('path');
	const pen = context.static ? visioSvgStrokeStyle(style) : style;
	if (style.fillPattern) path.setAttribute('shape-rendering', 'crispEdges');
	path.setAttribute('d', d);
	path.setAttribute('fill', fill);
	path.setAttribute('fill-opacity', String(style.fillOpacity));
	path.setAttribute('stroke', stroke);
	path.setAttribute('stroke-width', String(pen.lineWidth));
	// On screen a stroke is at least one pixel (the canvas sets --vv-hairline); exports and
	// prints keep the saved width.
	if (context.interactive) path.style.strokeWidth = `max(${pen.lineWidth}, var(--vv-hairline, 0))`;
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
