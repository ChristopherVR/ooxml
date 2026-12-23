/**
 * svg-paint.ts: the colours of a model on their way into SVG attributes. A model that a host passes
 * in was not read from a file here, so its colours are text that anybody may have written.
 */
import { cssPaint, svgPaint } from 'ooxml-core/color';

const PAINT_ATTRIBUTES: ReadonlySet<string> = new Set([
	'fill',
	'stroke',
	'color',
	'stop-color',
	'flood-color',
	'lighting-color',
]);

/** `color` when it is a colour, else `fallback`. An empty one stays: it paints nothing. */
export function modelPaint(color: string | undefined, fallback: string): string {
	return color === '' ? color : (cssPaint(color) ?? fallback);
}

/** The text of an SVG attribute, or `undefined` for one to leave out. */
export function svgAttributeText(
	name: string,
	value: string | number | undefined,
): string | undefined {
	if (value === undefined) return undefined;
	const text = String(value);
	return text !== '' && PAINT_ATTRIBUTES.has(name) ? svgPaint(text) : text;
}
