import { layoutVisioArrowPath, visioDrawsArrowheads } from './arrow-path';
import { visioFilledArrow, type VisioFilledArrow } from './filled-arrow';
import type { VisioGeometry, VisioStyle } from './model';
import { visioOpenArrowExtent } from './open-arrow';

/** Arrowheads that Visio cuts a line for only outside a pattern, and two for which it does so inside one. */
const UNCUT = new Set([10, 11]);
const HOLLOW: Readonly<Record<number, number>> = { 27: 1.5, 28: 1.5 };
/** Filled like those with the pen under them, but cut for like an outline. */
const DOT = 42;

function cutFor(code: number, size: number, { lineWidth, lineCap }: VisioStyle) {
	if (!code || code > 45) return undefined;
	const arrow = UNCUT.has(code) ? undefined : visioFilledArrow(code, size, lineWidth);
	const own = arrow?.setback ?? (HOLLOW[code] ?? 0) * visioOpenArrowExtent(size, lineWidth);
	const under = arrow?.filled && code !== DOT ? -lineWidth / 2 : 0;
	// A square end is not longer than the line where it has an arrowhead.
	const cap = lineCap === 'square' ? lineWidth / 2 : 0;
	const setback = Math.max(0, own + under + cap);
	return { path: '', filled: true, setback, beginSetback: setback } satisfies VisioFilledArrow;
}

/**
 * The path of a line inside a pattern. Visio 16 leaves its arrowheads out, but cuts the line back for them
 * (measured for codes 1 to 45).
 */
export function cutBack(geometry: VisioGeometry, style: VisioStyle): string {
	const start = cutFor(style.startArrow, style.startArrowSize ?? 2, style);
	const end = cutFor(style.endArrow, style.endArrowSize ?? 2, style);
	if ((!start && !end) || !visioDrawsArrowheads(geometry)) return geometry.path;
	return layoutVisioArrowPath(geometry.path, start, end, geometry.ends)?.path ?? geometry.path;
}
