// Lengths of a mail body's drawing as plain numbers in user units, which is all the PDF writer
// reads: units are worked out, and percentages against the view they are in.

import { cssLength } from './css-values';

/** Width, height and mean side of the view box that percentages are of. */
export type Box = readonly [width: number, height: number, mean: number];

export const viewBox = (width: number, height: number): Box => [
	width,
	height,
	Math.sqrt((width * width + height * height) / 2),
];

/** The size of an element's view box, when it has a valid one. */
export function viewSize(element: Element): Box | undefined {
	const view = (element.getAttribute('viewBox') ?? '')
		.trim()
		.split(/[\s,]+/)
		.map(Number);
	const valid = view.length === 4 && view.every(Number.isFinite) && view[2]! > 0 && view[3]! > 0;
	return valid ? viewBox(view[2]!, view[3]!) : undefined;
}

/** What percentages within a nested `<svg>` with plain sides are of. */
export const innerView = (element: Element, outer: Box): Box =>
	viewSize(element) ??
	viewBox(
		Number(element.getAttribute('width') ?? outer[0]),
		Number(element.getAttribute('height') ?? outer[1]),
	);

/** A length in user units (pixels); `em` against `size` pixels. */
export const pixels = (value: string, size: number): string => {
	const points = cssLength(value, size * 0.75);
	return points === undefined ? value : `${Math.round((points / 0.75) * 1000) / 1000}`;
};

const PERCENT = /^\s*([+-]?(?:\d{1,9}(?:\.\d{0,12})?|\.\d{1,12}))%\s*$/;
export const percent = (value: string): number | undefined => {
	const match = PERCENT.exec(value);
	return match ? Number(match[1]) / 100 : undefined;
};

const PLAIN = /^\s*[+-]?(?:\d{1,20}(?:\.\d{0,20})?|\.\d{1,20})(?:e[+-]?\d{1,2})?\s*$/i;
/** Whether the writer and a browser read the same number from `value`. */
export const isPlain = (value: string): boolean => PLAIN.test(value);

/** The side of the view box a percentage is of: its width, its height or their mean. */
const SIDES: Readonly<Record<string, 0 | 1 | 2>> = {
	x: 0,
	y: 1,
	width: 0,
	height: 1,
	cx: 0,
	cy: 1,
	rx: 0,
	ry: 1,
	r: 2,
	x1: 0,
	y1: 1,
	x2: 0,
	y2: 1,
};

/**
 * Writes the sides and places of `element` as plain numbers. Returns whether some were shares of the
 * view, and whether one could not be read.
 */
export function plainLengths(
	element: Element,
	box: Box,
	size: number,
): { shares: boolean; unread: boolean } {
	const found = { shares: false, unread: false };
	for (const { name, value } of Array.from(element.attributes)) {
		const side = Object.hasOwn(SIDES, name) ? SIDES[name] : undefined;
		if (side === undefined || isPlain(value)) continue;
		const share = percent(value);
		// `rem` is not known here: it is of the page's own text.
		const length = share === undefined ? (/rem/i.test(value) ? value : pixels(value, size)) : '';
		if (share !== undefined) {
			element.setAttribute(name, `${box[side] * share}`);
			found.shares = true;
		} else if (isPlain(length)) element.setAttribute(name, length);
		else found.unread = true;
	}
	return found;
}
