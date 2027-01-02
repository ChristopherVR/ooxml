// The view box of a mail body's drawing and the numbers in it. It reads no CSS (`svg-lengths` does), so
// the parts of the printer for masks and patterns share nothing with the reader of mail.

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

const PLAIN = /^\s*[+-]?(?:\d{1,20}(?:\.\d{0,20})?|\.\d{1,20})(?:e[+-]?\d{1,2})?\s*$/i;
/** Whether the writer and a browser read the same number from `value`. */
export const isPlain = (value: string): boolean => PLAIN.test(value);
