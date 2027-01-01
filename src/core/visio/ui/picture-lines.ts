/**
 * The least width of a line in an embedded metafile, in inches at the size the picture is shown: 0.25
 * pt. Windows paints no line thinner than a pixel, so old pictures save lines of a hundredth of a
 * millimeter and were only ever seen with clear ones. At their own width they vanish in a browser.
 * Wider than this, the lines of small and dense pictures, such as servers, run into each other.
 */
export const PICTURE_LINE_WIDTH = 0.25 / 72;

// Each stops at the next tag, bracket or quote, or a damaged picture could take minutes.
const TAG = /<[a-z][^<>]*>/gi;
const STROKED = /\sstroke="(?!none")/;
const WIDTH = /\sstroke-width="([^"]*)"/;
const MATRIX = /\stransform="matrix\(([^()"]*)\)"/;
/** The thinnest line of each picture, as most have none that is too thin. */
const thinnest = new WeakMap<Uint8Array, number>();

/** How much the transform of a line enlarges it: the converter keeps that of a pen with the line. */
function scaleOf(tag: string): number {
	const matrix = MATRIX.exec(tag)?.[1];
	if (matrix === undefined) return 1;
	const [a, b, c, d] = matrix
		.trim()
		.split(/[\s,]+/)
		.map(Number);
	return Math.sqrt(Math.abs(a! * d! - b! * c!));
}
/** The width of a line in the units of the picture, and 0 for what is none. */
const widthOf = (tag: string): number => {
	if (!STROKED.test(tag)) return 0;
	const width = WIDTH.exec(tag)?.[1];
	return (width === undefined ? 1 : Number(width)) * scaleOf(tag);
};

/**
 * A metafile that was converted to SVG, with its lines at least `least` of its own units wide. The
 * same bytes where no line is thinner.
 */
export function widenPictureLines(bytes: Uint8Array, least: number): Uint8Array {
	const known = thinnest.get(bytes);
	if (!(least > 0 && least < Infinity) || (known !== undefined && known >= least)) return bytes;
	const markup = new TextDecoder().decode(bytes);
	if (known === undefined) {
		let found = Infinity;
		for (const [tag] of markup.matchAll(TAG)) {
			const width = widthOf(tag);
			if (width > 0 && width < found) found = width;
		}
		thinnest.set(bytes, found);
		if (found >= least) return bytes;
	}
	return new TextEncoder().encode(
		markup.replace(TAG, (tag) => {
			const width = widthOf(tag);
			if (!(width > 0 && width < least)) return tag;
			const wide = ` stroke-width="${Number((least / scaleOf(tag)).toPrecision(3))}"`;
			return WIDTH.test(tag) ? tag.replace(WIDTH, wide) : tag.replace(/\sstroke="/, `${wide}$&`);
		}),
	);
}
