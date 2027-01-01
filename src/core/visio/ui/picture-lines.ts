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
/** A line that is a pixel wide at every size has no width of its own to enlarge. */
const PIXEL_WIDE = /\svector-effect="non-scaling-stroke"/;

/** What is known of a picture. Most have no line that is too thin. */
interface Picture {
	bytes: Uint8Array;
	thinnest: number;
	/** The picture with wider lines, by the least width. */
	wide: Map<number, Uint8Array>;
}
/** The bytes kept for pictures that are drawn again: each picture and its copies with wider lines. */
const MAX_KEPT_BYTES = 16 * 1024 * 1024;
const pictures = new WeakMap<Uint8Array, Picture>();
/** Those kept with what they hold, the one used last at the end. */
const kept = new Map<Picture, number>();

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
	if (a.length !== b.length) return false;
	for (let index = 0; index < a.length; index++) if (a[index] !== b[index]) return false;
	return true;
}

/** The picture with these bytes: every edit reads the drawing into new ones. */
function knownPicture(bytes: Uint8Array): Picture | undefined {
	let picture = pictures.get(bytes);
	if (picture) return picture;
	for (const other of kept.keys())
		if (sameBytes(other.bytes, bytes)) {
			picture = other;
			break;
		}
	if (picture) {
		picture.bytes = bytes;
		pictures.set(bytes, picture);
	}
	return picture;
}

function keep(picture: Picture): void {
	kept.delete(picture);
	let size = picture.bytes.length;
	for (const copy of picture.wide.values()) size += copy.length;
	kept.set(picture, size);
	let total = 0;
	for (const held of kept.values()) total += held;
	for (const [oldest, held] of kept) {
		if (total <= MAX_KEPT_BYTES) break;
		total -= held;
		kept.delete(oldest);
		oldest.wide.clear();
	}
}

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
	if (!STROKED.test(tag) || PIXEL_WIDE.test(tag)) return 0;
	const width = WIDTH.exec(tag)?.[1];
	return (width === undefined ? 1 : Number(width)) * scaleOf(tag);
};

/**
 * A metafile that was converted to SVG, with its lines at least `least` of its own units wide. The
 * same bytes where no line is thinner. The result is kept for the next time the picture is drawn.
 */
export function widenPictureLines(bytes: Uint8Array, least: number): Uint8Array {
	if (!(least > 0 && least < Infinity)) return bytes;
	let picture = knownPicture(bytes);
	const ready = picture && (picture.thinnest >= least ? bytes : picture.wide.get(least));
	if (ready) return ready;
	const markup = new TextDecoder().decode(bytes);
	if (!picture) {
		let thinnest = Infinity;
		for (const [tag] of markup.matchAll(TAG)) {
			const width = widthOf(tag);
			if (width > 0 && width < thinnest) thinnest = width;
		}
		picture = { bytes, thinnest, wide: new Map() };
		pictures.set(bytes, picture);
		keep(picture);
		if (thinnest >= least) return bytes;
	}
	const copy = new TextEncoder().encode(
		markup.replace(TAG, (tag) => {
			const width = widthOf(tag);
			if (!(width > 0 && width < least)) return tag;
			const wide = ` stroke-width="${Number((least / scaleOf(tag)).toPrecision(3))}"`;
			return WIDTH.test(tag) ? tag.replace(WIDTH, wide) : tag.replace(/\sstroke="/, `${wide}$&`);
		}),
	);
	picture.wide.set(least, copy);
	keep(picture);
	return copy;
}
