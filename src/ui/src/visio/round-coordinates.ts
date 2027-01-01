/**
 * Shortens the coordinates of a finished page. The drawing itself and every calculation keep theirs.
 *
 * A point may move by a millionth of an inch or so, which no zoom shows. Where such a step is made
 * larger, all digits stay: in scales and turns, which multiply it by the size of what they move; in
 * arcs, whose center comes from the radius and the ends (half a circle with a radius rounded to five
 * decimals is off by half a pixel); in dashes, which add it up; and in lines with a marker, which
 * turns with the last bit of the line.
 */

/** Decimals of an inch for the points of an outline an inch wide or more. Visio writes four. */
const OUTLINE = 5;
/** Decimals of an inch for what places, or sizes, a whole shape or text. */
const PLACE = 7;
const LONG = /(?<!\d)-?\d*\.\d{6,}(?:e[+-]?\d+)?/gi;
/**
 * Decimals of an inch for the width of a line. One of 0.75 pt is a pixel wide at 96 dpi, and a browser
 * draws a line of a pixel in another way than one that is wider by the least bit.
 */
const LINE = 9;
const PLACES = ['x', 'y', 'width', 'height', 'font-size'];

export function roundCoordinates(svg: SVGElement, root: SVGElement): void {
	/** The largest scale at which a clip is used. */
	const clips = new Map<string, number>();
	const stack: [Element, number][] = [[root, 1]];
	while (stack.length) {
		const [element, above] = stack.pop()!;
		const transform = element.getAttribute('transform');
		const scale = above * (transform ? scaleOf(transform) : 1);
		const clip = /^url\(#(.+)\)$/.exec(element.getAttribute('clip-path') ?? '')?.[1];
		if (clip) clips.set(clip, Math.max(clips.get(clip) ?? 0, scale));
		// What a transform moves is measured outside of it.
		if (transform) replace(element, 'transform', (value) => roundMoves(value, places(above)));
		for (const name of PLACES) replace(element, name, (value) => shorten(value, places(scale)));
		replace(element, 'stroke-width', (value) => shorten(value, finer(LINE, scale)));
		roundOutline(element, scale);
		if (element.localName !== 'foreignObject')
			for (const child of element.children) stack.push([child, scale]);
	}
	for (const clip of svg.querySelectorAll('defs > clipPath')) {
		const scale = clips.get(clip.id);
		if (scale && clip.getAttribute('clipPathUnits') !== 'objectBoundingBox')
			for (const path of clip.querySelectorAll('path'))
				if (!path.hasAttribute('transform')) roundOutline(path, scale);
	}
	for (const stop of svg.querySelectorAll('stop'))
		replace(stop, 'offset', (value) => shorten(value, 6));
}

function replace(element: Element, name: string, change: (value: string) => string): void {
	const value = element.getAttribute(name);
	if (value?.includes('.')) {
		const short = change(value);
		if (short !== value) element.setAttribute(name, short);
	}
}

/** A scale of nothing, or one beyond all measure, leaves the digits as they are. */
const shorten = (value: string, decimals: number) =>
	decimals <= 100
		? value.replace(LONG, (number) => String(Number(Number(number).toFixed(decimals)) + 0))
		: value;

/** The decimals for a step that is `scale` times as large on the page. */
const finer = (decimals: number, scale: number) =>
	decimals + (scale > 1 ? Math.ceil(Math.log10(scale)) : 0);
const places = (scale: number) => finer(PLACE, scale);

/** Rounds where a transform moves to, and not how it scales and turns. */
function roundMoves(transform: string, decimals: number): string {
	const matrices = [...transform.matchAll(/(?:matrix|scale|rotate|skew[XY])\(/g)].length;
	// A move before a scale is measured on the page, one after it is not.
	if (
		matrices > 1 ||
		(matrices && !/^(?:translate\([^)]*\) ?)?(?:matrix|scale|rotate)\([^)]*\)$/.test(transform))
	)
		return transform;
	return transform
		.replace(/translate\([^)]*\)/g, (move) => shorten(move, decimals))
		.replace(
			/(matrix\((?:\S+ ){4})([^)]*)/g,
			(_, turn: string, move: string) => turn + shorten(move, decimals),
		);
}

/** How much larger than in its own coordinates something is drawn, at most. */
function scaleOf(transform: string): number {
	let scale = 1;
	for (const [, name, list] of transform.matchAll(/(\w+)\(([^)]*)\)/g)) {
		const v = list!.split(/[\s,]+/).map(Number);
		if (name === 'matrix') scale *= Math.max(Math.hypot(v[0]!, v[1]!), Math.hypot(v[2]!, v[3]!));
		else if (name === 'scale') scale *= Math.max(Math.abs(v[0]!), Math.abs(v[1] ?? v[0]!));
		else if (name?.startsWith('skew')) return Infinity;
	}
	return scale;
}

function roundOutline(path: Element, scale: number): void {
	if (path.localName !== 'path' || scale === Infinity) return;
	for (const { name } of path.attributes) if (name.startsWith('marker')) return;
	replace(path, 'd', (d) => {
		const side = /^[MLCQZ\s\d.e+-]*$/.test(d) ? narrowSide(d) : 0;
		if (!side) return d;
		const size = side * scale;
		const decimals = finer(OUTLINE + Math.max(0, -Math.floor(Math.log10(size))), scale);
		return shorten(d, decimals);
	});
}

/** The shorter side of the box around the points, or the only one of a level or upright line. */
function narrowSide(d: string): number {
	let index = 0;
	const low = [Infinity, Infinity],
		high = [-Infinity, -Infinity];
	for (const [number] of d.matchAll(/[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[-+]?\d+)?/g)) {
		const axis = index++ % 2,
			value = Number(number);
		low[axis] = Math.min(low[axis]!, value);
		high[axis] = Math.max(high[axis]!, value);
	}
	const sides = [high[0]! - low[0]!, high[1]! - low[1]!].filter((side) => side > 1e-9);
	return sides.length ? Math.min(...sides) : 0;
}
