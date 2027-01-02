import { svgArcCenter } from '../../geometry/svg-path-curves';
import type { VisioStyle } from '../model';

/** An outline as its dashes run along it. */
export interface VisioDashedOutline {
	path: string;
	/** `stroke-dashoffset`: how far into the pattern the outline starts, in inches. */
	offset: number;
	/** Every part of the outline ends where it starts. */
	closed: boolean;
}

/** Enough of an outline to hold the last point of a command. */
const TAIL = 120;
const numbers = (text: string) => (text.match(/-?[\d.]+(?:e[-+]?\d+)?/gi) ?? []).map(Number);
const near = (a: readonly number[], b: readonly number[]) =>
	Math.abs(a.at(-2)! - b.at(-2)!) < 1e-7 && Math.abs(a.at(-1)! - b.at(-1)!) < 1e-7;

/**
 * Where Visio 16 starts the dashes of a line (`line-outlines-native.md`): on an open one at its
 * start, but on a closed one with its last straight piece. A curve counts as many short ones, about 64
 * to a turn. The first dash of a closed line starts half a line width later than its cap reaches, so
 * that a round or extended cap clears the end of the line.
 */
export function visioDashedOutline(
	path: string,
	{ lineWidth, lineCap = 'round' }: Pick<VisioStyle, 'lineWidth' | 'lineCap'>,
): VisioDashedOutline {
	const parts = path.split(/(?=M)/).filter((part) => part.trim());
	// Several parts in one section are open lines to Visio, each from its own start.
	if (parts.length !== 1) return { path, offset: 0, closed: false };
	const late = { round: 1, square: 0.5, butt: 0 }[lineCap] * lineWidth;
	let closed = parts.length > 0,
		last = 0;
	const result = parts.map((part) => {
		const text = part.trim();
		const shut = text.endsWith('Z');
		const open = shut ? text.slice(0, -1).trimEnd() : text;
		// Only the first and last commands are read: an outline can have a great many.
		const first = /^M[^A-Z]*/.exec(open)?.[0] ?? '';
		const at = open.search(/[A-Z][^A-Z]*$/);
		const start = numbers(first),
			to = numbers(open.slice(at));
		if (at <= 0 || start.length < 2 || to.length < 2 || !(near(start, to) || shut)) {
			closed = false;
			return text;
		}
		const before = open.slice(0, at);
		if (near(start, to) && open[at] !== 'L') {
			last = lastPiece(numbers(before.slice(-TAIL)), open[at]!, to);
			return text;
		}
		const rest = near(start, to) ? before : open;
		const from = numbers(rest.slice(-TAIL)).slice(-2);
		return `M ${from.join(' ')} L ${start.slice(0, 2).join(' ')} ${rest.slice(first.length).trimEnd()} Z`;
	});
	if (!closed) return { path: result.join(' '), offset: 0, closed: false };
	return { path: result.join(' '), offset: (result.length === 1 ? last : 0) - late, closed: true };
}

/** The length of the last short piece of a curve. */
function lastPiece(before: readonly number[], command: string, to: readonly number[]): number {
	const x = to.at(-2)!,
		y = to.at(-1)!;
	if (command === 'C') return (3 * Math.hypot(x - to[2]!, y - to[3]!)) / 16;
	if (command === 'Q') return Math.hypot(x - to[0]!, y - to[1]!) / 8;
	if (command !== 'A') return 0;
	const [fromX, fromY] = before.slice(-2);
	const arc = svgArcCenter(
		{ x: fromX!, y: fromY! },
		to[0]!,
		to[1]!,
		to[2]!,
		to[3] !== 0,
		to[4] !== 0,
		{ x, y },
	);
	if (!arc) return 0;
	const angle = arc.theta1 + arc.deltaTheta;
	return (Math.PI / 32) * Math.hypot(arc.rx * Math.sin(angle), arc.ry * Math.cos(angle));
}

/**
 * Path data in which an outline that ends where it starts is closed, for its line to be joined there.
 * Visio joins nothing where a section has several parts.
 */
export function joinedOutline(path: string): string {
	const text = path.trimEnd();
	if (text.endsWith('Z') || text.indexOf('M', 1) > 0) return path;
	const start = numbers(/^M[^A-Z]*/.exec(text)?.[0] ?? '');
	return start.length > 1 && /[A-LN-Y]/.test(text) && near(start, numbers(text.slice(-TAIL)))
		? `${text} Z`
		: path;
}

/** Visio draws nothing for a part without extent, where SVG draws a dot with round or extended caps. */
export const extendedOutline = (path: string): string =>
	path.replace(/M (\S+ \S+)(?: L \1)+(?= M|\s*$)/g, 'M $1');
