import {
	openPathChord,
	openPathCircleCrossing,
	openPathPieces,
	openPathTrimmed,
	type OpenPathLocation,
	type OpenPathPiece,
} from '../geometry/open-path';
import {
	layoutVisioFilledArrowLine,
	type VisioArrowLineLayout,
	type VisioFilledArrow,
} from './filled-arrow';
import type { VisioGeometry, VisioGeometryEnd, VisioMatrix } from './model';

type Xy = readonly [number, number];

/**
 * Stem and marker anchors for set-back arrowheads on any open path: straight, routed (several
 * straight rows) or curved. Rules read from Visio 16 SVG exports and page renders (2026-12-17,
 * `scripts/office/visio/record-visio-arrow-paths.ps1`):
 *
 * - A straight end row (LineTo) is cut back along its own segment by the setback; when the
 *   segment is shorter than the setback the end keeps its full length and the glyph tip sits on
 *   it with no setback.
 * - A curved end row (ArcTo, EllipticalArcTo, NURBSTo, splines) is cut where it crosses the
 *   circle of the setback around the end, then a short straight stem runs toward the end, so the
 *   glyph lies on the chord from the cut to the end.
 * - A PolylineTo end row is never cut and its glyph sits on the end.
 * - Line caps (round, square, flat) do not change any of these setbacks.
 * - A closed outline (an ellipse or a rounded rectangle without a fill) has both ends where it
 *   starts. It is not cut, and the glyph tips meet there.
 * - A move-to before the first or after the last drawn row moves that end's glyph to its point. The
 *   line is then not cut on that side. One that repeats the end point changes nothing. A last part
 *   without extent is such a move-to.
 * - Rows that repeat the end point are passed over.
 * - Where the setbacks of a curve overlap, the line stays whole, with both glyphs on the chords they
 *   would have alone.
 *
 * Returns `undefined` when the path is malformed or has several closed parts, and when the setbacks
 * of a straight line overlap: Visio then keeps the line whole, with the tips of its full-size glyphs
 * on the ends.
 */
export function layoutVisioArrowPath(
	source: string,
	start: VisioFilledArrow | undefined,
	end: VisioFilledArrow | undefined,
	ends?: readonly [VisioGeometryEnd, VisioGeometryEnd],
): VisioArrowLineLayout | undefined {
	if (!start && !end) return undefined;
	for (const arrow of [start, end])
		if (
			arrow &&
			(!Number.isFinite(arrow.setback) ||
				!Number.isFinite(arrow.beginSetback) ||
				arrow.setback < 0 ||
				arrow.beginSetback < 0 ||
				arrow.beginSetback > arrow.setback)
		)
			return undefined;
	const line = drawnLine(source);
	if (!line) return undefined;
	const layout = layoutLine(
		line.path,
		line.pieces,
		line.closed || line.before ? undefined : start,
		line.closed || line.after ? undefined : end,
		ends,
	);
	if (!layout) return undefined;
	const moves = (points: readonly Xy[] = []) => points.map((to) => `M ${pair(to)}`);
	const path = [...moves(line.before), layout.path, ...moves(line.after).reverse()].join(' ');
	return { ...layout, path };
}

/**
 * Whether Visio 16 draws arrowheads on a geometry section: only on one that cannot be filled
 * (`NoFill` is 1), whatever its fill pattern and whether it is closed or not, and not when all its
 * rows end where they start. Measured in PNG exports,
 * `scripts/office/visio/record-visio-arrow-sizes.ps1`.
 */
export function visioDrawsArrowheads(geometry: Pick<VisioGeometry, 'path' | 'fill'>): boolean {
	if (geometry.fill) return false;
	const pieces = drawnLine(geometry.path)?.pieces;
	if (!pieces) return /[LHVCSQTAZ]/i.test(geometry.path);
	return pieces.some((piece) => piece.controls || openPathChord(piece) > 0);
}

/** Whether a stray move-to carries the glyph of this end, away from the line that is drawn. */
export function visioArrowApart(path: string, side: 'start' | 'end'): boolean {
	const line = drawnLine(path);
	return !!line && !line.closed && !!(side === 'start' ? line.before : line.after);
}

/**
 * Where a marker of `layoutVisioArrowPath` lands, as a matrix for its glyph: the glyph's tip lies
 * `setback` beyond the path's end, along the direction the path has there. A stray move-to outside
 * the drawn rows carries the marker, turned away from the point next to it: a drawn end, or another
 * stray move-to.
 * Undefined for a closed outline, which has no ends.
 */
export function visioArrowPlacement(
	path: string,
	side: 'start' | 'end',
	setback: number,
): VisioMatrix | undefined {
	const line = drawnLine(path);
	if (!line || line.closed) return undefined;
	const pieces = line.pieces.filter((piece) => piece.controls || openPathChord(piece) > 0);
	const piece = side === 'start' ? pieces[0] : pieces.at(-1);
	if (!piece) return undefined;
	const points = [piece.from, ...(piece.controls ?? []), piece.to];
	if (side === 'end') points.reverse();
	const stray = side === 'start' ? line.before : line.after;
	const outward = stray ? [...stray, ...points] : points;
	const tip = outward[0]!;
	const next = outward.find((point) => !same(point, tip));
	if (!next) return undefined;
	const length = Math.hypot(tip[0] - next[0], tip[1] - next[1]);
	const x = (tip[0] - next[0]) / length,
		y = (tip[1] - next[1]) / length;
	return [x, y, -y, x, tip[0] + x * setback, tip[1] + y * setback];
}

interface DrawnLine {
	readonly source: string;
	path: string;
	pieces: OpenPathPiece[];
	closed: boolean;
	/** Points moved to outside the drawn rows, the outermost first, when that is not the end point. */
	before?: readonly Xy[];
	after?: readonly Xy[];
}

/** The line read last: drawing one asks for it several times in a row. Not kept once that is done. */
let latest: WeakRef<DrawnLine> | undefined;

/** The drawn rows of a path as one open line, without the move-to commands around them. */
function drawnLine(source: string): DrawnLine | undefined {
	const known = latest?.deref();
	if (known?.source === source) return known;
	const line = readLine(source);
	if (line) latest = new WeakRef(line);
	return line;
}

function readLine(source: string): DrawnLine | undefined {
	const rows = source.match(/[MLHVCSQTAZmlhvcsqtaz][^MLHVCSQTAZmlhvcsqtaz]*/g) ?? [];
	const isMove = (command: string | undefined) => command?.trimStart().startsWith('M') === true;
	const repeats = (row: string, before: string) => {
		if (!/^\s*[ML]/.test(before) || !/^\s*L/.test(row)) return false;
		const [a, b] = [moveTarget(before), moveTarget(row)];
		return !!a && !!b && same(a, b);
	};
	// Rows that repeat the end point have no direction for an arrowhead.
	let begin = 1,
		end = rows.length;
	while (end - begin > 1 && repeats(rows[begin]!, rows[0]!)) begin++;
	while (end - begin > 1 && repeats(rows[end - 1]!, rows[end - 2]!)) end--;
	const commands = begin > 1 ? [rows[0]!, ...rows.slice(begin, end)] : rows.slice(0, end);
	let from = 0,
		to = commands.length;
	while (isMove(commands[from]) && isMove(commands[from + 1])) from++;
	while (to > from + 1 && isMove(commands[to - 1])) to--;
	const closed = /^z/i.test(commands[to - 1] ?? '');
	let path = commands
		.slice(from, closed ? to - 1 : to)
		.join('')
		.trim();
	let pieces = openPathPieces(path);
	if (!pieces) return undefined;
	const first = pieces[0]!.from;
	// Closing leads back to where the last part began, not to the start of the parts before it.
	const opened = pieces.filter((piece) => piece.move).at(-1)?.from ?? first;
	if (closed && !same(pieces[pieces.length - 1]!.to, opened)) {
		path += ` L ${pair(opened)}`;
		pieces = openPathPieces(path)!;
	}
	const last = pieces[pieces.length - 1]!.to;
	const line: DrawnLine = { source, path, pieces, closed };
	const before = strays(commands.slice(0, from)),
		after = strays(commands.slice(to).reverse());
	if (before && !same(before[0]!, first)) line.before = before;
	if (after && !same(after[0]!, last)) line.after = after;
	return line;
}

/** The points of move-to commands; nothing when one is malformed. */
function strays(moves: readonly string[]): Xy[] | undefined {
	const points = moves.map(moveTarget);
	return points.length && points.every((point) => !!point) ? points : undefined;
}

const same = (a: Xy, b: Xy) => Math.hypot(a[0] - b[0], a[1] - b[1]) <= 1e-9;

function moveTarget(command: string): Xy | undefined {
	const values = command
		.trim()
		.slice(1)
		.trim()
		.split(/[\s,]+/)
		.map(Number);
	const [x, y] = [values.at(-2), values.at(-1)];
	return Number.isFinite(x) && Number.isFinite(y) ? [x!, y!] : undefined;
}

function layoutLine(
	path: string,
	pieces: readonly OpenPathPiece[],
	start: VisioFilledArrow | undefined,
	end: VisioFilledArrow | undefined,
	ends: readonly [VisioGeometryEnd, VisioGeometryEnd] | undefined,
): VisioArrowLineLayout | undefined {
	if (!start && !end) return { path, startSetback: 0, endSetback: 0 };
	const first = pieces[0]!,
		last = pieces[pieces.length - 1]!;
	const kind = (side: 0 | 1, piece: OpenPathPiece): VisioGeometryEnd =>
		ends?.[side] ?? (piece.controls ? 'curve' : 'line');
	const startKind = kind(0, first),
		endKind = kind(1, last);
	// The measured straight-line layout keeps its native short-line cases.
	if (pieces.length === 1 && startKind === 'line' && endKind === 'line' && !first.controls)
		return layoutVisioFilledArrowLine(path, start, end);
	const startCut = cut(pieces, 'start', startKind, start);
	const endCut = cut(pieces, 'end', endKind, end);
	if (
		startCut &&
		endCut &&
		(startCut.at.piece > endCut.at.piece ||
			(startCut.at.piece === endCut.at.piece && startCut.at.t >= endCut.at.t))
	) {
		// The path runs from each glyph to the end it points at before it follows the line.
		const back = (cut: Cut) => [cut.anchor, cut.at.point].map(pair);
		const tail = back(endCut).reverse();
		return {
			path: `M ${[...back(startCut), pair(first.from)].join(' L ')} ${path.replace(FIRST_MOVE, '')} L ${tail.join(' L ')}`,
			startSetback: startCut.setback,
			endSetback: endCut.setback,
		};
	}
	// Commands the cuts do not touch are copied unchanged (a line jump's arc stays an arc).
	let data = openPathTrimmed(path, pieces, startCut?.at, endCut?.at);
	if (startCut) {
		// A short stem from the marker anchor to the cut: the glyph's axis and the line's start.
		const head = `M ${pair(startCut.anchor)} L ${pair(startCut.at.point)}`;
		data = `${head} ${data.replace(/^M \S+ \S+ /, '')}`;
	}
	if (endCut && endCut.anchor !== endCut.at.point) data += ` L ${pair(endCut.anchor)}`;
	return {
		path: data,
		startSetback: startCut ? startCut.setback : 0,
		endSetback: endCut ? endCut.setback : 0,
	};
}

/** The move-to that opens the data of a path. */
const FIRST_MOVE = /^\s*M[^A-Za-z]*/;

interface Cut {
	at: OpenPathLocation;
	/** Where the path now ends and the marker is anchored. */
	anchor: Xy;
	/** Distance from the anchor to the glyph tip (the marker's reference offset). */
	setback: number;
}

function cut(
	pieces: readonly OpenPathPiece[],
	side: 'start' | 'end',
	kind: VisioGeometryEnd,
	arrow: VisioFilledArrow | undefined,
): Cut | undefined {
	if (!arrow || kind === 'polyline' || arrow.setback === 0) return undefined;
	const piece = side === 'start' ? pieces[0]! : pieces[pieces.length - 1]!;
	const tip = side === 'start' ? piece.from : piece.to;
	// A straight end row is cut along its own segment only.
	if (kind === 'line' && !piece.controls && openPathChord(piece) <= arrow.setback) return undefined;
	const at = openPathCircleCrossing(pieces, side, arrow.setback, kind === 'line' ? 1 : Infinity);
	if (at === 'inside') return undefined;
	// The end of a straight row stops at the setback; every other cut keeps a stem toward the tip.
	if (side === 'end' && kind === 'line') return { at, anchor: at.point, setback: arrow.setback };
	const dx = at.point[0] - tip[0],
		dy = at.point[1] - tip[1];
	const length = Math.hypot(dx, dy) || 1;
	const anchor: Xy = [
		tip[0] + (dx / length) * arrow.beginSetback,
		tip[1] + (dy / length) * arrow.beginSetback,
	];
	return { at, anchor, setback: arrow.beginSetback };
}

const text = (n: number) => {
	const rounded = Math.round(n * 1e9) / 1e9;
	return String(rounded === 0 ? 0 : rounded);
};
const pair = ([x, y]: Xy) => `${text(x)} ${text(y)}`;
