import { parsePath } from '../geometry/absolute-svg-path';
import { openPathPoint, type OpenPathPiece } from '../geometry/open-path';
import { spend, type PatternBudget } from './custom-pattern-budget';

export type Xy = readonly [number, number];
/** Part of a line between two distances along it, with the offset one inch to its left at each. */
interface Interval {
	s0: number;
	s1: number;
	p0: Xy;
	p1: Xy;
	o0: Xy;
	o1: Xy;
}
/** One row of a line: a straight piece or a curve. */
interface Row {
	length: number;
	straight: boolean;
	/** Directions where the row starts and ends. */
	from: Xy;
	to: Xy;
	intervals: Interval[];
}
/** A stretch of a line without a break, as a map from (distance, offset to the left) to points. */
export interface Strip {
	length: number;
	/** The stretch is one straight row: the map is a turn and a shift. */
	straight: boolean;
	/** Distances where the direction may change at once, in order. */
	joints: number[];
	at: (s: number, v: number) => Xy;
}

/** Visio breaks a pattern at a corner sharper than this (measured between 11 and 12 degrees). */
const SMOOTH = Math.cos((11.5 * Math.PI) / 180);
/** Beyond this ratio of mitre length to width a corner is not mitred. */
const MITRE_LIMIT = 10;
const left = ([x, y]: Xy): Xy => [-y, x];
const dot = (a: Xy, b: Xy) => a[0] * b[0] + a[1] * b[1];
const lerp = (a: Xy, b: Xy, t: number): Xy => [a[0] + (b[0] - a[0]) * t, a[1] + (b[1] - a[1]) * t];

function direction(from: Xy, to: Xy): Xy | undefined {
	const length = Math.hypot(to[0] - from[0], to[1] - from[1]);
	return length > 1e-9 ? [(to[0] - from[0]) / length, (to[1] - from[1]) / length] : undefined;
}
function row(piece: OpenPathPiece, budget: PatternBudget): Row | undefined {
	spend(budget, 'work', 1);
	const { from, to, controls } = piece;
	if (!controls) {
		const along = direction(from, to);
		if (!along) return undefined;
		const length = Math.hypot(to[0] - from[0], to[1] - from[1]);
		const o = left(along);
		const only = { s0: 0, s1: length, p0: from, p1: to, o0: o, o1: o };
		return { length, straight: true, from: along, to: along, intervals: [only] };
	}
	const points = [from, ...controls, to];
	const first = points.slice(1).map((point) => direction(from, point));
	const last = points.slice(0, 3).map((point) => direction(point, to));
	const start = first.find(Boolean),
		end = last.reverse().find(Boolean);
	if (!start || !end) return undefined;
	// About three degrees a step, so that the chords stay within a thousandth of the radius.
	const legs = [direction(from, controls[0]), direction(...controls), direction(controls[1], to)];
	const turns = legs.filter((leg) => leg !== undefined);
	let turn = 0;
	for (let i = 1; i < turns.length; i++)
		turn += Math.acos(Math.max(-1, Math.min(1, dot(turns[i - 1]!, turns[i]!))));
	const steps = Math.min(96, 8 + Math.ceil(turn / 0.05));
	spend(budget, 'work', steps);
	const samples = Array.from({ length: steps + 1 }, (_, i) => openPathPoint(piece, i / steps));
	const chords = samples.slice(1).map((point, i) => direction(samples[i]!, point) ?? start);
	const normal = (i: number): Xy => {
		if (i === 0) return left(start);
		if (i === steps) return left(end);
		return left(direction([0, 0], lerp(chords[i - 1]!, chords[i]!, 0.5)) ?? chords[i]!);
	};
	const intervals: Interval[] = [];
	let s = 0;
	for (let i = 0; i < steps; i++) {
		const [p0, p1] = [samples[i]!, samples[i + 1]!];
		const s1 = s + Math.hypot(p1[0] - p0[0], p1[1] - p0[1]);
		if (s1 > s) intervals.push({ s0: s, s1, p0, p1, o0: normal(i), o1: normal(i + 1) });
		s = s1;
	}
	return s > 0 ? { length: s, straight: false, from: start, to: end, intervals } : undefined;
}

/**
 * The rows of a geometry section, in the order of the line. A closed line ends where it starts and is
 * not joined there. Where the section starts again somewhere else Visio draws its pattern straight on
 * to there, also across the gap of a line jump.
 */
export function lineRows(d: string, budget: PatternBudget): Row[] {
	const rows: Row[] = [];
	let start: Xy = [0, 0],
		cursor: Xy = start;
	const add = (to: Xy, controls?: readonly [Xy, Xy]) => {
		const next = row({ from: cursor, to, move: false, ...(controls ? { controls } : {}) }, budget);
		if (next) rows.push(next);
		cursor = to;
	};
	for (const segment of parsePath(d) ?? []) {
		if (segment.t === 'Z') add(start);
		else if (segment.t === 'C')
			add(
				[segment.x, segment.y],
				[
					[segment.x1, segment.y1],
					[segment.x2, segment.y2],
				],
			);
		else {
			const to: Xy = [segment.x, segment.y];
			if (segment.t === 'L' || rows.length) add(to);
			cursor = to;
			if (segment.t === 'M') start = to;
		}
	}
	return rows;
}

/** The offset of both sides at a joint: their outlines meet there. */
function mitre(a: Row, b: Row): Xy {
	const [n1, n2] = [left(a.to), left(b.from)];
	const scale = 1 / Math.max(0.01, 1 + dot(n1, n2));
	return [(n1[0] + n2[0]) * scale, (n1[1] + n2[1]) * scale];
}

function strip(
	rows: readonly Row[],
	mitred: boolean,
	startTrim: number,
	endTrim: number,
): Strip | undefined {
	const intervals: Interval[] = [];
	const joints: number[] = [];
	let offset = -startTrim;
	for (const [index, part] of rows.entries()) {
		// A row belongs to one stretch only, so its intervals are moved in place.
		const own = part.intervals;
		for (const at of own) {
			at.s0 += offset;
			at.s1 += offset;
			intervals.push(at);
		}
		const [before, after] = [rows[index - 1], rows[index + 1]];
		if (before) {
			if (mitred) own[0]!.o0 = mitre(before, part);
			joints.push(offset);
		}
		if (after && mitred) own.at(-1)!.o1 = mitre(part, after);
		offset += part.length;
	}
	const length = offset - endTrim;
	if (!(length > 1e-9)) return undefined;
	const at = (s: number, v: number): Xy => {
		let low = 0,
			high = intervals.length - 1;
		while (low < high) {
			const middle = (low + high) >> 1;
			if (intervals[middle]!.s1 < s) low = middle + 1;
			else high = middle;
		}
		const { s0, s1, p0, p1, o0, o1 } = intervals[low]!;
		const t = (s - s0) / (s1 - s0);
		const [x, y] = lerp(p0, p1, t),
			[ox, oy] = lerp(o0, o1, t);
		return [x + ox * v, y + oy * v];
	};
	return { length, straight: rows.length === 1 && rows[0]!.straight, joints, at };
}

/**
 * The stretches of a line, cut at its corners as Visio does for a pattern of this half
 * width: with `trim` both sides of a corner end early, so that they meet at the inside of the turn;
 * with `join` the stretch goes on around it, mitred. Where a row is too short for that, or the corner
 * too sharp, the stretch simply ends in the corner. With `pass` corners do not count at all.
 */
export function lineStrips(
	rows: readonly Row[],
	halfWidth: number,
	corners: 'pass' | 'trim' | 'join',
): Strip[] {
	const strips: (Strip | undefined)[] = [];
	let from = 0,
		startTrim = 0,
		// What the corner before took from the current row.
		taken = 0;
	for (let i = 0; i < rows.length; i++) {
		const [here, next] = [rows[i]!, rows[i + 1]];
		const cos = next ? dot(here.to, next.from) : -1;
		let trim: number | undefined;
		if (next && cos < SMOOTH && corners !== 'pass') {
			const half = Math.sqrt(Math.max(0, (1 + cos) / 2));
			const wanted =
				half > 0 ? halfWidth * Math.sqrt(Math.max(0, 1 / (half * half) - 1)) : Infinity;
			if (half * MITRE_LIMIT >= 1 && here.length - taken >= wanted && next.length >= 2 * wanted)
				trim = wanted;
		}
		if (
			next &&
			(cos >= SMOOTH || corners === 'pass' || (corners === 'join' && trim !== undefined))
		) {
			taken = trim ?? 0;
			continue;
		}
		strips.push(strip(rows.slice(from, i + 1), corners !== 'pass', startTrim, trim ?? 0));
		from = i + 1;
		startTrim = taken = trim ?? 0;
	}
	return strips.filter((part) => part !== undefined);
}
