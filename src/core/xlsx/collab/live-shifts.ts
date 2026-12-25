// Finds the rows and columns that somebody else inserted or deleted between two states of a sheet,
// so the cells, the selection and the undo steps move along with their rows. It is a guess from
// what the rows hold: a wrong one costs more changed cells, never a wrong cell, since the cells are
// compared after the move.
import { isSpilledCell } from '../cells';
import { isCellError, type Cell, type Worksheet } from '../model';
import type { Axis, AxisShift } from '../edit/range-math';

/** More separate insertions and deletions than this on one sheet are compared cell by cell. */
const MAX_SHIFTS: Record<Axis, number> = { row: 64, col: 16 };
/** Longer texts are told apart by their start and length. */
const MAX_TEXT = 200;

/** What each line holds, as a number; lines without content are absent. */
type Lines = Map<number, number>;

function mix(hash: number, text: string): number {
	let h = hash;
	const end = Math.min(text.length, MAX_TEXT);
	for (let i = 0; i < end; i++) h = Math.imul(h ^ text.charCodeAt(i), 0x01000193);
	return Math.imul(h ^ text.length, 0x01000193);
}

/** A formula counts only as one: its text and result change when rows move elsewhere. */
function content(cell: Cell): string | undefined {
	if (isSpilledCell(cell)) return undefined;
	if (cell.formula !== undefined) return '=';
	const { value } = cell;
	if (value === null) return undefined;
	if (isCellError(value)) return `e${value.error}`;
	return `${(typeof value)[0]}${String(value)}`;
}

function linesOf(sheet: Worksheet, axis: Axis): Lines {
	const lines: Lines = new Map();
	const add = (line: number, text: string) =>
		lines.set(line, mix(lines.get(line) ?? 0x811c9dc5, text));
	const rows = [...sheet.rows.keys()].sort((a, b) => a - b);
	for (const row of rows) {
		const cells = sheet.rows.get(row)!;
		const cols = [...cells.keys()].sort((a, b) => a - b);
		for (const col of cols) {
			const text = content(cells.get(col)!);
			// The place on the other axis stays out: columns may have moved as well.
			if (text !== undefined) add(axis === 'row' ? row : col, text);
		}
	}
	return lines;
}

/** Each content that only one line has, with that line. */
function uniqueLines(lines: Lines): Map<number, number> {
	const out = new Map<number, number>();
	const repeated = new Set<number>();
	for (const [line, hash] of lines)
		if (out.has(hash)) repeated.add(hash);
		else out.set(hash, line);
	for (const hash of repeated) out.delete(hash);
	return out;
}

type Pair = readonly [from: number, to: number];

/** Lines of the older state, the last one included, of which it is not certain where they went. */
export interface UnclearLines {
	readonly axis: Axis;
	readonly first: number;
	readonly last: number;
}

export interface FoundShifts {
	/** In the order to apply them. */
	readonly shifts: AxisShift[];
	readonly unclear: UnclearLines[];
}

/** The longest run of pairs that keeps the order on both sides. */
function inOrder(pairs: readonly Pair[]): Pair[] {
	const ends: number[] = [];
	const before: number[] = Array.from({ length: pairs.length }, () => -1);
	pairs.forEach(([, to], i) => {
		let low = 0;
		let high = ends.length;
		while (low < high) {
			const middle = (low + high) >> 1;
			if (pairs[ends[middle]!]![1] < to) low = middle + 1;
			else high = middle;
		}
		if (low > 0) before[i] = ends[low - 1]!;
		ends[low] = i;
	});
	const out: Pair[] = [];
	for (let i = ends.at(-1) ?? -1; i >= 0; i = before[i]!) out.push(pairs[i]!);
	return out.reverse();
}

/**
 * The insertions and deletions that take the lines of `from` to those of `to`. None when the lines
 * did not move, or did so in another way (a sort, say). Next to an insertion or a deletion, a line
 * that is empty, has the content of another one or was changed as well can be on either side of it.
 */
export function detectShifts(from: Worksheet, to: Worksheet, axis: Axis): FoundShifts {
	const [old, now] = [linesOf(from, axis), linesOf(to, axis)];
	const known = uniqueLines(now);
	const pairs: Pair[] = [];
	for (const [hash, line] of uniqueLines(old)) {
		const at = known.get(hash);
		if (at !== undefined) pairs.push([line, at]);
	}
	pairs.sort((a, b) => a[0] - b[0]);
	const kept = inOrder(pairs);
	const still = pairs.filter(([a, b]) => a === b).length;
	if (kept.length * 2 < pairs.length || kept.length <= still) return { shifts: [], unclear: [] };
	const shifts: AxisShift[] = [];
	const unclear: UnclearLines[] = [];
	/** How far the lines were moved so far. */
	let moved = 0;
	let previous: Pair = [-1, -1];
	for (const pair of kept) {
		const count = pair[1] - pair[0] - moved;
		if (count) {
			if (shifts.length === MAX_SHIFTS[axis]) return { shifts: [], unclear: [] };
			// As far as the lines after the last known one still match, they did not move.
			let at = previous[0] + 1;
			const last = Math.min(pair[0], pair[1] - moved);
			while (at < last && old.get(at) === now.get(at + moved)) at++;
			shifts.push({ axis, at: at + moved, count });
			if (pair[0] - previous[0] > 1)
				unclear.push({ axis, first: previous[0] + 1, last: pair[0] - 1 });
			moved += count;
		}
		previous = pair;
	}
	return { shifts, unclear };
}
