// Which rows or columns of a sheet hold another item than before, since a version inserted, deleted
// or sorted them. A saved file does not say so. It shows in content that left its place and is at
// another place of the same column (or row) now.
import { MAX_COL, MAX_ROW } from '../address';

/** One value of a row (or column) in the base and in a version. */
export interface LineValue {
	line: number;
	/** Its column (or row), and what it is there: only values of one kind and place compare. */
	at: number;
	kind: 'cell' | 'note' | 'style' | 'size';
	before: string | undefined;
	after: string | undefined;
}
export type Span = readonly [first: number, last: number];

type Side = 'before' | 'after';
const isText = (content: string | undefined) => !!content?.startsWith('string ');
const isContent = ({ kind }: LineValue) => kind === 'cell' || kind === 'note';
const placeOf = ({ kind, at }: LineValue) => `${kind} ${at}`;
const idOf = (value: LineValue, side: Side) => `${placeOf(value)}\n${value[side]}`;
const isAt = (value: number, span: Span | undefined) =>
	!!span && value >= span[0] && value <= span[1];

/** Each value that a side has, by its place; and each two neighbouring ones of a line together. */
function tracesOf(changed: readonly LineValue[], side: Side) {
	const single = new Set<string>();
	const pairs = new Map<string, number[]>();
	const last = new Map<number, string>();
	for (const value of changed) {
		if (value[side] === undefined) continue;
		const own = idOf(value, side);
		single.add(own);
		if (!isContent(value)) continue;
		const previous = last.get(value.line);
		last.set(value.line, own);
		if (previous === undefined) continue;
		const lines = pairs.get(`${previous}\n${own}`);
		if (lines) lines.push(value.line);
		else pairs.set(`${previous}\n${own}`, [value.line]);
	}
	return { single, pairs };
}

/** Which values only one line has, in a place where most lines differ (names, ids, amounts). */
function uniqueValues(values: readonly LineValue[]): (value: LineValue, side: Side) => boolean {
	const counts = new Map<string, number>();
	const places = new Map<string, { total: number; unique: number }>();
	const present = values.filter(({ before }) => before !== undefined);
	for (const value of present)
		counts.set(idOf(value, 'before'), (counts.get(idOf(value, 'before')) ?? 0) + 1);
	for (const value of present) {
		const place = places.get(placeOf(value)) ?? { total: 0, unique: 0 };
		place.total++;
		if (counts.get(idOf(value, 'before')) === 1) place.unique++;
		places.set(placeOf(value), place);
	}
	return (value, side) => {
		const place = places.get(placeOf(value));
		return counts.get(idOf(value, side)) === 1 && !!place && place.unique * 2 > place.total;
	};
}

/** The places where the changed values, three or more, almost all are ones of another line. */
function shuffledPlaces(
	changed: readonly LineValue[],
	isMoved: (value: LineValue, side: Side) => boolean,
): ReadonlySet<string> {
	const out = new Set<string>();
	for (const side of ['before', 'after'] as const) {
		const places = new Map<string, { total: number; moved: number }>();
		for (const value of changed) {
			if (!isContent(value) || value[side] === undefined) continue;
			const place = places.get(placeOf(value)) ?? { total: 0, moved: 0 };
			place.total++;
			if (isMoved(value, side)) place.moved++;
			places.set(placeOf(value), place);
		}
		for (const [place, { total, moved }] of places)
			if (total >= 3 && moved * 4 >= total * 3) out.add(place);
	}
	return out;
}

/**
 * The first and last line that can hold a moved item, or none; a shift goes on to the last line of
 * the sheet. `values` are in order of `at` within each line.
 */
export function movedSpan(values: readonly LineValue[], isColumns: boolean): Span | undefined {
	const changed = values.filter(({ before, after }) => before !== after);
	const [gone, come] = [tracesOf(changed, 'before'), tracesOf(changed, 'after')];
	const isTraced = (value: LineValue, side: Side) =>
		value[side] !== undefined && (side === 'before' ? come : gone).single.has(idOf(value, side));
	const traces = changed.filter((value) => isTraced(value, 'before') || isTraced(value, 'after'));
	if (!traces.length) return undefined;

	const isUnique = uniqueValues(values);
	const isName = (value: LineValue, side: Side) => isText(value[side]) && isUnique(value, side);
	const shuffled = shuffledPlaces(
		changed,
		(value, side) => isTraced(value, side) && isUnique(value, side),
	);
	// A line that kept its name is the same item: two numbers or states that were changed to each
	// other's value are edits there. Only another name, two values together or a whole column (or row)
	// of them show a move.
	const anchored = new Set(
		values.flatMap((value) =>
			value.before === value.after && isName(value, 'before') ? [value.line] : [],
		),
	);
	const moved = new Set(
		traces
			.filter(
				(value) =>
					!anchored.has(value.line) ||
					shuffled.has(placeOf(value)) ||
					(isTraced(value, 'before') && isName(value, 'before')) ||
					(isTraced(value, 'after') && isName(value, 'after')),
			)
			.map(({ line }) => line),
	);
	for (const [pair, lines] of gone.pairs)
		for (const line of come.pairs.has(pair) ? [...lines, ...come.pairs.get(pair)!] : [])
			moved.add(line);
	if (!moved.size) return undefined;

	const [old, now] = [new Set<number>(), new Set<number>()];
	for (const value of values.filter(isContent)) {
		if (value.before !== undefined) old.add(value.line);
		if (value.after !== undefined) now.add(value.line);
	}
	let first = Infinity;
	let last = 0;
	for (const line of moved) {
		first = Math.min(first, line);
		last = Math.max(last, line);
	}
	// Blank lines next to a shift moved too, unseen.
	const isShifted = (line: number) => !old.has(line) || !now.has(line);
	if (isShifted(first)) while (first > 0 && !old.has(first - 1)) first--;
	if (isShifted(last)) {
		let next = (isColumns ? MAX_COL : MAX_ROW) + 1;
		for (const line of old) if (line > last && line < next) next = line;
		last = next - 1;
	}
	return [first, last];
}

/**
 * Lines that lost their item without a trace of it elsewhere. A row is another item when it is empty
 * or most of it, a text included, changed; a column when it is empty or its heading and most of it
 * changed. A line with one value that has another value now is an edited cell. What a move of the
 * other axis changed (`moved`) says nothing.
 */
export function replacedLines(
	values: readonly LineValue[],
	isColumns: boolean,
	moved: Span | undefined,
): ReadonlySet<number> {
	const lines = new Map<number, { before: LineValue[]; isLeft: boolean }>();
	const known = values.filter((value) => isContent(value) && !isAt(value.at, moved));
	for (const { line, before, after } of known)
		if (before !== after) lines.set(line, { before: [], isLeft: false });
	for (const value of known) {
		const entry = lines.get(value.line);
		if (value.before !== undefined) entry?.before.push(value);
		if (entry && value.after !== undefined) entry.isLeft = true;
	}
	const out = new Set<number>();
	for (const [line, { before, isLeft }] of lines) {
		const lost = before.filter((value) => value.before !== value.after);
		const hasText = (list: readonly LineValue[]) => list.some((value) => isText(value.before));
		const isReplaced =
			before.length < 2
				? before.length === 1 && !isLeft && !isColumns
				: lost.length * 2 > before.length &&
					(!isLeft ||
						(isColumns
							? lost.includes(before[0]!) && isText(before[0]!.before)
							: hasText(lost) || !hasText(before)));
		if (isReplaced) out.add(line);
	}
	return out;
}
