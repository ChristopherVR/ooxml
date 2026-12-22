/**
 * collaboration-grid-match.ts: find the rows and columns of a table or of chart data in two later
 * versions of it (see collaboration-rebase-grid.ts).
 */
import { deepEqual } from '../../../opc/model-equality';
import type { Alignment } from './collaboration-align';
import { align, pairGaps } from './collaboration-align';

export type Rec = Record<string, unknown>;
export interface Kind {
	header: string;
	rows: string;
	/** The fields of a row that hold one item for each column, and what one without a value has. */
	lists: Readonly<Record<string, unknown>>;
	/** The fields of a row that hold items for some columns, each naming its column in `idx`. */
	points: readonly string[];
}
export const close = (a: unknown, b: unknown): boolean =>
	typeof a === 'number' && typeof b === 'number' && Math.abs(a - b) < 1e-9;

/** Comparisons of cells one search may make: a collaborator decides how large a table is. */
const MAX_COMPARISONS = 4_000_000;

export const listOf = (value: unknown, key: string): readonly unknown[] => {
	const list = (value as Rec | undefined)?.[key];
	return Array.isArray(list) ? list : [];
};

export interface Grid {
	value: Rec;
	header: readonly unknown[];
	rows: readonly Rec[];
	columns: number;
	/** What each cell says, by row; '' for nothing. */
	texts: string[][];
	/** The categories of a chart. The headings of a table are its first row. */
	heads?: string[];
}

export function gridOf(value: Rec, kind: Kind): Grid {
	const header = listOf(value, kind.header);
	const rows = listOf(value, kind.rows) as readonly Rec[];
	const lengths = rows.flatMap((row) =>
		Object.keys(kind.lists).map((key) => listOf(row, key).length),
	);
	const columns = lengths.reduce((most, length) => Math.max(most, length), header.length);
	const said = (item: unknown): string => {
		const text = typeof item === 'object' && item !== null ? (item as Rec).text : item;
		return text === undefined || text === null || text === 0 || text === false ? '' : String(text);
	};
	const texts = rows.map((row) => {
		const lists = Object.keys(kind.lists).map((key) => listOf(row, key));
		return Array.from({ length: columns }, (_, column) => {
			const parts = lists.map((list) => said(list[column]));
			return parts.some(Boolean) ? parts.join('\u0000') : '';
		});
	});
	return {
		value,
		header,
		rows,
		columns,
		texts,
		...(kind.header === 'categories' ? { heads: header.map(said) } : {}),
	};
}

/** Every item is where it was. */
const inPlace = (count: number): Alignment => ({
	to: Array.from({ length: count }, (_, index) => index),
	options: (index) => [index],
	gaps: [],
	guessed: true,
});

/** `align`, with equal ends left out when both lists are as long, and at all when they are huge. */
function alignLists(
	base: number,
	next: number,
	cost: number,
	same: (from: number, to: number) => boolean,
	score: (from: number, to: number) => number,
	prefer: (from: number, to: number) => number,
): Alignment | undefined {
	let [start, end] = [0, 0];
	if (base === next || base * next * cost > MAX_COMPARISONS) {
		const least = Math.min(base, next);
		while (start < least && same(start, start)) {
			start++;
		}
		while (end < least - start && same(base - 1 - end, next - 1 - end)) {
			end++;
		}
	}
	const [old, now] = [base - start - end, next - start - end];
	const place = (index: number): number => (index < start ? index : index + next - base);
	const inside = (index: number): boolean => index >= start && index < base - end;
	if (old * now * cost > MAX_COMPARISONS) {
		return base === next ? inPlace(base) : undefined;
	}
	const found = align(
		old,
		now,
		(from, to) => score(from + start, to + start),
		(from, to) => prefer(from + start, to + start),
	);
	const moved = (to: number | undefined): number | undefined =>
		to === undefined ? undefined : to + start;
	return {
		to: Array.from({ length: base }, (_, index) =>
			inside(index) ? moved(found.to[index - start]) : place(index),
		),
		options: (index) => (inside(index) ? found.options(index - start).map(moved) : [place(index)]),
		gaps: found.gaps.map((gap) => ({
			base: gap.base.map((index) => index + start),
			next: gap.next.map((index) => index + start),
		})),
	};
}

export interface Version {
	grid: Grid;
	rows: Alignment;
	columns: Alignment;
}

/** What a row says, whichever columns it says it in. */
function wordsOf(grid: Grid): string[][] {
	return grid.rows.map((row, index) => {
		const name = typeof row.name === 'string' ? [`name ${row.name}`] : [];
		return [...name, ...grid.texts[index]!.filter((text) => text !== '')];
	});
}

/**
 * Finds the rows and columns of `base` in `next`. As many as possible of those that say the very
 * same are kept, and only then those that are alike: a table of "Yes" has many rows that are alike. Between equal answers those win that keep what
 * `changed` says somebody else edited.
 */
function versionOf(
	base: Grid,
	next: Grid,
	changed: { row: (row: number) => boolean; column: (column: number) => boolean },
): Version | undefined {
	const [words, newWords] = [wordsOf(base), wordsOf(next)];
	const counts = words.map((row) => {
		const count = new Map<string, number>();
		row.forEach((word) => count.set(word, (count.get(word) ?? 0) + 1));
		return count;
	});
	const kept = (base.columns + 2) * (Math.min(base.rows.length, next.rows.length) + 1);
	const rows = alignLists(
		base.rows.length,
		next.rows.length,
		base.columns + 1,
		(from, to) =>
			deepEqual(base.texts[from], next.texts[to]) && deepEqual(words[from], newWords[to]),
		(from, to) => {
			const [old, now] = [words[from]!, newWords[to]!];
			if (old.length === 0) {
				// A blank row may have been filled in.
				return now.length === 0 ? 1 : 0;
			}
			if (deepEqual(old, now)) {
				return kept;
			}
			// More than half of it has to be the same; the first cell often says which row it is.
			const left = new Map(counts[from]);
			let shared = 0;
			for (const word of now) {
				const count = left.get(word) ?? 0;
				shared += count > 0 ? 1 : 0;
				left.set(word, count - 1);
			}
			const first = base.texts[from]![0];
			const named = first && first === next.texts[to]![0] ? 1 : 0;
			return 2 * shared - Math.max(old.length, now.length) + named;
		},
		(row, to) => (changed.row(row) ? 2 : 0) + (row === to ? 1 : 0),
	);
	if (!rows) {
		return undefined;
	}
	pairGaps(rows);

	const lines = rows.to.flatMap((to, from) =>
		to === undefined
			? []
			: [
					{
						old: base.texts[from]!,
						now: next.texts[to]!,
						weight: from === 0 && !base.heads ? 2 : 1,
					},
				],
	);
	if (base.heads && next.heads) {
		lines.push({ old: base.heads, now: next.heads, weight: 2 });
	}
	// The rarer a value is in its row, the more it says about its column.
	const weights = lines.map(({ old, weight }) => {
		const count = new Map<string, number>();
		old.forEach((text) => count.set(text, (count.get(text) ?? 0) + 1));
		return old.map((text) =>
			text === ''
				? 0
				: weight * Math.round((10 * (old.length + 1 - count.get(text)!)) / old.length),
		);
	});
	const most = 40 * lines.length * (Math.min(base.columns, next.columns) + 1);
	const same = (from: number, to: number): boolean =>
		lines.every(({ old, now }) => old[from] === now[to]);
	const columns = alignLists(
		base.columns,
		next.columns,
		lines.length,
		same,
		(from, to) => {
			if (same(from, to)) {
				return lines.some(({ old }) => old[from]) ? most : 1;
			}
			let score = 0;
			lines.forEach(({ old, now }, line) => {
				if (old[from] && now[to]) {
					score += old[from] === now[to] ? weights[line]![from]! : -weights[line]![from]!;
				}
			});
			return 2 * score;
		},
		// A column keeps its width beside a new one, which tells equal columns apart.
		(column, to) =>
			(changed.column(column) ? 1 : 0) +
			(close(base.header[column], next.header[to]) ? 2 : 0) +
			(column === to ? 1 : 0),
	);
	if (!columns) {
		return undefined;
	}
	pairGaps(columns);
	return { grid: next, rows, columns };
}

export const isMoved = (found: Alignment, next: number): boolean =>
	found.to.length !== next || found.to.some((to, index) => to !== index);

/** The cells of a row or column, for telling whether it is still the same one. */
type Cells = (index: number) => readonly string[];

/** Whether a text is still there, or only got longer or shorter at one end: "Cost", "Cost total". */
function lives(old: string, now: string): boolean {
	if (old === '' || now === '') {
		return false;
	}
	const [short, long] = old.length < now.length ? [old, now] : [now, old];
	const digits = (text: string): string => text.replace(/\D/gu, '');
	return (long.startsWith(short) || long.endsWith(short)) && digits(long) === digits(short);
}

/**
 * Whether it is sure where each item went that somebody else `changed`. One that said something of
 * which nothing is left may as well be gone, and what is there now another. `count` is how many
 * items there are now. `isUndo`: nor may an equal item be gone, which could be the one to change back.
 */
function isCertain(
	found: Alignment,
	count: number,
	changed: (index: number) => boolean,
	old: Cells,
	now: Cells,
	isUndo: boolean,
): boolean {
	const isBlank = (cells: readonly string[]): boolean => cells.every((text) => text === '');
	const allOf = (cells: readonly string[]): string => cells.join('\u0001');
	const before = found.to.map((_, index) => old(index));
	const after = Array.from({ length: count }, (_, place) => now(place));
	const from = new Map(found.to.map((to, index) => [to, index]));
	const same = (index: number, place: number): boolean => deepEqual(before[index], after[place]);
	// What a cell says tells an item from the others when none of them says it there.
	const said = new Map<string, number>();
	before.forEach((cells) =>
		cells.forEach((text, at) => said.set(`${at} ${text}`, (said.get(`${at} ${text}`) ?? 0) + 1)),
	);
	/** What is said by items now that are not just as they were. */
	const others = new Set<string>();
	after.forEach((cells, place) => {
		const index = from.get(place);
		if (index === undefined || !same(index, place)) {
			others.add(allOf(cells));
			cells.forEach((text, at) => others.add(`${at} ${text}`));
		}
	});
	/** Blank items beside a new one that is not: the new one may be one of them, filled in. */
	const unsure = new Set<number>();
	for (const order of count === before.length
		? []
		: [[...after.keys()], [...after.keys()].reverse()]) {
		let isBeside = false;
		for (const place of order) {
			if (!isBlank(after[place]!)) {
				isBeside = !from.has(place);
			} else if (isBeside) {
				unsure.add(place);
			}
		}
	}
	const inGap = new Map(
		found.gaps.flatMap((gap) => gap.base.map((index) => [index, gap] as const)),
	);
	const gone = new Set(
		isUndo ? before.flatMap((cells, at) => (found.to[at] === undefined ? [allOf(cells)] : [])) : [],
	);
	return before.every((cells, index) => {
		const to = found.to[index];
		if (changed(index) && to !== undefined && gone.has(allOf(cells))) {
			return false;
		}
		if (!changed(index) || (to !== undefined && same(index, to) && !unsure.has(to))) {
			return true;
		}
		const blank = isBlank(cells);
		const own = cells.flatMap((text, at) =>
			text !== '' && said.get(`${at} ${text}`) === 1 ? [at] : [],
		);
		if (found.guessed || (!blank && to === undefined && others.has(allOf(cells)))) {
			return false;
		}
		if (to === undefined) {
			// Taken out, unless it is one of several new ones in its place, or moved and changed.
			return !inGap.get(index)?.next.length && !own.some((at) => others.has(`${at} ${cells[at]}`));
		}
		if (blank) {
			return count === before.length && found.options(index).length < 2;
		}
		const cellsNow = after[to]!;
		if (own.length > 0 && cells[own[0]!] === cellsNow[own[0]!]) {
			return true;
		}
		const places = own.length > 0 ? own : [...cells.keys()];
		return (
			!others.has(allOf(cells)) &&
			!own.some((at) => cells[at] !== cellsNow[at] && others.has(`${at} ${cells[at]}`)) &&
			places.some((at) => lives(cells[at]!, cellsNow[at]!)) &&
			found.options(index).length < 2
		);
	});
}

/** Which rows and columns `next` edited, by their place in the base. */
function changesIn(base: Grid, next: Version, kind: Kind): { rows: boolean[]; columns: boolean[] } {
	const fields = [...Object.keys(kind.lists), ...kind.points];
	const rows = base.rows.map(() => false);
	const columns = Array.from({ length: base.columns }, () => false);
	/** The items of a row by column. */
	const itemsOf = (row: Rec, key: string): ((column: number | undefined) => unknown) => {
		const list = listOf(row, key);
		if (!kind.points.includes(key)) {
			return (column) => (column === undefined ? undefined : list[column]);
		}
		const points = new Map(
			list.map((item) => [(item as Rec | undefined)?.idx, { ...(item as Rec), idx: 0 }]),
		);
		return (column) => points.get(column);
	};
	base.rows.forEach((row, index) => {
		const to = next.rows.to[index];
		const now = to === undefined ? undefined : next.grid.rows[to];
		if (!now || deepEqual(row, now)) {
			return;
		}
		rows[index] = true;
		for (const key of fields) {
			const [old, own] = [itemsOf(row, key), itemsOf(now, key)];
			for (let column = 0; column < base.columns; column++) {
				columns[column] ||= !deepEqual(old(column), own(next.columns.to[column]));
			}
		}
	});
	columns.forEach((_, column) => {
		const place = next.columns.to[column];
		columns[column] =
			place !== undefined &&
			(columns[column]! || !deepEqual(base.header[column], next.grid.header[place]));
	});
	return { rows, columns };
}

/**
 * Whether `theirs` has no longer a row or column of `base` in which `mine` changed something. Rows
 * are only taken out while all columns stayed, and the other way round (`matchBoth`).
 */
export function takesChanged(kind: Kind, base: Grid, mine: Version, theirs: Version): boolean {
	const { grid } = mine;
	const isTaken = (own: Alignment, other: Alignment, index: number): boolean =>
		own.to[index] !== undefined && other.to[index] === undefined;
	const inColumn = (row: Rec, column: number): unknown[] => [
		...Object.keys(kind.lists).map((key) => listOf(row, key)[column]),
		...kind.points.map((key) => listOf(row, key).find((item) => (item as Rec)?.idx === column)),
	];
	return (
		base.rows.some(
			(row, index) =>
				isTaken(mine.rows, theirs.rows, index) && !deepEqual(row, grid.rows[mine.rows.to[index]!]),
		) ||
		mine.columns.to.some(
			(_, index) =>
				isTaken(mine.columns, theirs.columns, index) &&
				(base.heads?.[index] !== grid.heads?.[index] ||
					base.rows.some(
						(row, at) => !deepEqual(inColumn(row, index), inColumn(grid.rows[at]!, index)),
					)),
		)
	);
}

/**
 * Both versions with every row and column where it was, to undo in `local` the change from `room` to
 * `base`: undefined when the count of either differs anywhere, and when the change is in several rows
 * and columns, since it may have moved them. Nor may `local` differ elsewhere, but for blank cells
 * filled beside the change: a row taken out and another put in leave the count as it was.
 */
export function matchByPlace(base: Grid, local: Grid, room: Grid): [Version, Version] | undefined {
	if (
		[local, room].some(
			(grid) => grid.rows.length !== base.rows.length || grid.columns !== base.columns,
		)
	) {
		return undefined;
	}
	const linesOf = ({ texts, heads }: Grid): string[][] => [...texts, ...(heads ? [heads] : [])];
	const before = linesOf(room);
	const now = linesOf(local);
	const columns = new Set<number>();
	let lines = 0;
	let isSame = true;
	linesOf(base).forEach((line, index) => {
		const changed = line.flatMap((text, column) =>
			text === before[index]![column] ? [] : [column],
		);
		lines += changed.length > 0 ? 1 : 0;
		changed.forEach((column) => columns.add(column));
		isSame &&= line.every(
			(text, column) =>
				text === now[index]![column] ||
				(changed.length > 0 && (text === '' || changed.includes(column))),
		);
	});
	const inBase = { rows: inPlace(base.rows.length), columns: inPlace(base.columns) };
	return !isSame || Math.min(lines, columns.size) > 1
		? undefined
		: [
				{ grid: local, ...inBase },
				{ grid: room, ...inBase },
			];
}

/**
 * The matches of both versions, or undefined when they cannot be put together. `isUndo`: `room` is
 * what an undo in `local` goes back to.
 */
export function matchBoth(
	kind: Kind,
	base: Grid,
	local: Grid,
	room: Grid,
	isUndo = false,
): [Version, Version] | undefined {
	const nothing = { row: () => false, column: () => false };
	const first = [versionOf(base, local, nothing), versionOf(base, room, nothing)];
	if (!first[0] || !first[1]) {
		return undefined;
	}
	const result = [first[0], first[1]] as [Version, Version];
	for (const side of [0, 1] as const) {
		const edits = changesIn(base, result[1 - side]!, kind);
		const changed = {
			row: (row: number) => edits.rows[row] === true,
			column: (column: number) => edits.columns[column] === true,
		};
		const { grid } = result[side];
		const found = versionOf(base, grid, changed);
		if (!found) {
			return undefined;
		}
		result[side] = found;
		const matched = ({ to }: Alignment): { from: number; to: number }[] =>
			to.flatMap((place, from) => (place === undefined ? [] : [{ from, to: place }]));
		const [inBase, stayed] = [matched(found.rows), matched(found.columns)];
		const columnOf =
			({ texts, heads }: Grid, key: 'from' | 'to'): Cells =>
			(column) => [
				...(heads ? [heads[column] ?? ''] : []),
				...inBase.map((row) => texts[row[key]]![column] ?? ''),
			];
		const rowOf =
			({ rows, texts }: Grid, key: 'from' | 'to'): Cells =>
			(row) => [
				typeof rows[row]!.name === 'string' ? rows[row]!.name : '',
				...stayed.map((column) => texts[row]![column[key]] ?? ''),
			];
		if (
			!isCertain(
				found.rows,
				grid.rows.length,
				changed.row,
				rowOf(base, 'from'),
				rowOf(grid, 'to'),
				isUndo && side === 0,
			) ||
			!isCertain(
				found.columns,
				grid.columns,
				changed.column,
				columnOf(base, 'from'),
				columnOf(grid, 'to'),
				isUndo && side === 0,
			)
		) {
			return undefined;
		}
	}
	const [mine, theirs] = result.map((side) => ({
		rows: isMoved(side.rows, side.grid.rows.length),
		columns: isMoved(side.columns, side.grid.columns),
	})) as [{ rows: boolean; columns: boolean }, { rows: boolean; columns: boolean }];
	const crossed =
		(mine.columns && (theirs.columns || theirs.rows)) || (theirs.columns && mine.rows);
	return crossed ? undefined : result;
}
