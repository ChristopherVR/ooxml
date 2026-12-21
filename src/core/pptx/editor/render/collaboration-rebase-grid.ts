/**
 * collaboration-rebase-grid.ts: merge a table whose columns, or a chart whose categories, one person
 * put in or took out while the other edited cells (see collaboration-rebase.ts).
 *
 * Every row says something about where the columns went, and a row of equal cells (blank, or all 0)
 * says nothing. So the columns are matched once, by all rows and the headings together, and every
 * row follows that one answer.
 */
import { deepEqual } from '../../../opc/model-equality';

type Rec = Record<string, unknown>;
type Merge = (base: unknown, local: unknown, room: unknown) => unknown;

interface Kind {
	header: string;
	rows: string;
	/** The fields of a row that hold one item for each column. */
	lists: readonly string[];
	/** The fields of a row that hold items for some columns, each naming its column in `idx`. */
	points: readonly string[];
}
const KINDS: Readonly<Record<string, Kind>> = {
	tableData: { header: 'columnWidths', rows: 'rows', lists: ['cells'], points: [] },
	chartData: {
		header: 'categories',
		rows: 'series',
		lists: ['values', 'blanks', 'xValues', 'bubbleSizes'],
		points: ['dataPoints', 'dataLabels'],
	},
};

/** Comparisons of cells the search may make: a collaborator decides how large a table is. */
const MAX_COMPARISONS = 2_000_000;

const listOf = (value: unknown, key: string): readonly unknown[] => {
	const list = (value as Rec | undefined)?.[key];
	return Array.isArray(list) ? list : [];
};

interface Grid {
	value: Rec;
	header: readonly unknown[];
	rows: readonly Rec[];
	columns: number;
}

function gridOf(value: Rec, kind: Kind): Grid {
	const header = listOf(value, kind.header);
	const rows = listOf(value, kind.rows) as readonly Rec[];
	const lengths = rows.flatMap((row) => kind.lists.map((key) => listOf(row, key).length));
	return {
		value,
		header,
		rows,
		columns: lengths.reduce((most, length) => Math.max(most, length), header.length),
	};
}

/** Where each item of the base is in a version of it, and what else could be true. */
interface Match {
	to: readonly (number | undefined)[];
	/** All places an item could be in as well as where `to` has it, with undefined for removed. */
	options: (index: number) => readonly (number | undefined)[];
	score: number;
}

/**
 * Matches the `few` items of the shorter list to items of the longer one, in order, so that the
 * scores add up to the most. `before[i][skip]` is the best for the items up to `i` with at most
 * `skip` left out, `after[i][skip]` the best from `i` on with at least that many left out already.
 */
function bestOrder(few: number, extra: number, score: (short: number, long: number) => number) {
	const table = (): number[][] =>
		Array.from({ length: few + 1 }, () => Array.from({ length: extra + 2 }, () => 0));
	const [before, after] = [table(), table()];
	const worst = Number.NEGATIVE_INFINITY;
	for (let i = 1; i <= few; i++) {
		for (let skip = 0; skip <= extra; skip++) {
			const here = before[i - 1]![skip]! + score(i - 1, i - 1 + skip);
			before[i]![skip] = Math.max(skip > 0 ? before[i]![skip - 1]! : worst, here);
		}
	}
	for (let i = few; i >= 0; i--) {
		after[i]![extra + 1] = worst;
		for (let skip = extra; skip >= 0; skip--) {
			const here = i < few ? score(i, i + skip) + after[i + 1]![skip]! : 0;
			after[i]![skip] = Math.max(after[i]![skip + 1]!, here);
		}
	}
	return { before, after, best: before[few]![extra]! };
}

/** `score` for a base item in a place of the version; `prefer` decides between equal answers. */
function matchItems(
	base: number,
	next: number,
	score: (from: number, to: number) => number,
	prefer: (from: number) => number = () => 0,
): Match {
	const removes = base > next;
	const [few, extra] = [Math.min(base, next), Math.abs(base - next)];
	const plain = (short: number, long: number): number =>
		removes ? score(long, short) : score(short, long);
	const { before, after, best } = bestOrder(few, extra, plain);
	const chosen = bestOrder(
		few,
		extra,
		(short, long) => plain(short, long) * (base + 1) + prefer(removes ? long : short),
	);
	const places: number[] = [];
	for (let i = few, skip = extra; i > 0; i--) {
		while (skip > 0 && chosen.before[i]![skip] === chosen.before[i]![skip - 1]) {
			skip--;
		}
		places[i - 1] = i - 1 + skip;
	}
	const isBest = (short: number, skip: number): boolean =>
		before[short]![skip]! + plain(short, short + skip) + after[short + 1]![skip]! === best;
	const skips = Array.from({ length: extra + 1 }, (_, skip) => skip);
	const inverse = new Map(places.map((long, short) => [long, short]));
	return {
		score: best,
		to: Array.from({ length: base }, (_, index) => (removes ? inverse.get(index) : places[index])),
		options(index) {
			if (!removes) {
				return skips.filter((skip) => isBest(index, skip)).map((skip) => index + skip);
			}
			const found: (number | undefined)[] = skips
				.filter((skip) => index - skip >= 0 && index - skip < few && isBest(index - skip, skip))
				.map((skip) => index - skip);
			const canGo = skips.some(
				(skip) =>
					skip < extra &&
					index - skip >= 0 &&
					index - skip <= few &&
					before[index - skip]![skip]! + after[index - skip]![skip + 1]! === best,
			);
			return canGo ? [...found, undefined] : found;
		},
	};
}

const unchanged = (count: number): Match => ({
	score: 0,
	to: Array.from({ length: count }, (_, index) => index),
	options: (index) => [index],
});

/** One row, column or cell of the result: where it is in each version. */
interface Place {
	base?: number;
	local?: number;
	room?: number;
}

/** The order of the result: what either put in stays, what either took out goes. */
function placesOf(count: number, local: [Match, number], room: [Match, number]): Place[] {
	const addedBefore = ([match, next]: [Match, number]): number[][] => {
		const added: number[][] = Array.from({ length: count + 1 }, () => []);
		let place = 0;
		for (let index = 0; index <= count; index++) {
			const end = index < count ? match.to[index] : next;
			for (; end !== undefined && place < end; place++) {
				added[index]!.push(place);
			}
			place = end === undefined ? place : end + 1;
		}
		return added;
	};
	const [mine, theirs] = [addedBefore(local), addedBefore(room)];
	const result: Place[] = [];
	for (let index = 0; index <= count; index++) {
		theirs[index]!.forEach((place) => result.push({ room: place }));
		mine[index]!.forEach((place) => result.push({ local: place }));
		const [own, other] = [local[0].to[index], room[0].to[index]];
		if (own !== undefined && other !== undefined) {
			result.push({ base: index, local: own, room: other });
		}
	}
	return result;
}

const at = (list: readonly unknown[], place: number | undefined): unknown =>
	place === undefined ? undefined : list[place];

const mergeAt = (
	place: Place,
	[base, local, room]: readonly (readonly unknown[])[],
	merge: Merge,
): unknown =>
	place.base === undefined
		? (at(local!, place.local) ?? at(room!, place.room))
		: merge(at(base!, place.base), at(local!, place.local), at(room!, place.room));

/** Items that name their column, as a list with one place for each; undefined when they cannot be. */
function spread(items: readonly unknown[], columns: number): unknown[] | undefined {
	const result: unknown[] = Array.from({ length: columns });
	for (const item of items) {
		const { idx, ...rest } = (item ?? {}) as Rec;
		if (typeof idx !== 'number' || !(idx in result) || result[idx]) {
			return undefined;
		}
		result[idx] = rest;
	}
	return result;
}

const close = (a: unknown, b: unknown): boolean =>
	typeof a === 'number' && typeof b === 'number' && Math.abs(a - b) < 1e-9;

/**
 * Finds the columns (and rows) of `base` in `next`, for merging with `other`, which changed cells
 * only. Undefined when a column or row `other` changed could be more than one of those in `next`.
 */
function matchGrid(
	kind: Kind,
	base: Grid,
	next: Grid,
	other: Grid,
): { rows: Match; columns: Match } | undefined {
	const extra = Math.abs(base.columns - next.columns) + 1;
	const extraRows = Math.abs(base.rows.length - next.rows.length) + 1;
	const cost = kind.lists.length * base.columns * extra * (base.rows.length + 1);
	if (cost * (extraRows > 1 ? extraRows : 1) > MAX_COMPARISONS) {
		return undefined;
	}
	const named = kind.header === 'categories';
	const lines = (row: Rec): (readonly unknown[])[] => kind.lists.map((key) => listOf(row, key));
	const baseLines = base.rows.map(lines);
	const nextLines = next.rows.map(lines);
	const alike = (a: (readonly unknown[])[], from: number, b: typeof a, to: number): number =>
		a.reduce((sum, list, line) => {
			const item = list[from];
			return sum + (item !== undefined && deepEqual(item, b[line]![to]) ? 1 : 0);
		}, 0);
	const fits = (
		options: Match['options'],
		index: number,
		same: (a: number) => boolean,
	): boolean => {
		const found = options(index);
		// Every answer is as good for an item that is still as it was in one of its places.
		return found.length < 2 || found.some((place) => place !== undefined && same(place));
	};

	const rowsEqual = base.rows.length === next.rows.length;
	const rowChanged = base.rows.map((row, index) => !deepEqual(row, other.rows[index]));
	const rest = (row: Rec): Rec =>
		Object.fromEntries(
			Object.entries(row).filter(([key]) => ![...kind.lists, ...kind.points].includes(key)),
		);
	const rowScore = (from: number, to: number): number => {
		const cells = matchItems(base.columns, next.columns, (a, b) =>
			alike(baseLines[from]!, a, nextLines[to]!, b),
		).score;
		return cells + (deepEqual(rest(base.rows[from]!), rest(next.rows[to]!)) ? 1 : 0);
	};
	const rows = rowsEqual
		? unchanged(base.rows.length)
		: matchItems(base.rows.length, next.rows.length, rowScore, (row) => (rowChanged[row] ? 1 : 0));

	const pairs = rows.to.flatMap((to, from) =>
		to === undefined ? [] : [[baseLines[from]!, nextLines[to]!] as const],
	);
	if (named) {
		pairs.push([[base.header], [next.header]]);
	}
	const total = (from: number, to: number): number =>
		pairs.reduce((sum, [a, b]) => sum + alike(a, from, b, to), 0);
	const full = (from: number): number =>
		pairs.reduce((sum, [a]) => sum + a.filter((list) => list[from] !== undefined).length, 0);
	const columnChanged = Array.from(
		{ length: base.columns },
		(_, column) =>
			!deepEqual(base.header[column], other.header[column]) ||
			base.rows.some((row, index) =>
				[...kind.lists, ...kind.points].some((key) => {
					const [was, is] = [row, other.rows[index]!].map((item) => {
						const list = listOf(item, key);
						return kind.points.includes(key)
							? list.find((point) => (point as Rec | undefined)?.idx === column)
							: list[column];
					});
					return !deepEqual(was, is);
				}),
			),
	);
	const columns = matchItems(
		base.columns,
		next.columns,
		// A column keeps its width beside a new one, which tells equal columns apart.
		(from, to) =>
			total(from, to) * (base.columns + 1) +
			(!named && close(base.header[from], next.header[to]) ? 1 : 0),
		(column) => (columnChanged[column] ? 1 : 0),
	);
	const certain =
		columnChanged.every(
			(changed, column) =>
				!changed || fits(columns.options, column, (place) => total(column, place) === full(column)),
		) &&
		rowChanged.every(
			(changed, row) =>
				!changed ||
				fits(
					rows.options,
					row,
					(place) => rowScore(row, place) === rowScoreOfItself(baseLines[row]!, base.columns),
				),
		);
	return certain ? { rows, columns } : undefined;
}

/** What `rowScore` gives a row that did not change. */
function rowScoreOfItself(lines: readonly (readonly unknown[])[], columns: number): number {
	let score = 1;
	for (let column = 0; column < columns; column++) {
		score += lines.filter((list) => list[column] !== undefined).length;
	}
	return score;
}

/** Widths are shares of the table: two people's changes to them need not add up to all of it. */
function wholeWidth(widths: readonly unknown[]): readonly unknown[] {
	const sum = widths.reduce<number>((total, width) => total + Number(width), 0);
	return sum > 0 && !close(sum, 1) ? widths.map((width) => Number(width) / sum) : widths;
}

/**
 * The merged table or chart data. 'conflict' when the changes cannot be put together: both changed
 * the number of columns, or one that of the columns and the other that of the rows, or it cannot be
 * told which column a changed cell belongs to now. Undefined when the columns are as they were.
 */
export function rebaseGrid(
	key: string,
	values: readonly [unknown, unknown, unknown],
	merge: Merge,
	mergeRecord: (base: Rec, local: Rec, room: Rec, lists: Rec) => Rec,
): Rec | 'conflict' | undefined {
	const kind = KINDS[key];
	if (!kind || values.some((value) => typeof value !== 'object' || value === null)) {
		return undefined;
	}
	const [base, local, room] = (values as readonly [Rec, Rec, Rec]).map((value) =>
		gridOf(value, kind),
	) as [Grid, Grid, Grid];
	const mine = local.columns !== base.columns;
	const theirs = room.columns !== base.columns;
	if (!mine && !theirs) {
		return undefined;
	}
	const [next, other] = mine ? [local, room] : [room, local];
	if (other.columns !== base.columns || other.rows.length !== base.rows.length) {
		return 'conflict';
	}
	const match = matchGrid(kind, base, next, other);
	if (!match) {
		return 'conflict';
	}
	const places = (count: number, found: Match, length: number): Place[] =>
		mine
			? placesOf(count, [found, length], [unchanged(count), count])
			: placesOf(count, [unchanged(count), count], [found, length]);
	const columns = places(base.columns, match.columns, next.columns);
	const grids = [base, local, room];

	const rows = places(base.rows.length, match.rows, next.rows.length).map((place) => {
		const three = [
			at(base.rows, place.base),
			at(local.rows, place.local),
			at(room.rows, place.room),
		] as Rec[];
		if (place.base === undefined) {
			return three[1] ?? three[2];
		}
		const lists: Rec = {};
		for (const name of kind.lists) {
			if (three.some((row) => Array.isArray(row[name]))) {
				const cells = three.map((row) => listOf(row, name));
				lists[name] = columns
					.map((column) => mergeAt(column, cells, merge))
					.filter((cell) => cell !== undefined);
			}
		}
		for (const name of kind.points) {
			const points = three.map((row, index) => spread(listOf(row, name), grids[index]!.columns));
			if (three.some((row) => Array.isArray(row[name])) && points.every((list) => list)) {
				lists[name] = columns.flatMap((column, idx) => {
					const point = mergeAt(column, points as unknown[][], merge) as Rec | undefined;
					return point ? [{ idx, ...point }] : [];
				});
			}
		}
		return mergeRecord(three[0]!, three[1]!, three[2]!, lists);
	});
	const headers = grids.map((grid) => grid.header);
	const header = columns
		.map((column) => mergeAt(column, headers, merge))
		.filter((item) => item !== undefined);
	return mergeRecord(base.value, local.value, room.value, {
		[kind.header]: key === 'tableData' ? wholeWidth(header) : header,
		[kind.rows]: rows,
	});
}
