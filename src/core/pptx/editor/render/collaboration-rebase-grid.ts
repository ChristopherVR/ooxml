/**
 * collaboration-rebase-grid.ts: merge two versions of a table or of chart data, whose rows and
 * columns have no id (see collaboration-rebase.ts).
 *
 * Every row says something about where the columns went, and a row of equal cells (blank, or all 0)
 * says nothing. So the rows and the columns are matched once, by all cells and the headings
 * together, and every cell follows that one answer. Where it is not certain, nothing is merged:
 * no value may end up under another heading.
 */
import type { Grid, Kind, Rec } from './collaboration-grid-match';
import {
	close,
	gridOf,
	isMoved,
	listOf,
	matchBoth,
	matchByPlace,
	takesChanged,
} from './collaboration-grid-match';
import type { Place } from './collaboration-rebase-sequence';
import { placesOf } from './collaboration-rebase-sequence';
import { losesTyping, spansFit } from './collaboration-table-spans';

type Merge = (base: unknown, local: unknown, room: unknown) => unknown;

const KINDS: Readonly<Record<string, Kind>> = {
	tableData: { header: 'columnWidths', rows: 'rows', lists: { cells: { text: '' } }, points: [] },
	chartData: {
		header: 'categories',
		rows: 'series',
		lists: { values: 0, blanks: false, xValues: 0, bubbleSizes: 0 },
		points: ['dataPoints', 'dataLabels'],
	},
};

const at = (list: readonly unknown[], place: number | undefined): unknown =>
	place === undefined ? undefined : list[place];

const threeAt = (place: Place, [base, local, room]: readonly (readonly unknown[])[]): unknown[] => [
	at(base!, place.base),
	at(local!, place.local),
	at(room!, place.room),
];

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

/** Widths are shares of the table: two people's changes to them need not add up to all of it. */
function wholeWidth(widths: readonly unknown[]): readonly unknown[] {
	const sum = widths.reduce<number>((total, width) => total + Number(width), 0);
	return sum > 0 && !close(sum, 1) ? widths.map((width) => Number(width) / sum) : widths;
}

/**
 * The merged table or chart data. 'conflict' when the changes cannot be put together: both changed
 * which columns there are, or one the columns and the other the rows, or it cannot be told where a
 * changed cell belongs now, or merged cells would no longer fit. Undefined for other data. With
 * `isPlaced`, every row and column is the one in its place. With `isKept`, a row or column that `room`
 * took out while `local` changed it is a conflict too.
 */
export function rebaseGrid(
	key: string,
	values: readonly [unknown, unknown, unknown],
	merge: Merge,
	mergeRecord: (base: Rec, local: Rec, room: Rec, lists: Rec) => Rec,
	{ isPlaced = false, isKept = false } = {},
): Rec | 'conflict' | undefined {
	const kind = KINDS[key];
	if (!kind || values.some((value) => typeof value !== 'object' || value === null)) {
		return undefined;
	}
	const grids = (values as readonly Rec[]).map((value) => gridOf(value, kind));
	const [base, local, room] = grids as [Grid, Grid, Grid];
	const found = isPlaced
		? matchByPlace(base, local, room)
		: matchBoth(kind, base, local, room, isKept);
	if (!found) {
		return 'conflict';
	}
	const [mine, theirs] = found;
	if (isKept && takesChanged(kind, base, mine, theirs)) {
		return 'conflict';
	}
	const columns = placesOf(
		base.columns,
		[mine.columns, local.columns],
		[theirs.columns, room.columns],
	);
	const moved = isMoved(mine.columns, local.columns) || isMoved(theirs.columns, room.columns);
	let lost = false;
	const rows = placesOf(
		base.rows.length,
		[mine.rows, local.rows.length],
		[theirs.rows, room.rows.length],
	).map((place) => {
		const three = [
			at(base.rows, place.base),
			at(local.rows, place.local),
			at(room.rows, place.room),
		] as Rec[];
		if (place.base === undefined) {
			return three[1] ?? three[2];
		}
		const lists: Rec = {};
		for (const [name, none] of Object.entries(kind.lists)) {
			if (three.some((row) => Array.isArray(row[name]))) {
				const cells = three.map((row) => listOf(row, name));
				lost ||= columns.some(
					(column) =>
						name === 'cells' &&
						[column.base, column.local, column.room].every((index) => index !== undefined) &&
						losesTyping(...(threeAt(column, cells) as [unknown, unknown, unknown])),
				);
				const merged = columns.map((column) => mergeAt(column, cells, merge));
				while (merged.length > 0 && merged.at(-1) === undefined) {
					merged.pop();
				}
				lists[name] = merged.map((cell) => (cell === undefined ? none : cell));
			}
		}
		for (const name of kind.points) {
			const points = three.map((row, index) => spread(listOf(row, name), grids[index]!.columns));
			if (three.some((row) => Array.isArray(row[name]))) {
				if (points.every((list) => list)) {
					lists[name] = columns.flatMap((column, idx) => {
						const point = mergeAt(column, points as unknown[][], merge) as Rec | undefined;
						return point ? [{ idx, ...point }] : [];
					});
				} else {
					lost ||= moved;
				}
			}
		}
		return mergeRecord(three[0]!, three[1]!, three[2]!, lists);
	});
	const headers = grids.map((grid) => grid.header);
	const header = columns
		.map((column) => mergeAt(column, headers, merge))
		.filter((item) => item !== undefined);
	if (lost || (key === 'tableData' && !cellsFit(grids, rows as Rec[]))) {
		return 'conflict';
	}
	return mergeRecord(base.value, local.value, room.value, {
		[kind.header]: key === 'tableData' && moved ? wholeWidth(header) : header,
		[kind.rows]: rows,
	});
}

/** Merged cells that fit in every version fit in the result. */
function cellsFit(grids: readonly Grid[], rows: readonly Rec[]): boolean {
	return !grids.every((grid) => spansFit(grid.rows)) || spansFit(rows);
}
