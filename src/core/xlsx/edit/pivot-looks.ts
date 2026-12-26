// The look of a report's cells across an edit. A report that keeps formats for its parts owns the look
// of its cells, and an edit moves its items, so each cell of the new layout takes the look its item had.
// The look is taken from the cells and never worked out from the formats: what Excel drew is the only
// record here of how it applies them.
import { type CellRange, rangesIntersect } from '../address';
import { getCell } from '../cells';
import type {
	ConditionalFormat,
	PivotConditionalFormat,
	PivotHiddenLook,
	PivotTable,
	PivotValueField,
	Worksheet,
} from '../model';
import { pivotGrid, type PivotGrid } from '../pivot/aggregate';
import { pivotAreaIsGone } from '../pivot/areas';
import { pivotColumnFields, pivotRowFields, pivotValuesIndex } from '../pivot/axes';
import { pivotValueKey } from '../pivot/data';
import { pivotMeasures } from '../pivot/measures';

/** More hidden looks than this are not kept. */
const MAX_HIDDEN = 10_000;
/** The most cells times rules an edit looks at. */
const MAX_COVERED = 5_000_000;

/** A row or column by what it shows (`item`) and by what kind of row or column it is (`kind`). */
interface Line {
	item: string;
	kind: string;
}

const measureKey = ({ field, aggregate }: PivotValueField) => JSON.stringify([field, aggregate]);

/** The rows and columns of a layout, by fields and items instead of positions. */
function linesOf(pivot: PivotTable, grid: PivotGrid): { rows: Line[]; columns: Line[] } {
	const measures = pivotMeasures(pivot).map(measureKey);
	const valuesAt = pivotValuesIndex(pivot);
	const rowFields = pivotRowFields(pivot);
	const columnFields = pivotColumnFields(pivot);
	const labels = grid.rowLabelColumns ?? 1;
	const page = pivot.pageFilter ? 2 : 0;
	const rows = grid.values.map((_line, row): Line => {
		if (row < grid.firstDataRow) {
			// The last header row holds the captions of the columns, whatever is above it.
			const at =
				row < page
					? `page${row}`
					: row === grid.firstDataRow - 1
						? 'captions'
						: `head${row - page}`;
			return { item: at, kind: at };
		}
		const entry = grid.rowEntries?.[row - grid.firstDataRow];
		const fixed = [entry?.type ?? 'item', measures[entry?.measure ?? -1] ?? ''];
		if (!entry || entry.type === 'grand')
			return { item: JSON.stringify(fixed), kind: JSON.stringify(fixed) };
		const path = entry.indices.map((index, level) => {
			if (level === valuesAt) return ['', measures[index] ?? ''];
			const field = valuesAt >= 0 && level > valuesAt ? level - 1 : level;
			return [rowFields[field]!, pivotValueKey(grid.axisItems?.[field]?.[index] ?? null)];
		});
		return {
			item: JSON.stringify([...fixed, path]),
			kind: JSON.stringify([...fixed, path.map(([field, item]) => field || item)]),
		};
	});
	const perEntry = valuesAt >= 0 ? 1 : measures.length;
	const levels: (string | null)[] = [...rowFields];
	if (valuesAt >= 0) levels.splice(valuesAt, 0, null);
	const columns = (grid.values[0] ?? []).map((_value, column): Line => {
		if (column < labels) {
			const key = JSON.stringify(labels === 1 && levels.length > 1 ? 'labels' : [levels[column]]);
			return { item: key, kind: key };
		}
		const entry = grid.columnEntries?.[Math.floor((column - labels) / perEntry)];
		const fixed = [
			entry?.kind ?? '',
			entry?.fn ?? '',
			valuesAt >= 0 ? '' : (measures[(column - labels) % perEntry] ?? ''),
		];
		const path = (entry?.values ?? []).map((value, level) => [
			columnFields[level],
			pivotValueKey(value),
		]);
		return {
			item: JSON.stringify([...fixed, path]),
			kind: JSON.stringify([...fixed, path.map(([field]) => field)]),
		};
	});
	return { rows, columns };
}

/** Two rows of a layout can have one key (a blank row of each kind); the first stands for them. */
function positions(lines: readonly Line[]): Map<string, number> {
	const out = new Map<string, number>();
	lines.forEach(({ item }, at) => {
		if (!out.has(item)) out.set(item, at);
	});
	return out;
}

/** The old cells that a new cell can be compared with do not look the same. */
const MIXED = Symbol('mixed');

/** Numbers the kinds of lines in the order they come; `of` has the number of each line. */
function numbered(lines: readonly Line[]): { ids: Map<string, number>; of: number[] } {
	const ids = new Map<string, number>();
	const of = lines.map(({ kind }) => {
		let id = ids.get(kind);
		if (id === undefined) ids.set(kind, (id = ids.size));
		return id;
	});
	return { ids, of };
}

export interface PivotLooks {
	/** Whether the cells at the old location give their styles up. */
	readonly ownsStyles: boolean;
	/** The style of a cell of the new layout; undefined when the report has none for it. */
	style(row: number, col: number): number | undefined;
	/** The formats of the sheet once its rules cover what they covered, where the items are now. */
	conditionalFormats: ConditionalFormat[] | undefined;
	/** What the report still names of its rules. */
	links: PivotConditionalFormat[];
	hiddenLooks: Record<string, PivotHiddenLook> | undefined;
}

/**
 * Follows the looks of `old` into the layout of `next`. An item that was not shown before looks as
 * all its kind did, when they looked the same (a format of a whole column, not one of a single row).
 */
export function pivotLooks(
	sheet: Worksheet,
	old: PivotTable,
	next: PivotTable,
	grid: PivotGrid,
): PivotLooks | undefined {
	const names = new Set((old.conditionalFormats ?? []).map(({ priority }) => priority));
	if (!old.formats?.length && !names.size) return undefined;
	const oldGrid = pivotGrid(old);
	const before = linesOf(old, oldGrid);
	const after = linesOf(next, grid);
	const oldRows = positions(before.rows);
	const oldColumns = positions(before.columns);
	const newRows = positions(after.rows);
	const newColumns = positions(after.columns);
	const { ids: kindsOfRows, of: rowKinds } = numbered(before.rows);
	const { ids: kindsOfColumns, of: columnKinds } = numbered(before.columns);
	const width = before.columns.length;
	const { start } = old.location;
	const area: CellRange = {
		start,
		end: { row: start.row + before.rows.length - 1, col: start.col + width - 1 },
	};
	const hidden = new Map<string, PivotHiddenLook>(Object.entries(old.hiddenLooks ?? {}));
	const keyOf = (row: Line, column: Line) => `${row.item}\n${column.item}`;
	const isShown = (row: number, column: number) =>
		newRows.has(before.rows[row]!.item) && newColumns.has(before.columns[column]!.item);
	const eachOld = (visit: (row: number, column: number) => void) =>
		before.rows.forEach((_row, r) => before.columns.forEach((_column, c) => visit(r, c)));

	/** Carries one property of the cells over: `of` reads it from an old cell or a hidden look. */
	function carried<T>(
		of: (row: number, column: number) => T,
		remembered: (look: PivotHiddenLook) => T,
		none: T,
	): (row: number, column: number) => T {
		const byColumn = new Map<number, T | typeof MIXED>();
		const byRow = new Map<number, T | typeof MIXED>();
		const byKind = new Map<number, T | typeof MIXED>();
		eachOld((r, c) => {
			const value = of(r, c);
			const row = rowKinds[r]!;
			const column = columnKinds[c]!;
			for (const [agreed, key] of [
				[byColumn, row * width + c],
				[byRow, r * width + column],
				[byKind, row * width + column],
			] as const)
				if (!agreed.has(key)) agreed.set(key, value);
				else if (agreed.get(key) !== value) agreed.set(key, MIXED);
		});
		return (r, c) => {
			const row = after.rows[r]!;
			const column = after.columns[c]!;
			const atRow = oldRows.get(row.item);
			const atColumn = oldColumns.get(column.item);
			if (atRow !== undefined && atColumn !== undefined) return of(atRow, atColumn);
			const look = hidden.size ? hidden.get(keyOf(row, column)) : undefined;
			if (look) return remembered(look);
			const rowKind = kindsOfRows.get(row.kind);
			const columnKind = kindsOfColumns.get(column.kind);
			let value: T | typeof MIXED | undefined;
			if (atColumn !== undefined && rowKind !== undefined)
				value = byColumn.get(rowKind * width + atColumn);
			else if (atRow !== undefined && columnKind !== undefined)
				value = byRow.get(atRow * width + columnKind);
			else if (rowKind !== undefined && columnKind !== undefined)
				value = byKind.get(rowKind * width + columnKind);
			return value === MIXED || value === undefined ? none : (value as T);
		};
	}

	const oldStyle = (row: number, column: number) =>
		getCell(sheet, start.row + row, start.col + column)?.styleId;
	const ownsStyles = !!old.formats?.length;
	const style = ownsStyles ? carried(oldStyle, (look) => look.styleId, undefined) : () => undefined;

	const linked = sheet.conditionalFormats.filter(({ rules }) =>
		rules.some(({ pivot }) => pivot !== undefined && names.has(pivot)),
	);
	if (
		linked.length *
			Math.max(before.rows.length * width, grid.values.length * after.columns.length) >
		MAX_COVERED
	)
		throw new Error('The PivotTable result is too large.');
	const isGone = pivotAreaIsGone(next);
	const links = (next.conditionalFormats ?? []).filter(({ areas }) => !areas.every(isGone));
	const kept = new Set(links.map(({ priority }) => priority));
	const covers = new Map<ConditionalFormat, Uint8Array>();
	const formats = new Map<ConditionalFormat, ConditionalFormat | undefined>();
	for (const format of linked) {
		const covered = coverage(format.ranges, area);
		covers.set(format, covered);
		// A rule about fields or items that are gone goes with them.
		const rules = format.rules.filter(
			({ pivot }) => pivot === undefined || kept.has(pivot) || !names.has(pivot),
		);
		if (!rules.length) {
			formats.set(format, undefined);
			continue;
		}
		const isCovered = carried(
			(row, column) => covered[row * width + column] === 1,
			(look) => format.rules.some(({ pivot }) => look.rules?.includes(pivot ?? -1)),
			false,
		);
		const ranges = [
			...format.ranges.filter((range) => !rangesIntersect(range, area)),
			...rectangles(next, after.rows.length, after.columns.length, isCovered),
		];
		// A rule without cells cannot be saved, and with it the report would lose the format.
		if (!ranges.length)
			throw new Error(
				'This change would hide every cell of a conditional format in the PivotTable. Clear that rule first.',
			);
		formats.set(format, { ranges, rules });
	}

	// What goes out of sight now is what comes back when the filter is cleared.
	const later = new Map(hidden);
	for (const row of after.rows)
		for (const column of later.size ? after.columns : []) later.delete(keyOf(row, column));
	eachOld((r, c) => {
		if (isShown(r, c) || later.size >= MAX_HIDDEN) return;
		const styleId = ownsStyles ? oldStyle(r, c) : undefined;
		const rules = linked.flatMap((format) =>
			covers.get(format)![r * width + c] ? format.rules.flatMap(({ pivot }) => pivot ?? []) : [],
		);
		if (styleId || rules.length)
			later.set(keyOf(before.rows[r]!, before.columns[c]!), {
				...(styleId ? { styleId } : {}),
				...(rules.length ? { rules } : {}),
			});
	});
	return {
		ownsStyles,
		style,
		conditionalFormats: linked.length
			? sheet.conditionalFormats.flatMap((format) =>
					formats.has(format) ? (formats.get(format) ?? []) : format,
				)
			: undefined,
		links,
		hiddenLooks: later.size ? Object.fromEntries(later) : undefined,
	};
}

/** Which cells of `area` the ranges cover, row by row, in one pass however many ranges there are. */
function coverage(ranges: readonly CellRange[], area: CellRange): Uint8Array {
	const height = area.end.row - area.start.row + 1;
	const width = area.end.col - area.start.col + 1;
	const steps = new Int32Array((height + 1) * (width + 1));
	for (const range of ranges) {
		if (!rangesIntersect(range, area)) continue;
		const top = Math.max(range.start.row - area.start.row, 0);
		const left = Math.max(range.start.col - area.start.col, 0);
		const bottom = Math.min(range.end.row - area.start.row + 1, height);
		const right = Math.min(range.end.col - area.start.col + 1, width);
		const add = (row: number, col: number, by: number) => {
			steps[row * (width + 1) + col]! += by;
		};
		add(top, left, 1);
		add(top, right, -1);
		add(bottom, left, -1);
		add(bottom, right, 1);
	}
	const out = new Uint8Array(height * width);
	const above = new Int32Array(width);
	for (let row = 0; row < height; row++) {
		let count = 0;
		for (let col = 0; col < width; col++) {
			above[col]! += steps[row * (width + 1) + col]!;
			count += above[col]!;
			out[row * width + col] = count > 0 ? 1 : 0;
		}
	}
	return out;
}

/** The covered cells of the new layout as ranges: runs of a row, joined while the next row has the same. */
function rectangles(
	{ location: { start } }: PivotTable,
	height: number,
	width: number,
	isCovered: (row: number, col: number) => boolean,
): CellRange[] {
	const out: CellRange[] = [];
	let open = new Map<string, CellRange>();
	for (let row = 0; row < height; row++) {
		const now = new Map<string, CellRange>();
		for (let col = 0; col < width; col++) {
			if (!isCovered(row, col)) continue;
			const from = col;
			while (col + 1 < width && isCovered(row, col + 1)) col++;
			const key = `${from}:${col}`;
			let range = open.get(key);
			if (range) range.end.row++;
			else {
				range = {
					start: { row: start.row + row, col: start.col + from },
					end: { row: start.row + row, col: start.col + col },
				};
				out.push(range);
			}
			now.set(key, range);
		}
		open = now;
	}
	return out;
}
