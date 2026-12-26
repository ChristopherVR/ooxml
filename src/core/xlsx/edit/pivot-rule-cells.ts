// Which cells the conditional formats of a report cover, as cells and as ranges. When fields move to
// another axis no row or column keeps its place, so the cells follow from the areas the report names.
// How an area is read (with or without totals) is checked against the cells the rule covers now.
import { type CellRange, rangesIntersect } from '../address';
import type { PivotConditionalFormat, PivotTable } from '../model';
import { pivotColumnFields, pivotRowFields, pivotValuesIndex } from '../pivot/axes';
import { pivotValueKey } from '../pivot/data';

/** What a row or column of a layout is about. */
export interface LineItems {
	/** The position of its value field, -1 when the other axis has it. */
	measure: number;
	/** The key of its item in each field it is about. */
	items: ReadonlyMap<string, string>;
	/** Undefined for captions and blank lines, which hold no values. */
	total: 'none' | 'subtotal' | 'grand' | undefined;
}

export interface LayoutLines {
	rows: readonly LineItems[];
	columns: readonly LineItems[];
}

/** Whether a field, or the Values field, is on another axis or at another level than before. */
export function pivotAxesMoved(old: PivotTable, next: PivotTable): boolean {
	const axes = (pivot: PivotTable) =>
		JSON.stringify([pivotRowFields(pivot), pivotColumnFields(pivot), pivotValuesIndex(pivot)]);
	return axes(old) !== axes(next);
}

const TOTALS = ['none', 'subtotal', 'grand'] as const;

/** The value cells an area names, with the totals of rows and columns up to the given kinds. */
function namedCells(
	{ areas }: PivotConditionalFormat,
	{ rows, columns }: LayoutLines,
	rowTotals: number,
	columnTotals: number,
): Uint8Array {
	const out = new Uint8Array(rows.length * columns.length);
	const values = (lines: readonly LineItems[], totals: number) =>
		lines.flatMap((line, at) =>
			line.total !== undefined && TOTALS.indexOf(line.total) <= totals ? [{ line, at }] : [],
		);
	const valueRows = values(rows, rowTotals);
	const valueColumns = values(columns, columnTotals);
	for (const { references = [] } of areas) {
		const wanted = references.map(({ field, items, measures }) => ({
			field,
			keys: items && new Set(items.map((item) => pivotValueKey(item))),
			measures: measures && new Set(measures),
		}));
		for (const row of valueRows)
			for (const column of valueColumns) {
				const measure = Math.max(row.line.measure, column.line.measure);
				const isNamed = wanted.every(({ field, keys, measures }) => {
					if (field === undefined) return !measures || measures.has(measure);
					const key = row.line.items.get(field) ?? column.line.items.get(field);
					return key !== undefined && (!keys || keys.has(key));
				});
				if (isNamed) out[row.at * columns.length + column.at] = 1;
			}
	}
	return out;
}

/**
 * The cells of the new layout a rule covers, by the reading of its areas that gives exactly the
 * cells it covered in the old one. Undefined when no reading does.
 */
export function movedRuleCells(
	old: PivotConditionalFormat,
	next: PivotConditionalFormat,
	before: LayoutLines,
	after: LayoutLines,
	covered: Uint8Array,
): Uint8Array | undefined {
	const isPlain = ({ areas }: PivotConditionalFormat) =>
		areas.every(
			({ field, attributes }) =>
				field === undefined &&
				attributes['offset'] === undefined &&
				['normal', 'data'].includes(attributes['type'] ?? 'normal'),
		);
	if (!isPlain(old) || !isPlain(next)) return undefined;
	for (let rowTotals = 0; rowTotals < TOTALS.length; rowTotals++)
		for (let columnTotals = 0; columnTotals < TOTALS.length; columnTotals++) {
			const now = namedCells(old, before, rowTotals, columnTotals);
			if (now.every((value, at) => value === covered[at]))
				return namedCells(next, after, rowTotals, columnTotals);
		}
	return undefined;
}

/** Which cells of `area` the ranges cover, row by row, in one pass however many ranges there are. */
export function coverage(ranges: readonly CellRange[], area: CellRange): Uint8Array {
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
export function rectangles(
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
