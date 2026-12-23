// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Rows that leave grid columns empty around their cells (`w:gridBefore`, `w:gridAfter`, with the
// widths `w:wBefore`, `w:wAfter`). Word 16 makes them when it deletes a column through a merged
// cell, deletes cells with Shift cells left or inserts them with Shift cells right; after such an
// edit every row's empty columns are counted again from its cells and the grid.
import type { Table } from './model';
import { paddedRowProperties, storeRowProperties } from './table-structure-cells';
import { spanOf } from './table-grid';
import { twips } from './units';

/** The grid columns row `row` leaves empty before its first cell. */
export const gridBeforeOf = (table: Table, row: number): number =>
	table.rowProperties?.[row]?.gridBefore ?? 0;

const sum = (values: readonly number[]): number =>
	values.reduce((total, value) => total + value, 0);

/**
 * Extends the grid to the widest row (`added` gives the widths of new columns, last ones first
 * repeated) and sets each row's `gridAfter` to the columns it leaves empty, with `wBefore` and
 * `wAfter` from the grid widths. False when a row has no cells.
 */
export function settleRowGaps(table: Table, added: readonly number[] = []): boolean {
	const properties = paddedRowProperties(table);
	const ends = table.rows.map(
		(cells, r) => (properties[r]?.gridBefore ?? 0) + sum(cells.map(spanOf)),
	);
	if (table.rows.some((cells) => !cells.length)) return false;
	const columns = Math.max(table.grid?.length ?? 0, ...ends);
	if (table.grid && table.grid.length < columns) {
		const extra = columns - table.grid.length;
		const widths = added.length ? added : [table.grid.at(-1) ?? 0];
		for (let k = 0; k < extra; k++)
			table.grid.push(twips(widths[k % widths.length] ?? widths.at(-1) ?? 0));
	}
	properties.forEach((entry, r) => {
		// The new gaps are measured from the grid; without one a percentage no longer applies either.
		delete entry.widthBeforePercent;
		delete entry.widthAfterPercent;
		const before = entry.gridBefore ?? 0;
		const after = columns - (ends[r] ?? 0);
		const grid = table.grid;
		if (before > 0) {
			if (grid) entry.widthBeforeTwips = twips(sum(grid.slice(0, before)));
		} else {
			delete entry.gridBefore;
			delete entry.widthBeforeTwips;
		}
		if (after > 0) {
			entry.gridAfter = after;
			if (grid) entry.widthAfterTwips = twips(sum(grid.slice(columns - after)));
		} else {
			delete entry.gridAfter;
			delete entry.widthAfterTwips;
		}
	});
	storeRowProperties(table, properties);
	return true;
}

/** Whether any row leaves grid columns empty (before or after its cells). */
export function hasRowGaps(table: Table): boolean {
	const columns = table.grid?.length;
	return table.rows.some((cells, r) => {
		const entry = table.rowProperties?.[r];
		if (entry?.gridBefore || entry?.gridAfter) return true;
		return columns !== undefined && sum(cells.map(spanOf)) < columns;
	});
}

/** Widens the empty columns of row `row` around grid column `col` by one (a column inserted there). */
export function widenRowGap(table: Table, row: number, col: number): void {
	const properties = paddedRowProperties(table);
	const entry = properties[row];
	if (!entry) return;
	if (col < (entry.gridBefore ?? 0)) entry.gridBefore = (entry.gridBefore ?? 0) + 1;
	storeRowProperties(table, properties);
}
