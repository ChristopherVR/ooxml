// The grid of an RTF table. Each row states where it starts (`\trleft`) and where each of its cells
// ends (`\cellx`), both from the edge of the column of text; a DOCX table has one grid for all its
// rows, with the grid columns a row leaves empty before and after its cells.
import type { Table } from '../model';
import type { TableCellMargins } from '../table-model';
import { signedTwips, twips } from '../units';

/** Rows of many different cells make a column of every edge: a grid past this is not built. */
const MAX_GRID_COLUMNS = 256;

export interface RtfRowShape {
	left: number;
	/** Where each cell of the row ends. */
	ends: (number | undefined)[];
	/** The default margins of the row's cells. */
	margins: TableCellMargins;
	rightToLeft: boolean;
}

const same = (a: TableCellMargins, b: TableCellMargins) =>
	(['top', 'right', 'bottom', 'left'] as const).every((side) => a[side] === b[side]);

const placed = (row: RtfRowShape): row is RtfRowShape & { ends: number[] } =>
	row.ends.length > 0 &&
	row.ends.every((end, i) => end !== undefined && end > (i ? row.ends[i - 1]! : row.left));

/** Gives a finished table its margins, its indent and the grid its rows share. */
export function shapeRtfTable(table: Table, rows: readonly RtfRowShape[]): void {
	const [first] = rows;
	if (!first || rows.length !== table.rows.length) return;
	if (Object.keys(first.margins).length) table.cellMargins = first.margins;
	// A row's own defaults, where they are not the table's, go to its cells.
	rows.forEach((row, index) => {
		if (same(row.margins, first.margins)) return;
		for (const cell of table.rows[index]!) cell.margins = { ...row.margins, ...cell.margins };
	});
	// The start of a right-to-left row is its right edge, which RTF does not measure from.
	if (rows.some((row) => row.rightToLeft)) return;
	if (!rows.every(placed)) {
		indent(table, first.left);
		return;
	}
	let left = first.left;
	const edges = new Set<number>();
	for (const row of rows) {
		left = Math.min(left, row.left);
		edges.add(row.left);
		for (const end of row.ends) edges.add(end!);
	}
	const columns = edges.size - 1;
	if (columns > MAX_GRID_COLUMNS) {
		indent(table, first.left);
		return;
	}
	indent(table, left);
	const sorted = [...edges].sort((a, b) => a - b);
	const at = new Map(sorted.map((edge, index) => [edge, index]));
	table.grid = sorted.slice(1).map((edge, index) => twips(edge - sorted[index]!));
	rows.forEach((row, rowIndex) => {
		let start = at.get(row.left)!;
		const properties = (table.rowProperties ??= [])[rowIndex] ?? {};
		table.rowProperties[rowIndex] = properties;
		if (start) {
			properties.gridBefore = start;
			properties.widthBeforeTwips = twips(row.left - left);
		}
		table.rows[rowIndex]!.forEach((cell, index) => {
			const end = at.get(row.ends[index]!)!;
			if (end - start > 1) cell.gridSpan = end - start;
			else delete cell.gridSpan;
			start = end;
		});
		if (start < columns) {
			properties.gridAfter = columns - start;
			properties.widthAfterTwips = twips(sorted[columns]! - sorted[start]!);
		}
	});
}

/** `\trleft` counts only for a table that is not centred or set to the right. */
function indent(table: Table, left: number): void {
	if (left && (!table.alignment || table.alignment === 'left'))
		table.indentTwips = signedTwips(left);
}
