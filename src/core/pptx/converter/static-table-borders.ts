import type {
	ParsedTableFillRef,
	ParsedTableStyleBorder,
	ParsedTableStyleBorders,
	ParsedTableStyleEntry,
	ParsedTableStyleFill,
	PptxTableData,
} from '../core/types';
import {
	CELL_EDGES,
	CELL_EDGE_KEYS,
	type CellEdge,
	type StaticTableCellStyle,
} from './svg-table-cell';

type Edge = CellEdge;
const EDGES = CELL_EDGES;
const STYLE_KEYS = CELL_EDGE_KEYS;

/** The cells a table cell covers, and the size of its table. */
export interface StaticCellPosition {
	row: number;
	column: number;
	lastRow: number;
	lastColumn: number;
	rows: number;
	columns: number;
}

/**
 * The lines a cell takes from its table style (`a:tcBdr`), lowest precedence first in the order of
 * CT_TableStyle (ECMA-376 21.1.3.14), as the editor resolves them. The outer lines of a part apply
 * at the part's own edges and its inside lines between its cells. The result names physical sides.
 */
export function tableStyleBorders(
	entry: ParsedTableStyleEntry,
	table: PptxTableData,
	at: StaticCellPosition,
	resolveFill: (fill: ParsedTableStyleFill) => string | undefined,
	resolveRef: (ref: ParsedTableFillRef) => ParsedTableStyleBorder | undefined,
): Partial<StaticTableCellStyle> {
	const first = { row: at.row === 0, column: at.column === 0 };
	const last = { row: at.lastRow === at.rows - 1, column: at.lastColumn === at.columns - 1 };
	const lines: Partial<Record<Edge, ParsedTableStyleBorder>> = {};
	const ranks: Partial<Record<Edge, number>> = {};
	const apply = (
		rank: number,
		part: ParsedTableStyleBorders | undefined,
		edges: Record<Edge, boolean>,
	) => {
		if (!part) return;
		for (const edge of EDGES) {
			const inside = edge === 'top' || edge === 'bottom' ? part.insideH : part.insideV;
			const line = edges[edge] ? (part[edge] ?? inside) : inside;
			if (!line) continue;
			lines[edge] = line;
			ranks[edge] = rank;
		}
	};
	const outer = { top: first.row, bottom: last.row, left: first.column, right: last.column };
	const rowPart = { ...outer, top: true, bottom: true };
	const columnPart = { ...outer, left: true, right: true };
	const cellPart = { top: true, bottom: true, left: true, right: true };
	const band = (index: number, cycle: number | undefined) =>
		Math.floor(index / Math.max(1, cycle ?? 1)) % 2 === 0;

	apply(0, entry.wholeTblBorders, outer);
	const header = !!table.firstRowHeader && first.row;
	const total = !!table.lastRow && last.row;
	const lead = !!table.firstCol && first.column;
	const tail = !!table.lastCol && last.column;
	if (table.bandedRows && !header && !total)
		apply(
			1,
			band(at.row - (table.firstRowHeader ? 1 : 0), table.bandRowCycle)
				? entry.band1HBorders
				: entry.band2HBorders,
			rowPart,
		);
	if (table.bandedColumns && !lead && !tail)
		apply(
			2,
			band(at.column - (table.firstCol ? 1 : 0), table.bandColCycle)
				? entry.band1VBorders
				: entry.band2VBorders,
			columnPart,
		);
	if (tail) apply(3, entry.lastColBorders, columnPart);
	if (lead) apply(4, entry.firstColBorders, columnPart);
	if (total) apply(5, entry.lastRowBorders, rowPart);
	if (total && tail) apply(6, entry.seCellBorders, cellPart);
	if (total && lead) apply(7, entry.swCellBorders, cellPart);
	if (header) apply(8, entry.firstRowBorders, rowPart);
	if (header && tail) apply(9, entry.neCellBorders, cellPart);
	if (header && lead) apply(10, entry.nwCellBorders, cellPart);

	// The parts count columns from the first one, which a right-to-left table has at the right.
	const side = (edge: Edge): Edge =>
		!table.rtl ? edge : edge === 'left' ? 'right' : edge === 'right' ? 'left' : edge;
	const tableStyleEdges: Partial<Record<Edge, number>> = {};
	const style: Partial<StaticTableCellStyle> = { tableStyleEdges };
	for (const edge of EDGES) {
		let line = lines[side(edge)];
		const rank = ranks[side(edge)];
		if (rank !== undefined) tableStyleEdges[edge] = rank;
		const keys = STYLE_KEYS[edge];
		// A style of the file has its theme lines resolved; one of the built-in styles does not.
		if (line?.lnRef && !line.color && !line.fill) line = resolveRef(line.lnRef);
		if (!line) continue;
		if (line.noFill) {
			style[keys.width] = 0;
			continue;
		}
		style[keys.width] = line.width ?? 1;
		style[keys.color] = line.color ?? (line.fill && resolveFill(line.fill)) ?? '#000000';
		if (line.dash) style[keys.dash] = line.dash;
	}
	return style;
}
