import type {
	ParsedTableStyleBorder,
	ParsedTableStyleBorders,
	ParsedTableStyleEntry,
	ParsedTableStyleFill,
	PptxTableCellStyle,
	PptxTableData,
} from '../core/types';

type Edge = 'top' | 'bottom' | 'left' | 'right';
const EDGES = ['top', 'bottom', 'left', 'right'] as const;
const STYLE_KEYS = {
	top: { width: 'borderTopWidth', color: 'borderTopColor', dash: 'borderTopDash' },
	bottom: { width: 'borderBottomWidth', color: 'borderBottomColor', dash: 'borderBottomDash' },
	left: { width: 'borderLeftWidth', color: 'borderLeftColor', dash: 'borderLeftDash' },
	right: { width: 'borderRightWidth', color: 'borderRightColor', dash: 'borderRightDash' },
} as const;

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
 * at the part's own edges and its inside lines between its cells.
 */
export function tableStyleBorders(
	entry: ParsedTableStyleEntry,
	table: PptxTableData,
	at: StaticCellPosition,
	resolveFill: (fill: ParsedTableStyleFill) => string | undefined,
): Partial<PptxTableCellStyle> {
	const first = { row: at.row === 0, column: at.column === 0 };
	const last = { row: at.lastRow === at.rows - 1, column: at.lastColumn === at.columns - 1 };
	const lines: Partial<Record<Edge, ParsedTableStyleBorder>> = {};
	const apply = (part: ParsedTableStyleBorders | undefined, edges: Record<Edge, boolean>) => {
		if (!part) return;
		for (const edge of EDGES) {
			const inside = edge === 'top' || edge === 'bottom' ? part.insideH : part.insideV;
			const line = edges[edge] ? (part[edge] ?? inside) : inside;
			if (line) lines[edge] = line;
		}
	};
	const outer = { top: first.row, bottom: last.row, left: first.column, right: last.column };
	const rowPart = { ...outer, top: true, bottom: true };
	const columnPart = { ...outer, left: true, right: true };
	const cellPart = { top: true, bottom: true, left: true, right: true };
	const band = (index: number, cycle: number | undefined) =>
		Math.floor(index / Math.max(1, cycle ?? 1)) % 2 === 0;

	apply(entry.wholeTblBorders, outer);
	const header = !!table.firstRowHeader && first.row;
	const total = !!table.lastRow && last.row;
	const lead = !!table.firstCol && first.column;
	const tail = !!table.lastCol && last.column;
	if (table.bandedRows && !header && !total)
		apply(
			band(at.row - (table.firstRowHeader ? 1 : 0), table.bandRowCycle)
				? entry.band1HBorders
				: entry.band2HBorders,
			rowPart,
		);
	if (table.bandedColumns && !lead && !tail)
		apply(
			band(at.column - (table.firstCol ? 1 : 0), table.bandColCycle)
				? entry.band1VBorders
				: entry.band2VBorders,
			columnPart,
		);
	if (tail) apply(entry.lastColBorders, columnPart);
	if (lead) apply(entry.firstColBorders, columnPart);
	if (total) apply(entry.lastRowBorders, rowPart);
	if (total && tail) apply(entry.seCellBorders, cellPart);
	if (total && lead) apply(entry.swCellBorders, cellPart);
	if (header) apply(entry.firstRowBorders, rowPart);
	if (header && tail) apply(entry.neCellBorders, cellPart);
	if (header && lead) apply(entry.nwCellBorders, cellPart);

	const style: Partial<PptxTableCellStyle> = {};
	for (const edge of EDGES) {
		const line = lines[edge];
		const keys = STYLE_KEYS[edge];
		// A theme line reference that was not resolved is not a line.
		if (!line || (line.lnRef && !line.color && !line.fill)) continue;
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
