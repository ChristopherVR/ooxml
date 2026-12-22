// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Merging cells on a table with merged cells (table-structure-split.ts splits them). Results follow
// Word's (src/core/docx/__fixtures__/word-table-structure.json).
import type { Paragraph, Table, TableCell } from './model';
import { mergeOrigin, rowSpanOf, tableGrid, type GridCell, type TableGrid } from './table-grid';
import { copyTable, emptyCell, type IdFactory } from './table-structure-cells';
import { normalizeMerges } from './table-structure';
import type { Twips } from './units';

/** A rectangle of grid positions, inclusive on all four sides. */
export interface GridRect {
	firstRow: number;
	lastRow: number;
	firstCol: number;
	lastCol: number;
}

const isEmpty = (paragraph: Paragraph): boolean =>
	paragraph.runs.every((run) => !run.text && !run.contentControl);

/** Whether `cell` holds anything but empty paragraphs (text, a nested table, a content control). */
export const hasContent = (cell: TableCell): boolean =>
	!(cell.paragraphs.length === 1 && cell.paragraphs.every(isEmpty)) ||
	Boolean(cell.sourceBlocks?.some((block) => block.type === 'table')) ||
	Boolean(cell.nestedTables?.length);

const sumWidths = (table: Table, from: number, to: number): Twips | undefined =>
	table.grid ? (table.grid.slice(from, to + 1).reduce((sum, w) => sum + w, 0) as Twips) : undefined;

/** The distinct cells inside `rect`, or undefined when a merged cell sticks out of it. */
function cellsWithin(grid: TableGrid, rect: GridRect): GridCell[] | undefined {
	const found = new Set<GridCell>();
	for (let r = rect.firstRow; r <= rect.lastRow; r++)
		for (let c = rect.firstCol; c <= rect.lastCol; c++) {
			const entry = grid.cellAt(r, c);
			if (!entry) return undefined;
			found.add(entry);
		}
	for (const entry of found) {
		if (entry.col < rect.firstCol || entry.col + entry.span - 1 > rect.lastCol) return undefined;
		const origin = entry.cell.verticalMerge === 'continue' ? undefined : entry;
		if (origin) {
			if (origin.row + rowSpanOf(grid, origin) - 1 > rect.lastRow) return undefined;
		} else if (!found.has(grid.cellAt(entry.row - 1, entry.col) as GridCell)) return undefined;
	}
	return [...found];
}

/** Grows `rect` until no cell is cut by its edge: every merged cell it touches lies wholly inside. */
export function closeRect(table: Table, rect: GridRect): GridRect | undefined {
	const grid = tableGrid(table);
	if (!grid) return undefined;
	let current = { ...rect };
	for (let pass = 0; pass <= grid.columns + grid.rows.length; pass++) {
		let next = current;
		for (let r = current.firstRow; r <= current.lastRow; r++)
			for (let c = current.firstCol; c <= current.lastCol; c++) {
				const entry = grid.cellAt(r, c);
				if (!entry) return undefined;
				const origin = mergeOrigin(grid, entry);
				next = {
					firstRow: Math.min(next.firstRow, origin.row),
					lastRow: Math.max(next.lastRow, origin.row + rowSpanOf(grid, origin) - 1),
					firstCol: Math.min(next.firstCol, origin.col),
					lastCol: Math.max(next.lastCol, origin.col + origin.span - 1),
				};
			}
		if (JSON.stringify(next) === JSON.stringify(current)) return current;
		current = next;
	}
	return current;
}

/**
 * Merges the cells in `rect` into one: the first cell keeps its formatting and takes the others'
 * non-empty paragraphs after its own. Across rows the result is a vertical merge of
 * `lastCol - firstCol + 1` columns.
 */
export function mergeCells(table: Table, rect: GridRect, newId: IdFactory): Table | undefined {
	const next = copyTable(table);
	return mergeCellsIn(next, rect, newId) ? next : undefined;
}

/** `mergeCells` on `next` itself, a copy the caller owns; false, with nothing changed, if refused. */
export function mergeCellsIn(next: Table, rect: GridRect, newId: IdFactory): boolean {
	const grid = tableGrid(next);
	if (!grid) return false;
	const within = cellsWithin(grid, rect);
	if (!within) return false;
	const origins = within
		.filter((entry) => entry.cell.verticalMerge !== 'continue')
		.sort((a, b) => a.row - b.row || a.col - b.col);
	const [head, ...absorbed] = origins;
	if (!head || !absorbed.length) return false;
	if (absorbed.some((entry) => entry.cell.sourceBlocks?.length || entry.cell.nestedTables?.length))
		return false;
	const keep = head.cell;
	const paragraphs = [...keep.paragraphs];
	const extra = absorbed.flatMap((entry) =>
		hasContent(entry.cell) ? entry.cell.paragraphs.filter((p) => !isEmpty(p)) : [],
	);
	if (extra.length) {
		const lead = paragraphs.length === 1 && paragraphs.every(isEmpty) && !hasContent(keep);
		keep.paragraphs = lead ? structuredClone(extra) : [...paragraphs, ...structuredClone(extra)];
		if (lead) keep.paragraphs = [...structuredClone(extra)];
	}
	const width = rect.lastCol - rect.firstCol + 1;
	if (width > 1) keep.gridSpan = width;
	else delete keep.gridSpan;
	const total = sumWidths(next, rect.firstCol, rect.lastCol);
	if (keep.widthTwips !== undefined && total !== undefined) keep.widthTwips = total;
	if (rect.lastRow > rect.firstRow) keep.verticalMerge = 'restart';
	else delete keep.verticalMerge;
	for (let r = rect.firstRow; r <= rect.lastRow; r++) {
		const row = next.rows[r];
		if (!row) continue;
		const source = grid.rows[r] ?? [];
		const inside = source.filter(
			(entry) => entry.col >= rect.firstCol && entry.col + entry.span - 1 <= rect.lastCol,
		);
		const index = inside[0]?.index ?? 0;
		const replacement =
			r === rect.firstRow
				? keep
				: Object.assign(emptyCell(newId, keep, width, keep.widthTwips), {
						verticalMerge: 'continue' as const,
					});
		row.splice(index, inside.length, replacement);
	}
	normalizeMerges(next);
	return true;
}
