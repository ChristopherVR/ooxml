// Fixed-layout tables whose width follows the text column they are laid out in.
import { spacingAdditions } from '../cell-spacing';
import { sideEdgePx } from './border-reserve';
import type { LayoutTable } from './input';
import { placedCells } from './table-autofit-columns';
import {
	distributeColumns,
	type AutofitColumn,
	type AutofitTarget,
} from './table-autofit-distribute';
import { TWIP_PX } from './table-autofit-measure';

/**
 * Half the first row's outer left and right strokes (the first cell's resolved left border and the
 * last cell's right border, 0 for a side without one), in pixels.
 */
export function outerHalfStrokesPx(table: LayoutTable): number {
	const cells = table.rows[0]?.cells;
	return (sideEdgePx(cells?.[0], 'left') + sideEdgePx(cells?.at(-1), 'right')) / 2;
}

/**
 * Under the legacy cell margins, the text of a table with cell spacing keeps its place too: the space
 * around the outer cells and their strokes run past the text column on both sides.
 */
export const legacySpacingRoom = (table: LayoutTable): number =>
	table.cellSpacing?.gridPx ? 4 * table.cellSpacing.gridPx + 2 * outerHalfStrokesPx(table) : 0;

/** A fixed table with cell spacing at another width: the boxes scale, the space around them not. */
function scaleSpacedTable(table: LayoutTable, target: number, spacingPx: number): LayoutTable {
	const placed = placedCells(table);
	const count = Math.max(
		...placed.map((row, index) => {
			const last = row.at(-1);
			return (last ? last.start + last.span : 0) + (table.rows[index]!.gridAfter ?? 0);
		}),
	);
	const edges = [0];
	for (const width of spacingAdditions(count, spacingPx)) edges.push(edges.at(-1)! + width);
	const total = edges.at(-1)!;
	const k = Math.max(0, target - total) / Math.max(1e-6, (table.widthPx ?? 0) - total);
	const move = (x: number, column: number) => (x - edges[column]!) * k + edges[column]!;
	return {
		...table,
		widthPx: move(table.widthPx ?? 0, count),
		rows: table.rows.map((row, index) => ({
			...row,
			cells: row.cells.map((cell, cellIndex) => {
				if (cell.xPx === undefined || cell.widthPx === undefined) return cell;
				const { start, span } = placed[index]![cellIndex]!;
				const xPx = move(cell.xPx, start);
				return { ...cell, xPx, widthPx: move(cell.xPx + cell.widthPx, start + span) - xPx };
			}),
		})),
	};
}

/** A fixed table with its columns shared out again for its own text column. */
function placeFixedColumns(table: LayoutTable, columns: AutofitColumn[], target: AutofitTarget) {
	const widths = distributeColumns(columns, target);
	// The columns are whole twips, the share of the text column need not be.
	const total = widths.reduce((sum, width) => sum + width, 0) * TWIP_PX;
	const k =
		target.targetPx && Math.abs(target.targetPx - total) < TWIP_PX ? target.targetPx / total : 1;
	const edges = [0];
	for (const width of widths) edges.push(edges.at(-1)! + width * TWIP_PX * k);
	const edge = (column: number) => edges[Math.min(column, columns.length)]!;
	const placed = placedCells(table);
	return {
		...table,
		widthPx: edges.at(-1)!,
		rows: table.rows.map((row, index) => ({
			...row,
			cells: row.cells.map((cell, cellIndex) => {
				const { start, span } = placed[index]![cellIndex]!;
				return { ...cell, xPx: edge(start), widthPx: edge(start + span) - edge(start) };
			}),
		})),
	};
}

/**
 * A fixed table whose columns depend on the text column, laid out for its own one (see
 * `fixedTableGrid`): one with a percentage width, or an automatic one with percentage cells. From
 * mode 15 the share is of the column less the outer half strokes; a table without left and right
 * borders keeps the whole column (#1094).
 */
export function fitFixedTable(table: LayoutTable, availablePx: number): LayoutTable {
	const room =
		table.fixedLegacyMarginsPx !== undefined
			? availablePx + table.fixedLegacyMarginsPx + legacySpacingRoom(table)
			: Math.max(0, availablePx - outerHalfStrokesPx(table));
	const target = table.fixedWidthFraction && table.fixedWidthFraction * room;
	if (table.fixedColumns)
		return placeFixedColumns(table, table.fixedColumns, {
			availablePx: room,
			...(target ? { targetPx: target } : {}),
		});
	const width = table.widthPx ?? 0;
	if (!target || !(width > 0) || Math.abs(target - width) < 1e-6) return table;
	return scaleSpacedTable(table, target, table.cellSpacing?.gridPx ?? 0);
}
