// Right-to-left tables (`w:bidiVisual`), measured in Word 16 (__fixtures__/table-right-to-left).
// The first cell of a row is at the right and the others follow to the left. `left` in the borders,
// the alignment and the indent means the side where a row starts, so all of those turn round with
// the columns; the cell margins do not: a left margin is at the left of its cell.
//
// A table is adapted and its columns are measured in the order of the file. Then `mirrorTable`
// turns the result round, cells included, so that everything after it lays out and paints from left
// to right as for any other table. What follows the reading order (notes, tagged PDF, screen
// readers) goes through the cells of a `mirrored` table from the last to the first.
import { sideEdgePx } from './border-reserve';
import type {
	LayoutCellBorders,
	LayoutTable,
	LayoutTableCell,
	LayoutTableFloating,
	LayoutTableRow,
} from './input';
import type { NestedFrameProfile } from './nested-frame-profile';

type Sides<T> = { left?: T; right?: T };
function turned<T extends Sides<unknown> | undefined>(sides: T): T {
	if (!sides) return sides;
	const { left, right, ...rest } = sides;
	return {
		...rest,
		...(right !== undefined && { left: right }),
		...(left !== undefined && { right: left }),
	} as T;
}

function mirrorCell(cell: LayoutTableCell, totalPx: number): LayoutTableCell {
	const { borders, mergeEdges, edgePx, xPx, widthPx } = cell;
	return {
		...cell,
		...(xPx !== undefined && widthPx !== undefined && { xPx: totalPx - xPx - widthPx }),
		...(borders && { borders: turned<LayoutCellBorders>(borders) }),
		...(mergeEdges && { mergeEdges: turned<LayoutCellBorders>(mergeEdges) }),
		...(edgePx && { edgePx: turned(edgePx) }),
	};
}

function mirrorRow(row: LayoutTableRow, totalPx: number, columns: number): LayoutTableRow {
	const {
		cellSpacing,
		gridBefore,
		gridAfter: _after,
		widthBeforePx,
		widthAfterPx,
		widthBeforeFraction,
		widthAfterFraction,
		...rest
	} = row;
	const end = row.cells.reduce((sum, cell) => sum + (cell.gridSpan ?? 1), gridBefore ?? 0);
	return {
		...rest,
		mirrored: true,
		cells: row.cells.map((cell) => mirrorCell(cell, totalPx)).reverse(),
		...(columns > end && { gridBefore: columns - end }),
		...(gridBefore && { gridAfter: gridBefore }),
		...(widthAfterPx !== undefined && { widthBeforePx: widthAfterPx }),
		...(widthBeforePx !== undefined && { widthAfterPx: widthBeforePx }),
		...(widthAfterFraction !== undefined && { widthBeforeFraction: widthAfterFraction }),
		...(widthBeforeFraction !== undefined && { widthAfterFraction: widthBeforeFraction }),
		...(cellSpacing && {
			cellSpacing: {
				...cellSpacing,
				...(cellSpacing.outline && { outline: turned<LayoutCellBorders>(cellSpacing.outline) }),
			},
		}),
	};
}

/** How far a floating table is from where one that runs to the right would be put. */
function floatShift(table: LayoutTable, leftPx: number, rightPx: number) {
	const { startEdgePx, legacyMarginPx } = table.rightToLeft!;
	if (legacyMarginPx !== undefined)
		return { left: -leftPx, center: (rightPx - leftPx) / 2, right: rightPx };
	const inner = -startEdgePx / 2;
	return { left: inner - leftPx, center: inner - leftPx / 2, right: inner };
}

/** `table`, its columns measured, with them running from right to left where the file says so. */
export function mirrorTable(table: LayoutTable): LayoutTable {
	if (!table.rightToLeft || table.mirrored) return table;
	const totalPx = table.rows.reduce(
		(widest, { cells }) =>
			cells.reduce((edge, { xPx = 0, widthPx = 0 }) => Math.max(edge, xPx + widthPx), widest),
		table.widthPx ?? 0,
	);
	const columns = Math.max(
		...table.rows.map(({ cells, gridBefore = 0, gridAfter = 0 }) =>
			cells.reduce((sum, cell) => sum + (cell.gridSpan ?? 1), gridBefore + gridAfter),
		),
	);
	const rows = table.rows.map((row) => mirrorRow(row, totalPx, columns));
	const outer = rows[0]?.cells;
	const leftPx = sideEdgePx(outer?.[0], 'left') / 2;
	const rightPx = sideEdgePx(outer?.at(-1), 'right') / 2;
	for (const row of rows) if (row.cellSpacing) row.cellSpacing.edgeInsetPx = leftPx;
	return {
		...table,
		mirrored: true,
		...(table.widthPx !== undefined && { widthPx: totalPx }),
		rows,
		...(table.floating && {
			floating: { ...table.floating, shiftPx: floatShift(table, leftPx, rightPx) },
		}),
	};
}

/** The part of `floating.shiftPx` that its alignment takes. */
export function mirroredFloatShift({ shiftPx, alignH }: LayoutTableFloating): number {
	if (!shiftPx) return 0;
	return alignH === 'center'
		? shiftPx.center
		: alignH === 'right' || alignH === 'outside'
			? shiftPx.right
			: shiftPx.left;
}

/**
 * Where a mirrored table starts in a text column, from its left. Without an alignment the outer line
 * of its first column is at the right edge. Measured, not in the standard: Word leaves half of the
 * border between the last two columns free there too (from mode 15), or lets a table with cell
 * spacing overhang by that border and one spacing (older documents).
 */
export function mirroredTableX(
	table: LayoutTable,
	columnPx: number,
	profile: NestedFrameProfile | undefined,
): number {
	const { startEdgePx, legacyMarginPx } = table.rightToLeft!;
	const widthPx = table.widthPx ?? columnPx;
	const leftPx = (profile?.leftPx ?? 0) / 2;
	const rightPx = (profile?.rightPx ?? 0) / 2;
	const indentPx = table.indentPx ?? 0;
	if (legacyMarginPx !== undefined) {
		const spacing = table.rows[0]?.cellSpacing;
		// The last cell's own gap at its left; the only cell of a row has the table's edge there.
		const cells = table.rows[0]?.cells;
		const outsetPx = !spacing
			? 0
			: cells?.length === 1
				? 2 * spacing.px + sideEdgePx(cells[0], 'left')
				: spacing.px + startEdgePx;
		if (table.alignment === 'center') return (columnPx - widthPx) / 2 - leftPx;
		if (table.alignment === 'right') return -legacyMarginPx - outsetPx - leftPx;
		return columnPx - indentPx - widthPx - leftPx + outsetPx;
	}
	const atStart = columnPx - widthPx - rightPx - startEdgePx / 2 - leftPx;
	if (table.alignment === 'center') return (atStart - leftPx) / 2;
	return table.alignment === 'right' ? -leftPx : atStart - indentPx;
}

/** The items of a row in reading order: those of a mirrored table lie the other way round. */
export const inReadingOrder = <T>(items: readonly T[], mirrored: boolean | undefined): T[] =>
	mirrored ? [...items].reverse() : [...items];
