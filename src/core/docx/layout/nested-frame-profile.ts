import type { LayoutBorder, LayoutTable } from './input';
export interface NestedFrameProfile {
	leftPx: number;
	rightPx: number;
	bottomPx: number;
}

/** The grid width plus the part of the outside strokes that extends beyond it. */
export function tableFrameWidth(widthPx: number, profile: NestedFrameProfile | undefined): number {
	return widthPx + ((profile?.leftPx ?? 0) + (profile?.rightPx ?? 0)) / 2;
}
const equal = (a: LayoutBorder | undefined, b: LayoutBorder | undefined) =>
	a !== undefined &&
	b !== undefined &&
	a.style === b.style &&
	a.color === b.color &&
	Math.abs(a.widthPx - b.widthPx) < 1e-6;
/** Two shared edges agree when both are absent or both are the same stroke. */
const same = (a: LayoutBorder | undefined, b: LayoutBorder | undefined) =>
	(a === undefined && b === undefined) || equal(a, b);
/**
 * A vertical merge removes the edge it covers: the continuing cell has no top, the cell above it no
 * bottom. Those absent edges are not conflicts, so the comparisons below skip them.
 */
function mergedAway(
	table: LayoutTable,
	rowIndex: number,
	column: number,
	side: 'top' | 'bottom',
	merges: boolean,
) {
	if (!merges) return false;
	const row = table.rows[rowIndex]!;
	const cell = row.cells[column]!;
	if (side === 'top') return cell.verticalMerge === 'continue';
	const below = table.rows[rowIndex + 1]?.cells.find(
		(other) => other.xPx === cell.xPx && other.widthPx === cell.widthPx,
	);
	return below?.verticalMerge === 'continue';
}
/** Frame geometry with consistent shared sides and row grids. Nested tables can take solid or double edges. */
export function nestedFrameProfile(
	table: LayoutTable,
	tableWidthPx = table.widthPx,
	/** Body tables only: vertical merges are measured to keep the model. */
	merges = false,
): NestedFrameProfile | undefined {
	const sides = table.rows.flatMap((row, rowIndex) =>
		row.cells.flatMap((cell, column) =>
			(['top', 'right', 'bottom', 'left'] as const)
				.filter(
					(side) =>
						(side !== 'top' && side !== 'bottom') ||
						!mergedAway(table, rowIndex, column, side, merges),
				)
				.map((side) => cell.borders?.[side]),
		),
	);
	if (sides.every((side) => !side)) return { leftPx: 0, rightPx: 0, bottomPx: 0 };
	// Shared inside edges can be absent. A table with only vertical rules has no horizontal frame.
	const hasHorizontal = table.rows.some((row) =>
		row.cells.some((cell) => cell.borders?.top || cell.borders?.bottom),
	);
	const solid = (side: LayoutBorder | undefined) => side?.style === 'solid' && side.widthPx > 0;
	// Double vertical rules also occupy this frame on a merged grid with simple horizontals.
	// Preserve fallback when a merge crosses compound or patterned horizontal edges: their
	// row insets and suppressed edges depend on how Word resolves the whole span.
	const mergedGrid = table.rows.some((row) =>
		row.cells.some((cell) => cell.verticalMerge || (cell.gridSpan ?? 1) > 1),
	);
	const allowDoubleEdges =
		merges &&
		(!mergedGrid ||
			table.rows.every((row) =>
				row.cells.every((cell) =>
					[cell.borders?.top, cell.borders?.bottom].every(
						(side) => !side || (solid(side) && !side.compound),
					),
				),
			));
	const double = (side: LayoutBorder | undefined) => side?.style === 'double' && side.widthPx > 0;
	const vertical = (side: LayoutBorder | undefined) =>
		solid(side) || ((!merges || allowDoubleEdges) && double(side));
	if (
		!table.rows.every((row) =>
			row.cells.every(
				(cell) =>
					(!cell.borders?.left || vertical(cell.borders.left)) &&
					(!cell.borders?.right || vertical(cell.borders.right)),
			),
		)
	)
		return undefined;
	if (
		!merges &&
		!table.rows.every((row, rowIndex) =>
			row.cells.every((cell) =>
				(['top', 'bottom'] as const).every(
					(side) =>
						solid(cell.borders?.[side]) ||
						double(cell.borders?.[side]) ||
						(!cell.borders?.[side] &&
							(!hasHorizontal ||
								(side === 'top' ? rowIndex > 0 : rowIndex + 1 < table.rows.length))),
				),
			),
		)
	)
		return undefined;
	// Known grid positions let nested rows span or split columns at different boundaries. For
	// the nested frame, the row must still cover the same continuous, outer-aligned extent.
	const gridKnown = table.rows.every((row) =>
		row.cells.every((cell) => cell.xPx !== undefined && cell.widthPx !== undefined),
	);
	if (gridKnown && !merges) {
		const start = table.rows[0]?.cells[0]?.xPx;
		const last = table.rows[0]?.cells.at(-1);
		if (start === undefined || !last) return undefined;
		const end = last.xPx! + last.widthPx!;
		if (
			!table.rows.every((row) => {
				let cursor = start;
				for (const cell of row.cells) {
					if (Math.abs(cell.xPx! - cursor) > 1e-6 || !(cell.widthPx! > 0)) return false;
					cursor += cell.widthPx!;
				}
				return Math.abs(cursor - end) <= 1e-6;
			})
		)
			return undefined;
	}
	const first = table.rows[0]!,
		left = first.cells[0]!.borders?.left,
		right = first.cells.at(-1)!.borders?.right;
	for (const [index, row] of table.rows.entries()) {
		if (
			(!gridKnown && row.cells.length !== first.cells.length) ||
			(!merges &&
				(!same(row.cells[0]?.borders?.left, left) ||
					!same(row.cells.at(-1)?.borders?.right, right)))
		)
			return undefined;
		const horizontal = row.cells[0]?.borders;
		for (const [column, cell] of row.cells.entries()) {
			const sourceWidth =
				cell.widthPx ?? (tableWidthPx === undefined ? undefined : tableWidthPx / row.cells.length);
			const paintWidth =
				sourceWidth === undefined
					? undefined
					: sourceWidth +
						((cell.borders?.left?.widthPx ?? 0) - (cell.borders?.right?.widthPx ?? 0)) / 2 +
						(column === row.cells.length - 1 ? (cell.borders?.right?.widthPx ?? 0) : 0);
			if (paintWidth !== undefined && paintWidth <= 0) return undefined;

			if (
				!merges &&
				(!same(cell.borders?.top, horizontal?.top) ||
					!same(cell.borders?.bottom, horizontal?.bottom))
			)
				return undefined;
			if (column && !same(row.cells[column - 1]?.borders?.right, cell.borders?.left))
				return undefined;
			if (index) {
				const above = table.rows[index - 1]!;
				const previous = gridKnown
					? above.cells.find(
							(other) =>
								other.xPx! <= cell.xPx! + 1e-6 && cell.xPx! < other.xPx! + other.widthPx! - 1e-6,
						)
					: above.cells[column];
				// On a known grid, a cell may extend past the row above (gridBefore, gridAfter there).
				if (
					(!previous && !gridKnown) ||
					(!gridKnown && (previous?.xPx !== cell.xPx || previous?.widthPx !== cell.widthPx)) ||
					(!merges && !same(previous?.borders?.bottom, cell.borders?.top))
				)
					return undefined;
			}
		}
	}
	return {
		leftPx: left?.widthPx ?? 0,
		rightPx: right?.widthPx ?? 0,
		bottomPx: Math.max(
			0,
			...table.rows.at(-1)!.cells.map((cell) => cell.borders?.bottom?.widthPx ?? 0),
		),
	};
}
