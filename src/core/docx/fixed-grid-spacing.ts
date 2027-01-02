import { spacingAdditions } from './cell-spacing';
import type { Table } from './model';
import { isWidthFraction, widthFraction } from './table-width';
import { twips, type Twips } from './units';

export type FixedGridTable = Pick<
	Table,
	| 'grid'
	| 'layout'
	| 'widthTwips'
	| 'widthPercent'
	| 'rows'
	| 'rowProperties'
	| 'cellMargins'
	| 'borders'
>;

/** The text column `fixedTableGrid` assumes when it is not given one (Letter, 1in margins). */
export const NOMINAL_TEXT_COLUMN_TWIPS = 9360;
/** Word's half outer strokes (0.5 pt rules) inside a percentage table width, in twips. */
export const OUTER_STROKES_TWIPS = 8;
const DEFAULT_SIDE_MARGIN_TWIPS = 108;
/** What Word leaves a cell between its margins and borders when a table shrinks. */
const NARROWEST_CONTENT_TWIPS = 18;

/** Grows boxes in proportion, or takes what is too much from the room each has over its narrowest. */
function fit(boxes: number[], target: number, narrowest: number): number[] {
	const sum = boxes.reduce((total, width) => total + width, 0);
	if (!(sum > 0) || Math.abs(sum - target) < 1) return boxes;
	if (target > sum) return boxes.map((width) => (width * target) / sum);
	const spare = boxes.map((width) => Math.max(0, width - narrowest));
	const room = spare.reduce((total, width) => total + width, 0);
	const taken = room > 0 ? Math.min(1, (sum - target) / room) : 0;
	return boxes.map((width, index) => width - spare[index]! * taken);
}

/**
 * The columns of a fixed-layout table whose first row has cell spacing (measured in Word 16,
 * `__fixtures__/table-cell-spacing`): `w:tcW` is the width of a cell's box, `w:tblGrid` and
 * `w:tblW` also hold the space around the boxes, and boxes that do not fit the table's own width
 * are fitted to it. A table without cell widths keeps its grid.
 */
export function spacedFixedGrid(
	table: FixedGridTable,
	grid: readonly Twips[],
	spacing: number,
	textColumnTwips: number | undefined,
	plainGrid: (table: FixedGridTable, textColumnTwips?: number) => readonly Twips[] | undefined,
): Twips[] {
	const cells = table.rows.flat();
	const shares = cells.some((cell) => isWidthFraction(cell.widthPercent));
	if (!shares && !cells.some((cell) => cell.widthTwips)) return [...grid];
	const added = spacingAdditions(grid.length, spacing);
	const total = added.reduce((sum, width) => sum + width, 0);
	const share = widthFraction(table.widthPercent);
	const own =
		table.widthTwips ||
		(share !== undefined
			? share * ((textColumnTwips ?? NOMINAL_TEXT_COLUMN_TWIPS) - OUTER_STROKES_TWIPS)
			: undefined);
	const target = own === undefined ? undefined : Math.max(1, own - total);
	const { widthTwips: _width, widthPercent: _percent, ...kept } = table;
	const inner: FixedGridTable = {
		...kept,
		...(shares && target !== undefined ? { widthTwips: twips(Math.round(target)) } : {}),
		grid: grid.map((width, index) => twips(Math.max(1, width - added[index]!))),
		// A merged cell's box runs over the space between its columns.
		rows: table.rows.map((row) =>
			row.map((cell) => {
				const gaps = 2 * spacing * ((cell.gridSpan ?? 1) - 1);
				return gaps && cell.widthTwips
					? { ...cell, widthTwips: twips(Math.max(1, cell.widthTwips - gaps)) }
					: cell;
			}),
		),
	};
	const boxes = plainGrid(
		inner,
		textColumnTwips === undefined ? undefined : textColumnTwips - total,
	)!;
	const strokes = ((table.borders?.insideV?.sizeEighthPoints ?? 0) * 20) / 8;
	const narrowest =
		(table.cellMargins?.left ?? DEFAULT_SIDE_MARGIN_TWIPS) +
		(table.cellMargins?.right ?? DEFAULT_SIDE_MARGIN_TWIPS) +
		2 * strokes +
		NARROWEST_CONTENT_TWIPS;
	const fitted = target === undefined || shares ? boxes : fit([...boxes], target, narrowest);
	return fitted.map((width, index) => twips(Math.round(width) + added[index]!));
}
