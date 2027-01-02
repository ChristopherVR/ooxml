// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Moving a column border or a row's lower border of a table by hand. What a border takes with it was
// recorded in Word 16 (build 16.0.20625, __fixtures__/table-resize): the object model names the same
// four ways as Word's documented mouse gestures (`WdRulerStyle`), and every one keeps the layout
// type, writes each cell's width as it is drawn and carries the change into the table's own width
// (twips add up, a percentage keeps its share, an automatic width stays automatic).
import { spacingAdditions, tableCellSpacing } from './cell-spacing';
import type { Table } from './model';
import { resolveTableLevelProperties } from './resolve-table';
import { tableGrid, tooManyColumns, type TableGrid } from './table-grid';
import type { TableRowProperties, TableStyleCatalog } from './table-model';
import { edgesOf, regridFromEdges } from './table-regrid';
import { copyTable } from './table-structure-cells';
import { signedTwips, twips } from './units';

/**
 * What moves with a column border: the column beyond it alone (a plain drag), the rest of the table
 * (Shift), or the columns beyond it in proportion (Ctrl) or evenly (Ctrl+Shift) while the table
 * keeps its width.
 */
export type ColumnDragMode = 'neighbour' | 'table' | 'proportional' | 'even';

export interface ColumnEdgeMove {
	/** The grid line: 0 is the edge the table starts at, the number of columns the one it ends at. */
	edge: number;
	/** How far it moves, in twips, away from the start of the table. */
	deltaTwips: number;
	mode: ColumnDragMode;
	/** The grid columns as they are drawn, when that is not what `w:tblGrid` says. */
	widths?: readonly number[];
	/** The narrowest a cell gets. */
	minTwips?: number;
	/** Another row's cell edge this near takes the border. */
	snapTwips?: number;
	/** Keep the grid columns, and so every cell's span: only widths change. */
	keepGrid?: boolean;
}

export interface MovedColumnEdge {
	table: Table;
	/** Whether cells span other columns than before. */
	regridded: boolean;
	/** How far the border went. */
	movedTwips: number;
}

/** The narrowest column Word 16 leaves beside a column set wider (`wdAdjustFirstColumn`). */
export const NARROWEST_COLUMN_TWIPS = 40;
/** Word takes no measurement of a table past 22 inches. */
export const WIDEST_TWIPS = 31680;
const MODEL_OPTIONS = { allowTrailingGaps: true };

const clamp = (value: number, low: number, high: number) => Math.min(high, Math.max(low, value));

/** The grid lines of `table`, in twips; undefined when it has no sound grid. */
export function linesOf(
	table: Table,
	layout: TableGrid,
	drawn: readonly number[] | undefined,
): number[] | undefined {
	const widths: readonly number[] | undefined = drawn ?? table.grid;
	return widths?.length === layout.columns && widths.every((width) => width >= 0)
		? edgesOf(widths)
		: undefined;
}

/** How far the border may go either way: no cell beside it gets narrower than `minTwips`. */
function limits(layout: TableGrid, lines: readonly number[], move: ColumnEdgeMove) {
	const { edge, mode, minTwips = NARROWEST_COLUMN_TWIPS } = move;
	const at = lines[edge]!;
	const total = lines.at(-1)!;
	let low = edge ? -at : -WIDEST_TWIPS;
	let high = WIDEST_TWIPS - total;
	const room = (from: number, to: number) => {
		const width = lines[to]! - lines[from]!;
		return width - Math.min(minTwips, width);
	};
	const alone = mode === 'neighbour';
	for (const cells of layout.rows)
		for (const { col, span } of cells) {
			if (col + span === edge) low = Math.max(low, -room(col, edge));
			if (col === edge && alone) high = Math.min(high, room(edge, col + span));
		}
	if (mode === 'proportional' || mode === 'even') {
		high = 0;
		for (let col = edge; col < layout.columns; col++) high += room(col, col + 1);
	}
	if (!edge && mode === 'table') high = WIDEST_TWIPS;
	return { low: Math.min(0, low), high: Math.max(0, high) };
}

/** The nearest grid line to `target` within reach that is not the moved one. */
export function snappedLine(
	lines: readonly number[],
	{ edge, snapTwips = 0 }: Pick<ColumnEdgeMove, 'edge' | 'snapTwips'>,
	target: number,
) {
	let best = target;
	let reach = snapTwips + 1;
	lines.forEach((line, index) => {
		if (index === edge || Math.abs(line - target) >= reach) return;
		best = line;
		reach = Math.abs(line - target);
	});
	return best;
}

/** Every grid line after the border at `edge` moved by `delta`, measured from the old start edge. */
function movedLines(lines: readonly number[], edge: number, delta: number, mode: ColumnDragMode) {
	const from = lines[edge]!;
	const total = lines.at(-1)!;
	const to = from + delta;
	const beyond = lines.length - 1 - edge;
	return lines.map((line, index) => {
		if (index < edge) return line;
		if (index === edge) return to;
		if (mode === 'table') return line + delta;
		if (mode === 'neighbour' || !beyond) return line;
		if (mode === 'even') return Math.round(to + ((total - to) * (index - edge)) / beyond);
		return Math.round(to + ((line - from) * (total - to)) / Math.max(1, total - from));
	});
}

/** What the border at the end of the table takes with it: there is no column beyond it to share with. */
const modeAt = ({ edge, mode }: ColumnEdgeMove, columns: number): ColumnDragMode =>
	edge === columns ? 'table' : mode;

/** How far a drag by `deltaTwips` really takes the border, for the guide line. */
export function columnEdgeTravel(table: Table, move: ColumnEdgeMove): number | undefined {
	const layout = tableGrid(table, MODEL_OPTIONS);
	const lines = layout && linesOf(table, layout, move.widths);
	if (!layout || !lines || move.edge < 0 || move.edge > layout.columns) return undefined;
	const mode = modeAt(move, layout.columns);
	const range = limits(layout, lines, { ...move, mode });
	if (move.keepGrid) {
		// Only up to the next grid line: past it the cells would span other columns.
		const { edge } = move;
		if (edge) range.low = Math.max(range.low, lines[edge - 1]! + 1 - lines[edge]!);
		if (mode === 'neighbour')
			range.high = Math.min(range.high, lines[edge + 1]! - 1 - lines[edge]!);
	}
	const at = lines[move.edge]!;
	const delta = Math.round(clamp(move.deltaTwips, range.low, range.high));
	if (move.keepGrid || mode !== 'neighbour' || !delta) return delta || 0;
	return clamp(snappedLine(lines, move, at + delta) - at, range.low, range.high);
}

/** Moves a column border; undefined when the table has no such border or nothing would move. */
export function moveColumnEdge(
	table: Table,
	move: ColumnEdgeMove,
	styles?: TableStyleCatalog,
): MovedColumnEdge | undefined {
	const delta = columnEdgeTravel(table, move);
	const layout = tableGrid(table, MODEL_OPTIONS);
	const lines = layout && linesOf(table, layout, move.widths);
	if (!delta || !layout || !lines) return undefined;
	const { edge } = move;
	const mode = modeAt(move, layout.columns);
	// Moving the start edge with Shift moves the table: no column changes.
	const shifted = !edge && mode === 'table' ? lines : movedLines(lines, edge, delta, mode);
	const origin = shifted[0]!;
	const target = shifted.map((line) => line - origin);
	const next = copyTable(table);
	const space = tableCellSpacing(table, styles)?.[0] ?? 0;
	const added = edgesOf(space ? spacingAdditions(layout.columns, space) : target.slice(1).fill(0));
	const placed = layout.rows.map((cells) =>
		cells.map(({ row, index, col, span }) => {
			const [left, right] = [target[col]!, target[col + span]!];
			const cell = next.rows[row]![index]!;
			// A grid column holds the space around the cells too.
			cell.widthTwips = twips(Math.max(1, right - left - (added[col + span]! - added[col]!)));
			delete cell.widthPercent;
			return { index, left, right };
		}),
	);
	const regridded = target.some((line, index) => index > 0 && line <= target[index - 1]!);
	if (regridded) {
		if (move.keepGrid || !regridFromEdges(next, placed, [target.at(-1)!])) return undefined;
		const grid = tableGrid(next, MODEL_OPTIONS);
		if (!grid || tooManyColumns(grid.columns, layout.columns)) return undefined;
	} else {
		next.grid = target.slice(1).map((line, index) => twips(line - target[index]!));
		moveRowGaps(next, table, layout, target);
	}
	settleTable(next, table, target.at(-1)! / Math.max(1, lines.at(-1)!), styles, {
		grown: target.at(-1)! - lines.at(-1)!,
		start: edge ? 0 : delta,
	});
	return { table: next, regridded, movedTwips: delta };
}

/** The widths of the columns a row leaves empty before and after its cells, where it names them. */
function moveRowGaps(next: Table, table: Table, layout: TableGrid, lines: readonly number[]): void {
	if (!table.rowProperties?.some((row) => row?.gridBefore || row?.gridAfter)) return;
	next.rowProperties = next.rows.map((_, row) => {
		const properties: TableRowProperties = { ...table.rowProperties?.[row] };
		const [first, last] = [layout.rows[row]?.[0], layout.rows[row]?.at(-1)];
		if (first && properties.widthBeforeTwips !== undefined)
			properties.widthBeforeTwips = twips(lines[first.col]!);
		if (last && properties.widthAfterTwips !== undefined)
			properties.widthAfterTwips = twips(lines.at(-1)! - lines[last.col + last.span]!);
		return properties;
	});
}

/** The table's own width and indent after its columns grew by `grown` from `start` on. */
function settleTable(
	next: Table,
	table: Table,
	share: number,
	styles: TableStyleCatalog | undefined,
	{ grown, start }: { grown: number; start: number },
): void {
	if (table.widthTwips) next.widthTwips = twips(Math.max(1, table.widthTwips + grown));
	// In the steps of the file.
	else if (table.widthPercent !== undefined)
		next.widthPercent = Math.round(table.widthPercent * share * 5000) / 5000;
	const styled = resolveTableLevelProperties(table.style ? { style: table.style } : {}, styles);
	const alignment = table.alignment ?? styled.alignment;
	// A centred or right-aligned table has no indent: it is placed again by its new width.
	if (start && alignment !== 'center' && alignment !== 'right')
		next.indentTwips = signedTwips(
			clamp((table.indentTwips ?? styled.indentTwips ?? 0) + start, -WIDEST_TWIPS, WIDEST_TWIPS),
		);
}

/** A row's properties with the height its lower border was moved to; an exact height stays exact. */
export function withRowHeight(
	row: TableRowProperties | null | undefined,
	heightTwips: number,
): TableRowProperties {
	return {
		...row,
		heightTwips: twips(Math.round(clamp(heightTwips, 1, WIDEST_TWIPS))),
		heightRule: row?.heightRule === 'exact' ? 'exact' : 'atLeast',
	};
}
