// AutoFit table columns (ECMA-376 17.4.53 `w:tblLayout`, 17.4.64 `w:tblW`, 17.4.72 `w:tcW`). The
// rules were fitted to the grids Word saves (docx/__fixtures__/table-autofit/word-grids.json):
//   - every column has a minimum and a maximum content width (table-autofit-measure.ts); a column
//     whose cells have a preferred width takes the largest of them (never below its minimum);
//   - a merged cell spreads its minimum over its columns in proportion to their minimum plus
//     maximum, and its maximum in proportion to their maximum, where it needs more room;
//   - an automatic-width table takes every column at its maximum when they fit, otherwise the
//     columns without a preferred width shrink between their minimum and maximum, and only then
//     the preferred ones; a table with a width grows the columns in proportion to their maximum;
//   - widths are whole twips adding up to the table width.
import type { LayoutBlock, LayoutTable, LayoutTableCell } from './input';
import type { TextMeasurer } from './measure';
import { DIRECT_SPAN_SUM } from './grid-sums';
import { cellRange, sideStrokesPx, TWIP_PX, type ContentRange } from './table-autofit-measure';
import { spacingAdditions } from '../cell-spacing';
import {
	distributeColumns,
	type AutofitColumn,
	type AutofitPercentSegment,
} from './table-autofit-distribute';
import { nestedFrameProfile } from './nested-frame-profile';
import { applyRowGapWidths } from './table-autofit-gaps';

type Table = Extract<LayoutBlock, { kind: 'table' }>;

export const AUTOFIT_SPAN_PREFERRED_NOTE =
	'AutoFit tables size a merged cell’s preferred width like its content, which has not been measured against Word.';

interface Placed {
	cell: LayoutTableCell;
	start: number;
	span: number;
}

interface PreferredSpan {
	start: number;
	end: number;
	widthPx: number;
}

function placedCells(table: Table): Placed[][] {
	return table.rows.map((row) => {
		let start = row.gridBefore ?? 0;
		return row.cells.map((cell) => {
			const span = Math.max(1, cell.gridSpan ?? 1);
			const placed = { cell, start, span };
			start += span;
			return placed;
		});
	});
}

/**
 * These segment shares are usable only when no other row exposes their inner boundaries or gives
 * them a conflicting preferred width. A row whose single cell spans the whole width is neutral.
 */
function sharedPercentSegments(
	rows: Placed[][],
	table: LayoutTable,
	count: number,
): AutofitPercentSegment[] | undefined {
	let segments: AutofitPercentSegment[] | undefined;
	for (const [index, row] of rows.entries()) {
		const input = table.rows[index];
		if (input?.fixedGrid || row[0]?.start !== 0) return undefined;
		const last = row.at(-1);
		if (!last || last.start + last.span !== count || input?.gridAfter) return undefined;
		if (row.length === 1 && last.cell.preferredFraction === 1) continue;
		const pattern: AutofitPercentSegment[] = [];
		for (const { cell, span } of row) {
			const fraction = cell.preferredFraction;
			if (!(fraction !== undefined && fraction > 0) || cell.preferredWidthPx !== undefined)
				return undefined;
			pattern.push({ span, fraction });
		}
		if (!segments) segments = pattern;
		else if (
			segments.length !== pattern.length ||
			segments.some(
				({ span, fraction }, i) => span !== pattern[i]!.span || fraction !== pattern[i]!.fraction,
			)
		)
			return undefined;
	}
	return segments && segments.length > 1 && segments.some(({ span }) => span > 1)
		? segments
		: undefined;
}

/** Spreads `total` over the columns in proportion to `weight`, raising only where it adds room. */
function spread(
	columns: AutofitColumn[],
	total: number,
	weight: (column: AutofitColumn) => number,
	apply: (column: AutofitColumn, share: number) => void,
): void {
	const sum = columns.reduce((acc, column) => acc + weight(column), 0);
	for (const column of columns)
		apply(column, sum > 0 ? (total * weight(column)) / sum : total / columns.length);
}

/** Resolve consistent absolute constraints for a table whose rows omit different grid columns. */
function inferPreferredColumns(columns: AutofitColumn[], spans: PreferredSpan[]): boolean {
	const preferred = columns.map((column) => column.preferredPx);
	const coveredWidth = ({ start, end }: PreferredSpan) =>
		preferred.slice(start, end).reduce<number>((sum, width) => sum + (width ?? 0), 0);
	for (const span of spans) {
		const unknown = [];
		for (let index = span.start; index < span.end; index++)
			if (preferred[index] === undefined) unknown.push(index);
		const [index] = unknown;
		const width = span.widthPx - coveredWidth(span);
		if (
			unknown.length === 1 &&
			index !== undefined &&
			columns[index]?.preferredFraction === undefined &&
			width >= TWIP_PX
		)
			preferred[index] = width;
	}
	if (
		!preferred.every((width) => width !== undefined) ||
		spans.some((span) => Math.abs(span.widthPx - coveredWidth(span)) >= TWIP_PX / 2)
	)
		return false;
	columns.forEach((column, index) => {
		column.preferredPx = preferred[index]!;
	});
	return true;
}

/** The cell with the preferred width of its columns alone: a merged box runs over their gaps. */
function withoutInnerGaps(placed: Placed, spacingPx: number): Placed {
	const { cell, span } = placed;
	if (span < 2 || cell.preferredWidthPx === undefined) return placed;
	const preferredWidthPx = Math.max(0, cell.preferredWidthPx - 2 * spacingPx * (span - 1));
	return { ...placed, cell: { ...cell, preferredWidthPx } };
}

/** Column minimum, maximum and preferred widths from the cells. */
function measureColumns(
	table: Table,
	count: number,
	measurer: TextMeasurer,
	note: (message: string) => void,
	textWidthPx?: number,
): AutofitColumn[] {
	const columns: AutofitColumn[] = Array.from({ length: count }, () => ({ minPx: 0, maxPx: 0 }));
	// Columns that some unmerged cell starts in; the others only exist inside merged cells.
	const ownCell = new Array<boolean>(count).fill(false);
	const nested = (inner: Table): ContentRange => tableRange(inner, measurer, note);
	const spans: { placed: Placed; range: ContentRange }[] = [];
	const rows = placedCells(table);
	const { cellSpacing } = table;
	for (const [index, row] of rows.entries()) {
		if (table.rows[index]?.fixedGrid) continue;
		for (const cell of row) {
			if (cell.start >= count) continue;
			const placed = cellSpacing?.gridPx ? withoutInnerGaps(cell, cellSpacing.gridPx) : cell;
			const range = cellRange(placed.cell, measurer, nested, cellSpacing !== undefined);
			if (placed.span > 1) {
				if (cellSpacing?.gridPx) {
					const gaps = 2 * cellSpacing.gridPx * (placed.span - 1);
					range.minPx = Math.max(0, range.minPx - gaps);
					range.maxPx = Math.max(0, range.maxPx - gaps);
				}
				spans.push({ placed, range });
				continue;
			}
			ownCell[placed.start] = true;
			const column = columns[placed.start]!;
			const margins =
				(placed.cell.padding?.left ?? 0) +
				(placed.cell.padding?.right ?? 0) +
				(cellSpacing ? sideStrokesPx(placed.cell) : 0);
			column.marginPx = Math.max(column.marginPx ?? 0, margins);
			column.minPx = Math.max(column.minPx, range.minPx);
			column.maxPx = Math.max(column.maxPx, range.maxPx);
			const { preferredWidthPx, preferredFraction } = placed.cell;
			if (preferredWidthPx !== undefined)
				column.preferredPx = Math.max(column.preferredPx ?? 0, preferredWidthPx);
			else if (preferredFraction !== undefined)
				column.preferredFraction = Math.max(column.preferredFraction ?? 0, preferredFraction);
		}
	}
	const rowEnds = rows.map((row) => {
		const cell = row.at(-1);
		return cell ? cell.start + cell.span : 0;
	});
	for (const { start, span, widthPx } of applyRowGapWidths(
		table.rows,
		rowEnds,
		columns,
		ownCell,
		spans.length > 0,
		textWidthPx,
	)) {
		spans.push({
			placed: { cell: { paragraphs: [], preferredWidthPx: widthPx }, start, span },
			range: { minPx: 0, maxPx: 0 },
		});
	}
	spans.sort((a, b) => a.placed.span - b.placed.span);
	// A column that only exists inside merged cells has no content of its own: Word sizes it from
	// the preferred widths of the merged cells around it (2405: a 37.5 pt column between a
	// three-column and a two-column merge), with or without a table width.
	const usedPreferredSpans =
		(table.autofit?.widthPx !== undefined || ownCell.includes(false)) &&
		rowEnds.includes(count) &&
		(rowEnds.some((end) => end > 0 && end < count) ||
			ownCell.includes(false) ||
			spans.some(
				({ placed }) => placed.cell.noWrap && placed.cell.preferredWidthPx !== undefined,
			)) &&
		inferPreferredColumns(
			columns,
			spans.flatMap(({ placed: { start, span, cell } }) =>
				cell.preferredWidthPx !== undefined && start + span <= count
					? [{ start, end: start + span, widthPx: cell.preferredWidthPx }]
					: [],
			),
		);
	// A span that repeats one already applied (same columns, same measured range and preferred
	// width) cannot raise anything again, so tables that repeat a wide merged cell on every row
	// pay for it once instead of once per row.
	const applied = new Set<string>();
	for (const { placed, range } of spans) {
		const key = `${placed.start}:${placed.span}:${range.minPx}:${range.maxPx}:${placed.cell.preferredWidthPx}`;
		if (placed.cell.preferredWidthPx !== undefined && !usedPreferredSpans)
			note(AUTOFIT_SPAN_PREFERRED_NOTE);
		// Only wide spans are deduplicated: re-spreading a short one can still move columns by a
		// pixel, and ordinary tables keep the widths they always had.
		if (placed.span > DIRECT_SPAN_SUM) {
			if (applied.has(key)) continue;
			applied.add(key);
		}
		const covered = columns.slice(placed.start, placed.start + placed.span);
		const preferred = placed.cell.preferredWidthPx;
		const maxPx = Math.max(range.maxPx, preferred ?? 0);
		if (range.minPx > covered.reduce((sum, column) => sum + column.minPx, 0)) {
			const fitted = covered.every(
				(column) => column.preferredPx !== undefined && column.minPx <= column.preferredPx,
			);
			const preferredTotal = fitted
				? covered.reduce((sum, column) => sum + column.preferredPx!, 0)
				: 0;
			// With a consistent authored grid, a column that only exists under merged cells has no
			// unmerged content to weight it. Keep its inferred share instead of assigning its room
			// to the other columns. Preserve the existing rule for no-wrap spans independently.
			const preservePreferred =
				fitted &&
				preferred !== undefined &&
				Math.abs(preferred - preferredTotal) < TWIP_PX / 2 &&
				((placed.cell.noWrap && preferred === range.minPx) ||
					(usedPreferredSpans &&
						preferredTotal >= range.minPx - TWIP_PX / 2 &&
						ownCell.slice(placed.start, placed.start + placed.span).includes(false)));
			spread(
				covered,
				range.minPx,
				(column) => (preservePreferred ? column.preferredPx! : column.minPx + column.maxPx),
				(column, share) => {
					column.minPx = Math.max(column.minPx, share);
					column.maxPx = Math.max(column.maxPx, column.minPx);
				},
			);
		}
		if (maxPx > covered.reduce((sum, column) => sum + column.maxPx, 0))
			spread(
				covered,
				maxPx,
				(column) => column.maxPx,
				(column, share) => {
					column.maxPx = Math.max(column.maxPx, share);
				},
			);
	}
	return columns;
}

/**
 * What cell spacing adds to the columns. AutoFit shares out the width without it, and a column
 * that nothing uses gets none.
 */
function columnSpacing(table: Table, columns: readonly AutofitColumn[]) {
	const spacingPx = table.cellSpacing?.gridPx;
	if (!spacingPx) return undefined;
	const used = columns.map((column) => column.maxPx > 0 || (column.preferredPx ?? 0) > 0);
	const additions = spacingAdditions(used.filter(Boolean).length, spacingPx);
	let next = 0;
	return {
		addedPx: used.map((has) => (has ? additions[next++]! : 0)),
		totalPx: additions.reduce((sum, width) => sum + width, 0),
	};
}

function frameOverhang(table: Table): number {
	const profile = table.autofit?.fitParentCell ? nestedFrameProfile(table) : undefined;
	return profile ? (profile.leftPx + profile.rightPx) / 2 : 0;
}

/** A table's own minimum and maximum widths (a nested table inside a cell). */
function tableRange(table: Table, measurer: TextMeasurer, note: (message: string) => void) {
	if (!table.autofit) {
		const width = table.widthPx ?? 0;
		return { minPx: width, maxPx: width };
	}
	const columns = measureColumns(table, table.autofit.columns, measurer, note);
	const sum = (pick: (column: AutofitColumn) => number) =>
		columns.reduce((acc, column) => acc + pick(column), 0);
	const room = frameOverhang(table) + (columnSpacing(table, columns)?.totalPx ?? 0);
	const preferred = table.autofit.fitParentCell ? (table.autofit.widthPx ?? 0) : 0;
	return {
		minPx:
			Math.max(
				preferred,
				sum((column) => column.minPx),
			) + room,
		maxPx:
			Math.max(
				preferred,
				sum((column) => Math.max(column.minPx, column.preferredPx ?? column.maxPx)),
			) + room,
	};
}

/**
 * Half the first row's outer left and right strokes (the first cell's resolved left border and the
 * last cell's right border, 0 for a side without one), in pixels.
 */
function outerHalfStrokesPx(table: LayoutTable): number {
	const cells = table.rows[0]?.cells;
	return (
		((cells?.[0]?.borders?.left?.widthPx ?? 0) + (cells?.at(-1)?.borders?.right?.widthPx ?? 0)) / 2
	);
}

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

/**
 * A fixed percentage-width table laid out for its own text column (see `fixedTableGrid`). From
 * mode 15 the share is of the column less the outer half strokes; a table without left and right
 * borders keeps the whole column (#1094).
 */
function scaleFixedPercentTable(table: LayoutTable, fraction: number, availablePx: number) {
	const width = table.widthPx ?? 0;
	const target =
		table.fixedLegacyMarginsPx !== undefined
			? fraction * (availablePx + table.fixedLegacyMarginsPx)
			: fraction * Math.max(0, availablePx - outerHalfStrokesPx(table));
	if (!(width > 0) || Math.abs(target - width) < 1e-6) return table;
	if (table.cellSpacing?.gridPx) return scaleSpacedTable(table, target, table.cellSpacing.gridPx);
	const k = target / width;
	return {
		...table,
		widthPx: target,
		rows: table.rows.map((row) => ({
			...row,
			cells: row.cells.map((cell) => ({
				...cell,
				...(cell.xPx !== undefined ? { xPx: cell.xPx * k } : {}),
				...(cell.widthPx !== undefined ? { widthPx: cell.widthPx * k } : {}),
			})),
		})),
	};
}

const cache = new WeakMap<
	LayoutTable,
	{ availablePx: number; measurer: TextMeasurer; result: LayoutTable }
>();

/**
 * The table with its AutoFit column widths for a text column `availablePx` wide (cell `widthPx`
 * and `xPx`, and the table `widthPx`). Fixed-layout tables are returned unchanged. The result is
 * cached per table, so repeated calls for the same column keep one object.
 */
export function resolveTableAutofit(
	table: LayoutTable,
	availablePx: number,
	measurer: TextMeasurer,
	note: (message: string) => void = () => {},
): LayoutTable {
	const autofit = table.autofit;
	const hit = cache.get(table);
	if (hit && hit.availablePx === availablePx && hit.measurer === measurer) return hit.result;
	if (!autofit) {
		if (table.fixedWidthFraction === undefined) return table;
		const result = scaleFixedPercentTable(table, table.fixedWidthFraction, availablePx);
		cache.set(table, { availablePx, measurer, result });
		return result;
	}
	const firstCell = table.rows[0]?.cells[0];
	const lastCell = table.rows[0]?.cells.at(-1);
	const first = firstCell?.padding;
	const last = lastCell?.padding;
	// Under the legacy cell margins, the text of a table with cell spacing keeps its place too: the
	// space around the outer cells and their strokes run past the text column on both sides.
	const gridRoom =
		availablePx -
		frameOverhang(table) +
		(autofit.legacyMargins && table.cellSpacing?.gridPx
			? 4 * table.cellSpacing.gridPx + 2 * outerHalfStrokesPx(table)
			: 0);
	const reference = autofit.legacyMargins
		? gridRoom + (first?.left ?? 0) + (last?.right ?? 0)
		: gridRoom;
	const columns = measureColumns(table, autofit.columns, measurer, note, reference);
	const spacing = columnSpacing(table, columns);
	const spacedPx = spacing?.totalPx ?? 0;
	const fitsPreferredWidths =
		autofit.legacyMargins &&
		autofit.widthPx === undefined &&
		autofit.widthFraction === undefined &&
		columns.every((column) => column.preferredPx !== undefined) &&
		columns.reduce((sum, column) => sum + Math.max(column.minPx, column.preferredPx ?? 0), 0) <=
			reference - spacedPx - Math.max(0, table.indentPx ?? 0) + 1e-6;
	// Word 16, mode 14: a centred table without any preferred width takes both outer cell
	// margins, like a table moved left.
	const leftRoom =
		autofit.leftMarginRoom &&
		autofit.widthPx === undefined &&
		autofit.widthFraction === undefined &&
		columns.every((column) => column.preferredPx === undefined)
			? (first?.left ?? 0)
			: 0;
	// Legacy AutoFit content may run into the right cell margin: the table ends at most there, and
	// a table moved left to align its first cell's text gains that room too.
	const limit = fitsPreferredWidths
		? reference
		: gridRoom +
			(autofit.legacyMargins
				? (last?.right ?? 0) + Math.max(0, -(table.indentPx ?? 0)) + leftRoom
				: 0);
	// The floating frame adds the outer half strokes back to the resulting grid width. From mode 15
	// a table in the text column keeps them inside its percentage width too (Word 16).
	const outsideStroke =
		table.floating || (!autofit.legacyMargins && !autofit.fitParentCell)
			? outerHalfStrokesPx(table)
			: 0;
	// A negative left indent gives an automatic table that much more room in Word 16.
	// The legacy limit above already includes that extra room. Explicit table widths
	// (including percentages of the original text column) keep their original reference.
	const indent = table.indentPx ?? 0;
	const usedIndent =
		autofit.legacyMargins || table.floating || (table.alignment && table.alignment !== 'left')
			? Math.max(0, indent)
			: indent;
	// With cell spacing the table's own borders stay inside the text column too (Word 16).
	const room =
		limit -
		usedIndent -
		(table.cellSpacing && !autofit.legacyMargins && !autofit.fitParentCell
			? outerHalfStrokesPx(table)
			: 0);
	// Long words widen only a table whose own width reaches the text column (`table-word-layout`
	// q01-q16, z591-z594); any other table breaks them inside the text column, which the legacy
	// cell margins widen on both sides (z602); otherwise the outer half strokes stay inside it (q23).
	const outerStrokes = autofit.legacyMargins ? 0 : outerHalfStrokesPx(table);
	const wrapRoom = reference - usedIndent - outerStrokes;
	const wrapWithin =
		autofit.widthPx !== undefined && autofit.widthPx >= room - TWIP_PX ? undefined : wrapRoom;
	const placedRows = placedCells(table);
	const percentSegments =
		autofit.widthPx !== undefined || autofit.widthFraction !== undefined
			? sharedPercentSegments(placedRows, table, columns.length)
			: undefined;
	const widths = distributeColumns(columns, {
		...(percentSegments ? { percentSegments } : {}),
		availablePx: room - spacedPx,
		...(wrapWithin !== undefined ? { wrapWithinPx: wrapWithin - spacedPx } : {}),
		percentRoomPx: reference - usedIndent - spacedPx,
		...(autofit.widthPx !== undefined
			? { targetPx: autofit.widthPx - spacedPx }
			: autofit.widthFraction !== undefined
				? {
						targetPx: autofit.widthFraction * Math.max(0, reference - outsideStroke) - spacedPx,
					}
				: {}),
	}).map((twips, index) => twips * TWIP_PX + (spacing?.addedPx[index] ?? 0));
	// offsets[i] is the left edge of column i; offsets[widths.length] is the table width.
	const offsets: number[] = new Array(widths.length + 1);
	let runningOffset = 0;
	for (let i = 0; i < widths.length; i++) {
		offsets[i] = runningOffset;
		runningOffset += widths[i]!;
	}
	offsets[widths.length] = runningOffset;
	const result: LayoutTable = {
		...table,
		widthPx: Math.max(
			runningOffset,
			table.rows.some((row) => row.fixedGrid) ? (table.widthPx ?? 0) : 0,
		),
		rows: table.rows.map((row, rowIndex) => {
			if (row.fixedGrid) return row;
			const placed = placedRows[rowIndex]!;
			return {
				...row,
				cells: row.cells.map((cell, cellIndex) => {
					const { start, span } = placed[cellIndex]!;
					if (start >= widths.length) return cell;
					const end = Math.min(widths.length, start + span);
					// Short spans are summed directly (exact); a wide one is a difference of offsets.
					let spanWidth = 0;
					if (end - start <= DIRECT_SPAN_SUM)
						for (let k = start; k < end; k++) spanWidth += widths[k]!;
					else spanWidth = offsets[end]! - offsets[start]!;
					return {
						...cell,
						xPx: offsets[start]!,
						widthPx: spanWidth,
					};
				}),
			};
		}),
	};
	cache.set(table, { availablePx, measurer, result });
	return result;
}
