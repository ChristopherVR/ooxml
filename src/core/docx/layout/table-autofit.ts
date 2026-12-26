// AutoFit table columns (ECMA-376 17.4.53 `w:tblLayout`, 17.4.64 `w:tblW`, 17.4.72 `w:tcW`). The
// rules were fitted to the grids Word saves (docx/__fixtures__/table-autofit/*.json):
//   - every column has a minimum and a maximum content width (table-autofit-measure.ts); a column
//     whose cells have a preferred width takes the largest of them (never below its minimum);
//   - a merged cell spreads its minimum over its columns in proportion to their minimum plus
//     maximum, and its maximum in proportion to their maximum, where it needs more room;
//   - the preferred width of a merged cell goes to its columns first (table-autofit-spans.ts), as
//     does that of a gap beside a row's cells (table-autofit-gaps.ts), and columns with a share of
//     the table have rules of their own (table-autofit-percent.ts);
//   - an automatic-width table takes every column at its maximum when they fit, otherwise the
//     columns without a preferred width shrink between their minimum and maximum, and only then
//     the preferred ones; a table with a width grows the columns in proportion to their maximum;
//   - widths are whole twips adding up to the table width.
import type { LayoutTable } from './input';
import type { TextMeasurer } from './measure';
import { DIRECT_SPAN_SUM } from './grid-sums';
import { MAX_CONTENT_PX, TWIP_PX, type ContentRange } from './table-autofit-measure';
import { spacingAdditions } from '../cell-spacing';
import { measureColumns, placedCells } from './table-autofit-columns';
import { distributeColumns, type AutofitColumn } from './table-autofit-distribute';
import { percentColumns, percentNeed } from './table-autofit-percent';
import { mirrorTable } from './mirror-table';
import { nestedFrameProfile } from './nested-frame-profile';
import { sideEdgePx } from './border-reserve';

/**
 * What cell spacing adds to the columns. AutoFit shares out the width without it, and a column
 * that nothing uses gets none.
 */
function columnSpacing(table: LayoutTable, columns: readonly AutofitColumn[]) {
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

function frameOverhang(table: LayoutTable): number {
	const profile = table.autofit?.fitParentCell ? nestedFrameProfile(table) : undefined;
	return profile ? (profile.leftPx + profile.rightPx) / 2 : 0;
}

/** A table's own minimum and maximum widths (a nested table inside a cell). */
function tableRange(table: LayoutTable, measurer: TextMeasurer): ContentRange {
	if (!table.autofit) {
		const width = table.widthPx ?? 0;
		return { minPx: width, maxPx: width };
	}
	const { columns } = measureColumns(table, table.autofit.columns, measurer, (inner) =>
		tableRange(inner, measurer),
	);
	const sum = (pick: (column: AutofitColumn) => number) =>
		columns.reduce((acc, column) => acc + pick(column), 0);
	const room = frameOverhang(table) + (columnSpacing(table, columns)?.totalPx ?? 0);
	const preferred = table.autofit.fitParentCell ? (table.autofit.widthPx ?? 0) : 0;
	const percent = percentColumns(columns, (px) => px);
	const maxPx = percent
		? Math.min(MAX_CONTENT_PX, percentNeed(percent))
		: sum((column) => Math.max(column.minPx, column.preferredPx ?? column.maxPx));
	return {
		minPx:
			Math.max(
				preferred,
				sum((column) => column.minPx),
			) + room,
		maxPx: Math.max(preferred, maxPx) + room,
	};
}

/**
 * Half the first row's outer left and right strokes (the first cell's resolved left border and the
 * last cell's right border, 0 for a side without one), in pixels.
 */
function outerHalfStrokesPx(table: LayoutTable): number {
	const cells = table.rows[0]?.cells;
	return (sideEdgePx(cells?.[0], 'left') + sideEdgePx(cells?.at(-1), 'right')) / 2;
}

/**
 * Under the legacy cell margins, the text of a table with cell spacing keeps its place too: the space
 * around the outer cells and their strokes run past the text column on both sides.
 */
const legacySpacingRoom = (table: LayoutTable): number =>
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

/**
 * A fixed percentage-width table laid out for its own text column (see `fixedTableGrid`). From
 * mode 15 the share is of the column less the outer half strokes; a table without left and right
 * borders keeps the whole column (#1094).
 */
function scaleFixedPercentTable(table: LayoutTable, fraction: number, availablePx: number) {
	const width = table.widthPx ?? 0;
	const target =
		table.fixedLegacyMarginsPx !== undefined
			? fraction * (availablePx + table.fixedLegacyMarginsPx + legacySpacingRoom(table))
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
 * and `xPx`, and the table `widthPx`), turned round when it runs from right to left. Other
 * fixed-layout tables are returned unchanged. The result is
 * cached per table, so repeated calls for the same column keep one object.
 */
export function resolveTableAutofit(
	table: LayoutTable,
	availablePx: number,
	measurer: TextMeasurer,
): LayoutTable {
	const sized = sizeColumns(table, availablePx, measurer);
	if (!sized.rightToLeft || sized.mirrored) return sized;
	let result = mirrors.get(sized);
	if (!result) mirrors.set(sized, (result = mirrorTable(sized)));
	return result;
}

const mirrors = new WeakMap<LayoutTable, LayoutTable>();

function sizeColumns(table: LayoutTable, availablePx: number, measurer: TextMeasurer): LayoutTable {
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
	const gridRoom =
		availablePx - frameOverhang(table) + (autofit.legacyMargins ? legacySpacingRoom(table) : 0);
	const reference = autofit.legacyMargins
		? gridRoom + (first?.left ?? 0) + (last?.right ?? 0)
		: gridRoom;
	const { columns, rows } = measureColumns(table, autofit.columns, measurer, (inner) =>
		tableRange(inner, measurer),
	);
	const spacing = columnSpacing(table, columns);
	const spacedPx = spacing?.totalPx ?? 0;
	const fitsPreferredWidths =
		autofit.legacyMargins &&
		autofit.widthPx === undefined &&
		autofit.widthFraction === undefined &&
		columns.every((column) => column.preferredPx !== undefined) &&
		columns.reduce((sum, column) => sum + Math.max(column.minPx, column.preferredPx ?? 0), 0) <=
			reference - spacedPx - Math.max(0, table.indentPx ?? 0) + 1e-6;
	// Word 16, mode 14: a centred or right-aligned table without any preferred width takes both
	// outer cell margins, like a table moved left.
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
	const widths = distributeColumns(columns, {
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
			const placed = rows[rowIndex]!;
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
