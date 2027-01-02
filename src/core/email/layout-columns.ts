// Table column widths, the way a browser's automatic table layout chooses them in outline:
// fixed cell widths (`width`, percentages), then content widths, spans shared across their
// columns, and the room left shared out in proportion.

import type { EmailTable, EmailTableCell } from './html-blocks';
import { htmlTableGrid, type HtmlGrid } from '../text/html-table-grid';
import type { LayoutContext } from './layout-blocks';
import { gridIntrinsic } from './layout-grid';
import { horizontalFrame, intrinsic, type Intrinsic } from './layout-intrinsic';

export type Table = EmailTable;

const MAX_COLUMNS = 100;

export type Grid = HtmlGrid<EmailTableCell>;

export function grid(table: Table): Grid {
	const cells = table.rows.map((row) => row.cells);
	const layout = htmlTableGrid(
		cells,
		() => 0,
		(cell) => ({ colSpan: cell.colSpan, rowSpan: cell.rowSpan ?? 1 }),
		MAX_COLUMNS,
	);
	if (layout) return { ...layout, columns: Math.max(1, layout.columns) };
	// Oversized or malformed spans must not displace the rest of a message.
	const rows = cells.map((row) => {
		if (!row.length) return [];
		const cell = { ...row[0]!, blocks: row.flatMap((item) => item.blocks), colSpan: 1, rowSpan: 1 };
		return [{ cell, column: 0, colSpan: 1, rowSpan: 1 }];
	});
	return { columns: 1, rows };
}

export const span = (cell: EmailTableCell, column: number, columns: number) =>
	Math.min(cell.colSpan, columns - column);

/** Per column: the minimum, the preferred and any fixed width (points; percentages of `inner`). */
export function columnWidths(
	table: Table,
	layout: Grid,
	context: LayoutContext,
	inner: number | undefined,
) {
	const { columns } = layout;
	const min = new Array<number>(columns).fill(0);
	const max = new Array<number>(columns).fill(0);
	const fixed = new Array<number | undefined>(columns).fill(undefined);
	const grow = new Array<number>(columns).fill(0);
	const spanned: { cell: EmailTableCell; column: number; widths: Intrinsic }[] = [];
	for (const row of layout.rows)
		for (const { cell, column } of row) {
			const frame = horizontalFrame(cell.style, false);
			const content = intrinsic(cell.blocks, context, (block) => tableIntrinsic(block, context));
			const widths = { min: content.min + frame, max: content.max + frame };
			const own = cell.style.width;
			const fixedWidth = own
				? 'pt' in own
					? own.pt + frame
					: inner !== undefined
						? (inner * own.percent) / 100
						: undefined
				: undefined;
			if (fixedWidth !== undefined) widths.max = Math.max(widths.min, fixedWidth);
			const count = span(cell, column, columns);
			if (count > 1) {
				spanned.push({ cell, column, widths });
				continue;
			}
			grow[column] = Math.max(grow[column]!, cell.grow ?? 0);
			min[column] = Math.max(min[column]!, widths.min);
			max[column] = Math.max(max[column]!, widths.max);
			if (fixedWidth !== undefined) fixed[column] = Math.max(fixed[column] ?? 0, fixedWidth);
		}
	for (const { cell, column, widths } of spanned) {
		const count = span(cell, column, columns);
		const spacing = table.cellSpacing * (count - 1);
		let haveMin = spacing;
		let haveMax = spacing;
		for (let at = column; at < column + count; at++) {
			haveMin += min[at]!;
			haveMax += Math.max(max[at]!, fixed[at] ?? 0);
		}
		for (let at = column; at < column + count; at++) {
			if (widths.min > haveMin) min[at] = min[at]! + (widths.min - haveMin) / count;
			if (widths.max > haveMax) max[at] = max[at]! + (widths.max - haveMax) / count;
		}
	}
	return { min, max: max.map((value, at) => Math.max(value, min[at]!)), fixed, grow };
}

/** The min and max outer widths of a table, without its margins. */
export function tableBox(table: Table, layout: Grid, context: LayoutContext): Intrinsic {
	const { min, max, fixed } = columnWidths(table, layout, context, undefined);
	const frame = horizontalFrame(table.style, false) + table.cellSpacing * (layout.columns + 1);
	const { boxes } = table;
	const gaps = boxes ? boxes.gap * (layout.columns - 1) : 0;
	// A row that wraps can be as narrow as its widest box.
	const sumMin =
		min.reduce(
			(sum, value, at) =>
				boxes?.wrap ? Math.max(sum, value) : sum + Math.max(value, fixed[at] ?? 0),
			boxes?.wrap ? 0 : gaps,
		) + frame;
	const sumMax = max.reduce((sum, value, at) => sum + (fixed[at] ?? value), gaps) + frame;
	const own = table.style.width;
	if (own && 'pt' in own) {
		const width = Math.max(own.pt, sumMin);
		return { min: width, max: width };
	}
	const cap = table.style.maxWidth ?? Infinity;
	return { min: sumMin, max: Math.max(sumMin, Math.min(sumMax, cap)) };
}

/** The min and max widths of a table, for the cell that holds it. */
export function tableIntrinsic(table: Table, context: LayoutContext): Intrinsic {
	if (table.grid) return gridIntrinsic(table, table.grid, context);
	const box = tableBox(table, grid(table), context);
	const margins = (table.style.marginLeft ?? 0) + (table.style.marginRight ?? 0);
	return { min: box.min + margins, max: box.max + margins };
}

/** Share `inner` points among the columns; what is left goes to growing columns when any grow. */
export function distribute(
	min: number[],
	max: number[],
	fixed: (number | undefined)[],
	inner: number,
	grow: readonly number[] = [],
): number[] {
	const widths = min.map((value, at) => Math.max(value, fixed[at] ?? 0));
	let free = inner - widths.reduce((sum, value) => sum + value, 0);
	if (free < 0) {
		const total = inner - free;
		return widths.map((value) => (total > 0 ? (value * inner) / total : inner / widths.length));
	}
	const auto = widths.map((_, at) => fixed[at] === undefined);
	const want = widths.map((value, at) => (auto[at] ? Math.max(0, max[at]! - value) : 0));
	const wanted = want.reduce((sum, value) => sum + value, 0);
	if (wanted > 0) {
		const share = Math.min(1, free / wanted);
		want.forEach((value, at) => (widths[at] = widths[at]! + value * share));
		free -= Math.min(free, wanted);
	}
	const growth = grow.reduce((sum, value) => sum + value, 0);
	if (free > 0.01 && growth > 0) {
		widths.forEach((value, at) => (widths[at] = value + (free * (grow[at] ?? 0)) / growth));
		return widths;
	}
	if (free > 0.01) {
		const growable = auto.some(Boolean) ? auto : widths.map(() => true);
		const base = widths.reduce((sum, value, at) => sum + (growable[at] ? value : 0), 0);
		const count = growable.filter(Boolean).length;
		widths.forEach((value, at) => {
			if (growable[at]) widths[at] = value + (base > 0 ? (free * value) / base : free / count);
		});
	}
	return widths;
}
