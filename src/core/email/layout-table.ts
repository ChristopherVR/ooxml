// Tables as rows of cells, laid out the way a browser's automatic table layout does in
// outline: fixed cell widths (`width`, percentages), then content widths, spans shared across
// their columns; the table fits its column unless its own width says less. Connected rows share a slice
// (cut between lines only when taller than a page), carrying the table's background and borders.

import { layoutBlocks, type LayoutContext } from './layout-blocks';
import { columnWidths, distribute, grid, span, tableBox, type Table } from './layout-columns';
import {
	backdropOp,
	borderRect,
	frameOps,
	resolveBackdrop,
	type Area,
	type Borders,
	type Frame,
} from './layout-frame';
import { horizontalFrame } from './layout-intrinsic';
import { moveOps, stackSlices, type Op, type Slice } from './layout-ops';
import { boxLines } from './layout-wrap';

export { tableIntrinsic } from './layout-columns';

/** The slices of `table` in the column from `x` of `width`. */
export function layoutTable(
	table: Table,
	x: number,
	width: number,
	background: string,
	context: LayoutContext,
): Slice[] {
	const { boxes, style } = table;
	if (boxes)
		return boxLines(table, boxes, width, context).flatMap((line, index) => [
			...(index && boxes.rowGap ? [{ height: boxes.rowGap, ops: [] }] : []),
			...layoutTable(line, x, width, background, context),
		]);
	if (table.grid && context.grid) {
		const cells = context.grid.gridTable(table, table.grid, width, context);
		return layoutTable(cells, x, width, background, context);
	}
	const layout = grid(table);
	const spacing = table.cellSpacing;
	const frame = horizontalFrame(style, false) + spacing * (layout.columns + 1);
	const available = width - (style.marginLeft ?? 0) - (style.marginRight ?? 0);
	const own = style.width;
	const settled = table.widths?.reduce((sum, value) => sum + value, frame);
	const natural =
		settled === undefined
			? tableBox(table, layout, context)
			: { min: Math.min(settled, available), max: settled };
	let outer = own ? ('pt' in own ? own.pt : (available * own.percent) / 100) : natural.max;
	if (style.maxWidth) outer = Math.min(outer, style.maxWidth);
	outer = Math.min(Math.max(outer, natural.min), available);
	const inner = Math.max(outer - frame, layout.columns);
	let widths = table.widths;
	if (!widths) {
		const { min, max, fixed, grow } = columnWidths(table, layout, context, inner);
		widths = distribute(min, max, fixed, inner, grow);
	}
	const free = available - outer;
	const left =
		x +
		(style.marginLeft ?? 0) +
		(style.align === 'center' ? free / 2 : style.align === 'right' ? free : 0);
	const [padTop = 0, , padBottom = 0, padLeft = 0] = style.padding ?? [];
	const [top, right, bottom, leftBorder] = style.borders ?? [];
	const fill = context.backgrounds ? style.background : undefined;
	const ground = fill ?? background;
	const paint: Frame = {
		left,
		outer,
		fill,
		backdrop: resolveBackdrop(style.backgroundImage, context),
		borders: [top, right, bottom, leftBorder],
	};
	const columnX: number[] = widths.map(() => 0);
	const firstX = left + (leftBorder?.width ?? 0) + padLeft + spacing;
	let at = firstX;
	for (let step = 0; step < widths.length; step++) {
		const column = table.rtl ? widths.length - 1 - step : step;
		columnX[column] = at;
		at += widths[column]! + spacing;
	}
	const slices: Slice[] = [];
	const head = (top?.width ?? 0) + padTop;
	const measured = table.rows.map((row, index) => {
		const rowFill = context.backgrounds ? row.background : undefined;
		const cells = layout.rows[index]!.map(({ cell, column, rowSpan }) => {
			const count = span(cell, column, layout.columns);
			const cellX = columnX[table.rtl ? column + count - 1 : column]!;
			const cellWidth =
				widths.slice(column, column + count).reduce((sum, value) => sum + value, 0) +
				spacing * (count - 1);
			const [cTop = 0, cRight = 0, cBottom = 0, cLeft = 0] = cell.style.padding ?? [];
			const borders = cell.style.borders ?? [];
			const inset = (edge: number) =>
				table.collapse ? (borders[edge]?.width ?? 0) / 2 : (borders[edge]?.width ?? 0);
			const cellFill = context.backgrounds ? cell.style.background : undefined;
			const cellBackdrop = resolveBackdrop(cell.style.backgroundImage, context);
			const contentX = cellX + inset(3) + cLeft;
			const contentWidth = Math.max(cellWidth - inset(1) - inset(3) - cLeft - cRight, 2);
			const content = stackSlices(
				layoutBlocks(cell.blocks, contentX, contentWidth, cellFill ?? rowFill ?? ground, context),
			);
			const height = Math.max(
				content.height + inset(0) + inset(2) + cTop + cBottom,
				cell.height ?? 0,
			);
			return {
				rowSpan,
				cell,
				cellX,
				cellWidth,
				content,
				height,
				cellFill,
				cellBackdrop,
				offset: inset(0) + cTop,
				extra: inset(2) + cBottom,
			};
		});
		const heights = cells.map((cell) => (cell.rowSpan === 1 ? cell.height : 0));
		return { cells, rowFill, height: Math.max(row.height ?? 0, ...heights, 0) };
	});
	// A tall cell contributes only the space that ordinary cells and the gaps
	// between rows do not already provide. Never shrink a row sized by another span.
	for (const [index, row] of measured.entries()) {
		for (const cell of row.cells) {
			if (cell.rowSpan === 1) continue;
			const end = index + cell.rowSpan;
			let room = spacing * (cell.rowSpan - 1);
			for (let r = index; r < end; r++) room += measured[r]!.height;
			if (room >= cell.height) continue;
			const add = (cell.height - room) / cell.rowSpan;
			for (let r = index; r < end; r++) measured[r]!.height += add;
		}
	}
	const starts = [0];
	for (const row of measured) starts.push(starts.at(-1)! + row.height + spacing);
	const foot = spacing + (bottom?.width ?? 0) + padBottom;
	const total = head + starts.at(-1)! + foot;
	if (head > 0) slices.push({ height: head, ops: frameOps(paint, 0, head, total) });
	for (let first = 0; first < measured.length;) {
		let end = first + 1;
		for (let r = first; r < end; r++)
			for (const cell of measured[r]!.cells) end = Math.max(end, r + cell.rowSpan);
		const height = starts[end]! - starts[first]!;
		const ops: Op[] = frameOps(paint, head + starts[first]!, height, total);
		// Paint all row backgrounds before any spanning foreground.
		for (let r = first; r < end; r++) {
			const { rowFill, height: h } = measured[r]!;
			if (rowFill)
				ops.push({
					kind: 'rect',
					x: firstX,
					y: starts[r]! - starts[first]! + spacing,
					w: at - spacing - firstX,
					h,
					color: rowFill,
				});
		}
		for (let r = first; r < end; r++) {
			const y = starts[r]! - starts[first]! + spacing;
			for (const item of measured[r]!.cells) {
				const { cell, cellX, cellWidth, content, cellFill, cellBackdrop, offset, extra } = item;
				const rowHeight = starts[r + item.rowSpan]! - starts[r]! - spacing;
				const area = { x: cellX, y, w: cellWidth, h: rowHeight };
				if (cellFill) ops.push({ kind: 'rect', ...area, color: cellFill });
				const picture = cellBackdrop && backdropOp(cellBackdrop, area, 0, height);
				if (picture) ops.push(picture);
				const room = rowHeight - offset - extra - content.height;
				const shift = cell.valign === 'top' ? 0 : cell.valign === 'bottom' ? room : room / 2;
				ops.push(...moveOps(content.ops, 0, y + offset + Math.max(0, shift)));
				ops.push(...cellBorders(cell.style.borders, area, table.collapse));
			}
		}
		slices.push({ height, ops });
		first = end;
	}
	if (foot > 0) slices.push({ height: foot, ops: frameOps(paint, total - foot, foot, total) });
	return slices;
}

/** A cell's borders over `area`; collapsed borders are centred on the cell's edges. */
function cellBorders(borders: Borders | undefined, area: Area, collapse: boolean): Op[] {
	const [bTop, bRight, bBottom, bLeft] = borders ?? [];
	const half = (border: { width: number } | undefined) =>
		collapse && border ? border.width / 2 : 0;
	const { x, y, w, h } = area;
	const across = { x: x - half(bLeft), w: w + half(bLeft) + half(bRight) };
	const ops: Op[] = [];
	if (bTop) ops.push(borderRect(bTop, { ...across, y: y - half(bTop), h: bTop.width }, false));
	if (bBottom)
		ops.push(
			borderRect(
				bBottom,
				{ ...across, y: y + h - bBottom.width + half(bBottom), h: bBottom.width },
				false,
			),
		);
	if (bLeft) ops.push(borderRect(bLeft, { x: x - half(bLeft), y, w: bLeft.width, h }, true));
	if (bRight)
		ops.push(
			borderRect(bRight, { x: x + w - bRight.width + half(bRight), y, w: bRight.width, h }, true),
		);
	return ops;
}
