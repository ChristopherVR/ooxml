// Tables as rows of cells, laid out the way a browser's automatic table layout does in
// outline: fixed cell widths (`width`, percentages), then content widths, spans shared across
// their columns; the table fits its column unless its own width says less. Each row is one slice
// (cut between lines only when taller than a page), carrying the table's background and borders.

import { layoutBlocks, type LayoutContext } from './layout-blocks';
import { columnWidths, distribute, grid, span, tableBox, type Table } from './layout-columns';
import { horizontalFrame } from './layout-intrinsic';
import { moveOps, stackSlices, type Op, type Slice } from './layout-ops';

export { tableIntrinsic } from './layout-columns';

/** The slices of `table` in the column from `x` of `width`. */
export function layoutTable(
	table: Table,
	x: number,
	width: number,
	background: string,
	context: LayoutContext,
): Slice[] {
	const layout = grid(table);
	const style = table.style;
	const spacing = table.cellSpacing;
	const frame = horizontalFrame(style, false) + spacing * (layout.columns + 1);
	const available = width - (style.marginLeft ?? 0) - (style.marginRight ?? 0);
	const own = style.width;
	const natural = tableBox(table, layout, context);
	let outer = own ? ('pt' in own ? own.pt : (available * own.percent) / 100) : natural.max;
	if (style.maxWidth) outer = Math.min(outer, style.maxWidth);
	outer = Math.min(Math.max(outer, natural.min), available);
	const inner = Math.max(outer - frame, layout.columns);
	const { min, max, fixed } = columnWidths(table, layout, context, inner);
	const widths = distribute(min, max, fixed, inner);
	const free = available - outer;
	const left =
		x +
		(style.marginLeft ?? 0) +
		(style.align === 'center' ? free / 2 : style.align === 'right' ? free : 0);
	const [padTop = 0, , padBottom = 0, padLeft = 0] = style.padding ?? [];
	const [top, right, bottom, leftBorder] = style.borders ?? [];
	const fill = context.backgrounds ? style.background : undefined;
	const ground = fill ?? background;
	const tableFrame = (height: number, edgeTop: boolean, edgeBottom: boolean): Op[] => {
		const ops: Op[] = [];
		if (fill) ops.push({ kind: 'rect', x: left, y: 0, w: outer, h: height, color: fill });
		if (leftBorder)
			ops.push({
				kind: 'rect',
				x: left,
				y: 0,
				w: leftBorder.width,
				h: height,
				color: leftBorder.color,
			});
		if (right)
			ops.push({
				kind: 'rect',
				x: left + outer - right.width,
				y: 0,
				w: right.width,
				h: height,
				color: right.color,
			});
		if (edgeTop && top)
			ops.push({ kind: 'rect', x: left, y: 0, w: outer, h: top.width, color: top.color });
		if (edgeBottom && bottom)
			ops.push({
				kind: 'rect',
				x: left,
				y: height - bottom.width,
				w: outer,
				h: bottom.width,
				color: bottom.color,
			});
		return ops;
	};
	const columnX: number[] = [];
	let at = left + (leftBorder?.width ?? 0) + padLeft + spacing;
	for (const value of widths) {
		columnX.push(at);
		at += value + spacing;
	}
	const slices: Slice[] = [];
	const head = (top?.width ?? 0) + padTop;
	if (head > 0) slices.push({ height: head, ops: tableFrame(head, true, false) });
	table.rows.forEach((row, index) => {
		const rowFill = context.backgrounds ? row.background : undefined;
		const cells = layout.rows[index]!.map(({ cell, column }) => {
			const count = span(cell, column, layout.columns);
			const cellX = columnX[column]!;
			const cellWidth =
				widths.slice(column, column + count).reduce((sum, value) => sum + value, 0) +
				spacing * (count - 1);
			const [cTop = 0, cRight = 0, cBottom = 0, cLeft = 0] = cell.style.padding ?? [];
			const borders = cell.style.borders ?? [];
			const inset = (edge: number) =>
				table.collapse ? (borders[edge]?.width ?? 0) / 2 : (borders[edge]?.width ?? 0);
			const cellFill = context.backgrounds ? cell.style.background : undefined;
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
				cell,
				cellX,
				cellWidth,
				content,
				height,
				cellFill,
				offset: inset(0) + cTop,
				extra: inset(2) + cBottom,
			};
		});
		const rowHeight = Math.max(row.height ?? 0, ...cells.map((cell) => cell.height), 0);
		const ops: Op[] = [...tableFrame(rowHeight + spacing, false, false)];
		const y = spacing;
		if (rowFill && cells.length) {
			const first = cells[0]!;
			const last = cells.at(-1)!;
			ops.push({
				kind: 'rect',
				x: first.cellX,
				y,
				w: last.cellX + last.cellWidth - first.cellX,
				h: rowHeight,
				color: rowFill,
			});
		}
		for (const { cell, cellX, cellWidth, content, cellFill, offset, extra } of cells) {
			if (cellFill)
				ops.push({ kind: 'rect', x: cellX, y, w: cellWidth, h: rowHeight, color: cellFill });
			const room = rowHeight - offset - extra - content.height;
			const shift = cell.valign === 'top' ? 0 : cell.valign === 'bottom' ? room : room / 2;
			ops.push(...moveOps(content.ops, 0, y + offset + Math.max(0, shift)));
			const [bTop, bRight, bBottom, bLeft] = cell.style.borders ?? [];
			const half = (border: { width: number } | undefined) =>
				table.collapse && border ? border.width / 2 : 0;
			if (bTop)
				ops.push({
					kind: 'rect',
					x: cellX - half(bLeft),
					y: y - half(bTop),
					w: cellWidth + half(bLeft) + half(bRight),
					h: bTop.width,
					color: bTop.color,
				});
			if (bBottom)
				ops.push({
					kind: 'rect',
					x: cellX - half(bLeft),
					y: y + rowHeight - bBottom.width + half(bBottom),
					w: cellWidth + half(bLeft) + half(bRight),
					h: bBottom.width,
					color: bBottom.color,
				});
			if (bLeft)
				ops.push({
					kind: 'rect',
					x: cellX - half(bLeft),
					y,
					w: bLeft.width,
					h: rowHeight,
					color: bLeft.color,
				});
			if (bRight)
				ops.push({
					kind: 'rect',
					x: cellX + cellWidth - bRight.width + half(bRight),
					y,
					w: bRight.width,
					h: rowHeight,
					color: bRight.color,
				});
		}
		slices.push({ height: rowHeight + spacing, ops });
	});
	const foot = spacing + (bottom?.width ?? 0) + padBottom;
	if (foot > 0) slices.push({ height: foot, ops: tableFrame(foot, false, true) });
	return slices;
}
