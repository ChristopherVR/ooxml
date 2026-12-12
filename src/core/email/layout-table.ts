// Tables as rows of cells, laid out the way a browser's automatic table layout does in
// outline: fixed cell widths (`width`, percentages), then content widths, spans shared across
// their columns; the table fits its column unless its own width says less. Connected rows share a slice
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
	const measured = table.rows.map((row, index) => {
		const rowFill = context.backgrounds ? row.background : undefined;
		const cells = layout.rows[index]!.map(({ cell, column, rowSpan }) => {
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
				rowSpan,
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
	for (let first = 0; first < measured.length;) {
		let end = first + 1;
		for (let r = first; r < end; r++)
			for (const cell of measured[r]!.cells) end = Math.max(end, r + cell.rowSpan);
		const height = starts[end]! - starts[first]!;
		const ops: Op[] = tableFrame(height, false, false);
		// Paint all row backgrounds before any spanning foreground.
		for (let r = first; r < end; r++) {
			const { rowFill, height: h } = measured[r]!;
			if (rowFill)
				ops.push({
					kind: 'rect',
					x: columnX[0]!,
					y: starts[r]! - starts[first]! + spacing,
					w: at - spacing - columnX[0]!,
					h,
					color: rowFill,
				});
		}
		for (let r = first; r < end; r++) {
			const y = starts[r]! - starts[first]! + spacing;
			for (const { cell, cellX, cellWidth, content, cellFill, offset, extra, rowSpan } of measured[
				r
			]!.cells) {
				const rowHeight = starts[r + rowSpan]! - starts[r]! - spacing;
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
		}
		slices.push({ height, ops });
		first = end;
	}
	const foot = spacing + (bottom?.width ?? 0) + padBottom;
	if (foot > 0) slices.push({ height: foot, ops: tableFrame(foot, false, true) });
	return slices;
}
