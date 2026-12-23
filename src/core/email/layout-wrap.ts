// Boxes side by side (flex items, boxes set as `inline-block`) as one-row tables, one for each
// line: the gap between the boxes, and the room `justify-content` spreads, are empty cells. Where a
// row wraps is known once the width of its column is.

import type { EmailBoxRow, EmailTable, EmailTableCell } from './html-blocks';
import type { LayoutContext } from './layout-blocks';
import { tableIntrinsic } from './layout-columns';
import { horizontalFrame, intrinsic } from './layout-intrinsic';

/** With an empty cell between them and one at each end, the most a table's 100 columns hold. */
const MAX_ITEMS = 49;

/** One line: the items, with the cells between and around them. */
function line(
	{ boxes: _boxes, ...table }: EmailTable,
	items: readonly EmailTableCell[],
	{ gap, spread }: EmailBoxRow,
): EmailTable {
	const grows = items.some((item) => item.grow);
	const cells: EmailTableCell[] = [];
	const room = (width: number, grow: number) =>
		cells.push({
			blocks: [],
			colSpan: 1,
			style: width > 0 ? { width: { pt: width } } : {},
			valign: 'top',
			// The free room goes between the items (and around them), not into them.
			...(spread && !grows && { grow }),
		});
	const edge = grows || !spread || spread === 'between' ? 0 : spread === 'around' ? 1 : 2;
	if (edge) room(0, edge);
	items.forEach((item, index) => {
		if (index && (gap > 0 || spread)) room(gap, 2);
		cells.push(item);
	});
	if (edge) room(0, edge);
	const style = { ...table.style, ...((grows || spread) && { width: { percent: 100 } }) };
	return { ...table, rows: [{ cells }], style };
}

interface Item {
	cell: EmailTableCell;
	/** The outer width, the most it may grow to, and the padding and borders in it. */
	size: number;
	most: number;
	frame: number;
}

/** What a box asks of a column `width` wide before the room of its line is shared. */
function measure(cell: EmailTableCell, width: number, context: LayoutContext): Item {
	const frame = horizontalFrame(cell.style, false);
	const { min, max } = intrinsic(cell.blocks, context, (block) => tableIntrinsic(block, context));
	const own = cell.style.width;
	const wanted = own
		? 'pt' in own
			? own.pt + frame
			: (width * own.percent) / 100
		: Math.max(min, max) + frame;
	const least = Math.min(min + frame, width);
	const most = Math.min(Math.max((cell.style.maxWidth ?? Infinity) + frame, least), width);
	return { cell, size: Math.min(Math.max(wanted, least), most), most, frame };
}

/** Share `free` points among the boxes that grow, none past its greatest width. */
function growItems(items: readonly Item[], free: number): void {
	let growing = items.filter((item) => item.cell.grow);
	while (free > 0.01 && growing.length) {
		const share = free / growing.reduce((sum, item) => sum + item.cell.grow!, 0);
		const full = growing.filter((item) => item.size + share * item.cell.grow! > item.most);
		if (!full.length) {
			for (const item of growing) item.size += share * item.cell.grow!;
			return;
		}
		for (const item of full) {
			free -= item.most - item.size;
			item.size = item.most;
		}
		growing = growing.filter((item) => !full.includes(item));
	}
}

/** The lines of a row of boxes in a column `width` wide, from the top down. */
export function boxLines(
	table: EmailTable,
	boxes: EmailBoxRow,
	width: number,
	context: LayoutContext,
): EmailTable[] {
	const all = table.rows[0]!.cells;
	if (!boxes.wrap) return [line(table, all, boxes)];
	const lines: { items: Item[]; used: number }[] = [];
	for (const cell of all) {
		const item = measure(cell, width, context);
		const last = lines.at(-1);
		const used = last ? last.used + boxes.gap + item.size : 0;
		if (last && used <= width + 0.01 && last.items.length < MAX_ITEMS) {
			last.items.push(item);
			last.used = used;
		} else lines.push({ items: [item], used: item.size });
	}
	if (boxes.wrap === 'up') lines.reverse();
	return lines.map(({ items, used }) => {
		growItems(items, width - used);
		const cells = items.map(({ cell: { grow: _grow, ...cell }, size, frame }) => ({
			...cell,
			style: { ...cell.style, width: { pt: Math.max(size - frame, 0) } },
		}));
		return line(table, cells, boxes);
	});
}
