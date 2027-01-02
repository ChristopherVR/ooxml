// A grid as an ordinary table once the width it is laid out in is known: how many tracks a
// repetition makes, where each item goes (`grid-place`) and how wide the columns are
// (`grid-tracks`). The gaps are empty columns and rows, so rows, spans and pages are the table
// layout's.

import { AUTO_TRACK, type EmailGrid } from './css-grid';
import { placeItems, type PlacedItem } from './grid-place';
import type { EmailTable, EmailTableCell, EmailTableRow } from './html-blocks';
import { columnSizes, definite, expand, sum, trackSizes } from './grid-tracks';
import { itemBlocks } from './html-flow-style';
import type { LayoutContext } from './layout-blocks';
import type { Intrinsic } from './layout-intrinsic';

/** The items in their places and the columns they make of `room`. */
function arrange(table: EmailTable, grid: EmailGrid, room: number | undefined) {
	const { columns, rows, columnGap, autoColumns } = grid;
	const named = expand(columns, room, columnGap);
	const items = placeItems(table.rows[0]!.cells, named.length, rows.tracks.length, grid.down);
	const used = items.reduce((most, { column, colSpan }) => Math.max(most, column + colSpan), 1);
	// `auto-fit` drops the repetitions nothing is in.
	const { repeat } = columns;
	const keep = repeat?.fit && repeat.at === columns.tracks.length ? repeat.at : named.length;
	const tracks = named.slice(0, Math.max(keep, used));
	for (let at = tracks.length; at < used; at++)
		tracks.push(autoColumns[(at - named.length) % autoColumns.length] ?? AUTO_TRACK);
	return { items, tracks };
}

/** The min and max widths of a grid, for the cell that holds it. */
export function gridIntrinsic(
	table: EmailTable,
	grid: EmailGrid,
	context: LayoutContext,
): Intrinsic {
	const { items, tracks } = arrange(table, grid, undefined);
	const { base, limit, content } = trackSizes(tracks, items, grid.columnGap, undefined, context);
	const gaps = grid.columnGap * (tracks.length - 1);
	// As wide as its content, each track a share keeps its share of the widest.
	let unit = 0;
	tracks.forEach(({ max }, at) => {
		if (typeof max === 'object' && 'fr' in max)
			unit = Math.max(unit, Math.max(base[at]!, content[at]!) / Math.max(max.fr, 1));
	});
	const widths = tracks.map(({ max }, at) =>
		typeof max === 'object' && 'fr' in max ? Math.max(unit * max.fr, base[at]!) : limit[at]!,
	);
	const min = sum(base) + gaps;
	return { min, max: Math.max(min, Math.min(sum(widths) + gaps, 20_000)) };
}

const empty = (colSpan: number): EmailTableCell => ({
	blocks: [],
	colSpan,
	style: {},
	valign: 'top',
});

/** The rows of the table: the items with empty cells where nothing is, and a row for each gap. */
function tableRows(
	items: readonly PlacedItem[],
	{ rows, autoRows, rowGap }: EmailGrid,
	columns: number,
	across: number,
): EmailTableRow[] {
	const down = rowGap > 0 ? 2 : 1;
	const byRow: PlacedItem[][] = rows.tracks.map(() => []);
	for (const item of items) {
		while (byRow.length < item.row + item.rowSpan) byRow.push([]);
		byRow[item.row]!.push(item);
	}
	/** The row in which each column is free again. */
	const until = new Array<number>(columns * across).fill(0);
	const out: EmailTableRow[] = [];
	byRow.forEach((own, index) => {
		if (index && rowGap > 0) out.push({ cells: [], height: rowGap });
		const row = out.length;
		const cells: EmailTableCell[] = [];
		let at = 0;
		/** Hold the free columns before `end`, so the next cell starts there. */
		const fill = (end: number) => {
			let free = 0;
			for (; at < end; at++) {
				if (until[at]! <= row) free++;
				else if (free) {
					cells.push(empty(free));
					free = 0;
				}
			}
			if (free) cells.push(empty(free));
		};
		for (const { cell, over, column, colSpan, rowSpan } of own.sort(
			(a, b) => a.column - b.column,
		)) {
			fill(column * across);
			const { place: _place, ...rest } = cell;
			const wide = colSpan * across - (across - 1);
			const tall = rowSpan * down - (down - 1);
			cells.push({
				...rest,
				...(over.length && { blocks: [...cell.blocks, ...over.flatMap(itemBlocks)] }),
				colSpan: wide,
				...(tall > 1 && { rowSpan: tall }),
			});
			until.fill(row + tall, at, at + wide);
			at += wide;
		}
		const track =
			rows.tracks[index] ?? autoRows[(index - rows.tracks.length) % autoRows.length] ?? AUTO_TRACK;
		const height = definite(track.min, undefined);
		out.push({ cells, ...(height && { height }) });
	});
	return out;
}

/** The table that draws `table`, whose one row holds the items of `grid`, in `width` points. */
export function gridTable(
	{ grid: _grid, ...table }: EmailTable,
	grid: EmailGrid,
	width: number,
	context: LayoutContext,
): EmailTable {
	const room = grid.shrink ? Math.min(width, gridIntrinsic(table, grid, context).max) : width;
	const { items, tracks } = arrange(table, grid, room);
	const sizes = trackSizes(tracks, items, grid.columnGap, room, context);
	const { widths, gap } = columnSizes(tracks, sizes, grid, room);
	const across = gap > 0 ? 2 : 1;
	const centred = /^(?:center|around|evenly)$/.test(grid.justify ?? '');
	const right = (grid.justify === 'end') !== (table.rtl === true);
	const align = centred ? 'center' : right ? 'right' : undefined;
	return {
		...table,
		rows: tableRows(items, grid, tracks.length, across),
		style: { ...table.style, ...(align && { align }) },
		widths: widths.flatMap((own, at) => (at && gap > 0 ? [gap, own] : [own])),
	};
}
