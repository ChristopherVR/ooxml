// A grid as an ordinary table once the width it is laid out in is known: how many tracks a
// repetition makes, where each item goes (`grid-place`) and how wide the columns are. The gaps are
// empty columns and rows, so rows, spans and pages are the table layout's.

import {
	AUTO_TRACK,
	MAX_GRID_COLUMNS,
	type EmailGrid,
	type EmailTrack,
	type EmailTrackList,
	type EmailTrackSize,
} from './css-grid';
import { placeItems, type PlacedItem } from './grid-place';
import type { EmailBlock, EmailTable, EmailTableCell, EmailTableRow } from './html-blocks';
import { itemBlocks } from './html-flow-style';
import type { LayoutContext } from './layout-blocks';
import { horizontalFrame, intrinsic, type Intrinsic } from './layout-intrinsic';

const sum = (values: readonly number[]) => values.reduce((total, value) => total + value, 0);

/** A track size in points, when it does not depend on the content or the room left. */
function definite(size: EmailTrackSize | undefined, room: number | undefined): number | undefined {
	if (typeof size !== 'object' || 'fr' in size) return undefined;
	if ('pt' in size) return size.pt;
	return room === undefined ? undefined : (room * size.percent) / 100;
}

/** The tracks of a list in `room`, its repetition written out as often as it fits. */
function expand(
	{ tracks, repeat }: EmailTrackList,
	room: number | undefined,
	gap: number,
): EmailTrack[] {
	if (!repeat) return tracks;
	const size = ({ min, max }: EmailTrack) =>
		Math.max(definite(max, room) ?? 0, definite(min, room) ?? 0);
	const width = (list: readonly EmailTrack[]) => sum(list.map((track) => size(track) + gap));
	const one = width(repeat.tracks);
	const left = (room ?? 0) + gap - width(tracks);
	const fits = repeat.tracks.every((track) => size(track) > 0) ? Math.floor(left / one + 1e-6) : 1;
	const most = Math.floor((MAX_GRID_COLUMNS - tracks.length) / repeat.tracks.length);
	const count = Math.min(Math.max(fits, 1), most);
	return [
		...tracks.slice(0, repeat.at),
		...Array.from({ length: count }, () => repeat.tracks).flat(),
		...tracks.slice(repeat.at),
	];
}

/**
 * The least width of `blocks` beside other columns: a picture without a width of its own is
 * drawn as wide as its column, so it makes none wider.
 */
function leastWidth(blocks: readonly EmailBlock[], context: LayoutContext): number {
	let least = 0;
	for (const block of blocks) {
		let own: number;
		if (block.kind === 'box' && !block.style.width)
			own = Math.min(
				leastWidth(block.blocks, context) + horizontalFrame(block.style),
				context.intrinsic(block).min,
			);
		else if (
			block.kind === 'paragraph' &&
			block.inlines.some((inline) => inline.kind === 'image' && !inline.width)
		) {
			const inlines = block.inlines.filter((inline) => inline.kind !== 'image' || inline.width);
			own = context.intrinsic({ ...block, inlines }).min;
		} else own = context.intrinsic(block).min;
		least = Math.max(least, own);
	}
	return least;
}

interface Sizes {
	/** The least width of each track, and the width its content or its own size lets it reach. */
	base: number[];
	limit: number[];
	/** The widest content of each track. */
	content: number[];
}

/** What the tracks need for the items in them, those in one track first. */
function trackSizes(
	tracks: readonly EmailTrack[],
	items: readonly PlacedItem[],
	gap: number,
	room: number | undefined,
	context: LayoutContext,
): Sizes {
	const base = tracks.map(({ min }) => definite(min, room) ?? 0);
	const content = tracks.map(() => 0);
	const byContent = tracks.map(({ min }) => definite(min, room) === undefined);
	const grows = tracks.map(({ max }) => typeof max === 'object' && 'fr' in max);
	for (const { cell, over, column, colSpan } of [...items].sort((a, b) => a.colSpan - b.colSpan)) {
		let min = 0;
		let max = 0;
		for (const { blocks, style } of [cell, ...over]) {
			const frame = horizontalFrame(style, false);
			min = Math.max(min, leastWidth(blocks, context) + frame);
			max = Math.max(
				max,
				intrinsic(blocks, context, (table) => context.intrinsic(table)).max + frame,
			);
		}
		max = Math.max(min, max);
		const span = Array.from({ length: colSpan }, (_, index) => column + index);
		const gaps = gap * (colSpan - 1);
		const own = span.filter((at) => byContent[at]);
		const growing = own.filter((at) => grows[at]);
		const share = (sizes: number[], wanted: number, into: readonly number[]) => {
			const more = wanted - gaps - sum(span.map((at) => sizes[at]!));
			if (more > 0) for (const at of into) sizes[at] = sizes[at]! + more / into.length;
		};
		const first = tracks[column]!;
		const cap = colSpan === 1 && first.min === 'auto' ? definite(first.max, room) : undefined;
		const wanted = colSpan === 1 && first.min === 'max' ? max : min;
		share(base, Math.min(wanted, cap ?? Infinity), growing.length ? growing : own);
		const narrow = colSpan === 1 && first.max === 'min';
		share(content, narrow ? min : max, growing.length ? growing : own.length ? own : span);
	}
	const limit = tracks.map(({ max, limit: most }, at) => {
		const own = definite(max, room) ?? content[at]!;
		return Math.max(base[at]!, Math.min(own, definite(most, room) ?? Infinity));
	});
	return { base, limit, content };
}

/** The width of 1fr when `room` is shared: a track that needs more than its share takes it. */
function shareOf(tracks: readonly EmailTrack[], widths: readonly number[], room: number): number {
	const share = tracks.map(({ max }) => (typeof max === 'object' && 'fr' in max ? max.fr : 0));
	for (;;) {
		const fixed = sum(widths.filter((_, at) => !share[at]));
		const unit = Math.max(room - fixed, 0) / Math.max(sum(share), 1);
		const over = share.findIndex((own, at) => own > 0 && widths[at]! > unit * own + 1e-6);
		if (over < 0) return unit;
		share[over] = 0;
	}
}

/** The widths of the columns in `room`, with what is then between them. */
function columnSizes(
	tracks: readonly EmailTrack[],
	{ base, limit }: Sizes,
	{ columnGap, justify }: EmailGrid,
	room: number,
): { widths: number[]; gap: number } {
	const count = tracks.length;
	const gaps = columnGap * (count - 1);
	const needed = sum(base) + gaps;
	if (needed > room) {
		// Wider than the page lets it be: everything in proportion, as a table is.
		const scale = room / needed;
		return { widths: base.map((width) => width * scale), gap: columnGap * scale };
	}
	const widths = [...base];
	let free = room - needed;
	const grown = (at: number) => limit[at]! - widths[at]! > 1e-6;
	const fr = tracks.map(({ max }) => (typeof max === 'object' && 'fr' in max ? max.fr : undefined));
	let growing = tracks.flatMap((_, at) => (fr[at] === undefined && grown(at) ? [at] : []));
	while (growing.length && free > 1e-6) {
		const step = Math.min(free / growing.length, ...growing.map((at) => limit[at]! - widths[at]!));
		for (const at of growing) widths[at] = widths[at]! + step;
		free -= step * growing.length;
		growing = growing.filter(grown);
	}
	if (fr.some((share) => share !== undefined)) {
		const unit = shareOf(tracks, widths, room - gaps);
		return {
			widths: widths.map((width, at) => Math.max(width, unit * (fr[at] ?? 0))),
			gap: columnGap,
		};
	}
	const auto = tracks.flatMap((track, at) => (track.max === 'auto' && !track.limit ? [at] : []));
	if (!justify && auto.length)
		for (const at of auto) widths[at] = widths[at]! + Math.max(free, 0) / auto.length;
	const parts = justify === 'between' ? count - 1 : justify === 'around' ? count : count + 1;
	const spread = parts > 0 && /^(?:between|around|evenly)$/.test(justify ?? '');
	return { widths, gap: columnGap + (spread ? Math.max(free, 0) / parts : 0) };
}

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
