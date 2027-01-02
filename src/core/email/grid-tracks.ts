// How wide the tracks of a grid are: what they say themselves, what their content needs and the room
// left, as the track sizing of CSS Grid shares it.

import {
	MAX_GRID_COLUMNS,
	type EmailGrid,
	type EmailTrack,
	type EmailTrackList,
	type EmailTrackSize,
} from './css-grid';
import type { PlacedItem } from './grid-place';
import type { EmailBlock } from './html-blocks';
import type { LayoutContext } from './layout-blocks';
import { horizontalFrame, intrinsic } from './layout-intrinsic';

export const sum = (values: readonly number[]) => values.reduce((total, value) => total + value, 0);

/** A track size in points, when it does not depend on the content or the room left. */
export function definite(
	size: EmailTrackSize | undefined,
	room: number | undefined,
): number | undefined {
	if (typeof size !== 'object' || 'fr' in size) return undefined;
	if ('pt' in size) return size.pt;
	return room === undefined ? undefined : (room * size.percent) / 100;
}

/** The tracks of a list in `room`, its repetition written out as often as it fits. */
export function expand(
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

export interface Sizes {
	/** The least width of each track, and the width its content or its own size lets it reach. */
	base: number[];
	limit: number[];
	/** The widest content of each track. */
	content: number[];
}

/** What the tracks need for the items in them, those in one track first. */
export function trackSizes(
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
export function columnSizes(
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
