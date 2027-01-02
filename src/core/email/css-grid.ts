// CSS grid values of a mail body: track lists (`grid-template-columns`), the lines an item is put
// between (`grid-column`, `grid-area`) and named areas. Counts, line numbers and spans are bounded
// as they are read, so nothing later depends on how large a number the message wrote.

import { splitOutsideQuotes } from '../text/css-rules';
import { cssLength, cssWidth, type CssWidth } from './css-values';

/** The least or the most a track takes: a width, a share of the room left, or what its content needs. */
export type EmailTrackSize = CssWidth | { fr: number } | 'auto' | 'min' | 'max';

export interface EmailTrack {
	min: EmailTrackSize;
	max: EmailTrackSize;
	/** `fit-content()`: its content makes the track no wider than this. */
	limit?: CssWidth;
}

export const AUTO_TRACK: EmailTrack = { min: 'auto', max: 'auto' };

export interface EmailTrackList {
	tracks: EmailTrack[];
	/** `repeat(auto-fill, ...)` or `repeat(auto-fit, ...)`, put before `tracks[at]` as often as it fits. */
	repeat?: { at: number; tracks: EmailTrack[]; fit: boolean };
}

/** The lines an item is put between, from 1, or from -1 at the end of the tracks the grid names. */
export interface EmailGridLines {
	start?: number;
	end?: number;
	span?: number;
}

export interface EmailGridPlace {
	column: EmailGridLines;
	row: EmailGridLines;
}

/** How a grid container sets its items; the layout, which knows its width, makes the cells. */
export interface EmailGrid {
	columns: EmailTrackList;
	rows: EmailTrackList;
	/** The tracks past those, over and over; `auto` when empty. */
	autoColumns: EmailTrack[];
	autoRows: EmailTrack[];
	columnGap: number;
	rowGap: number;
	/** `grid-auto-flow: column`: items fill one column after another. */
	down?: boolean;
	/** Where the room left goes when no track takes it. */
	justify?: 'center' | 'end' | 'between' | 'around' | 'evenly' | 'start';
	/** `inline-grid`: no wider than its content. */
	shrink?: boolean;
	/** The least width its tracks ask for in lengths, in points, with the gaps between them. */
	fixed?: number;
}

/** A table holds 100 columns: this many tracks and the gaps between them. */
export const MAX_GRID_COLUMNS = 50;
/** Rows a grid may name, by its tracks or by the line numbers and spans of its items. */
export const MAX_GRID_ROWS = 1000;
/** No list a mail body needs is longer. */
const MAX_VALUE = 4096;

/** Units that depend on the window or the font's shapes: the track is sized by its content. */
const OTHER_UNIT = /^\d{1,6}(?:\.\d{0,12})?(?:[sld]?v(?:w|h|min|max|i|b)|ch|ex|cap|ic|lh|rlh|q)$/;

function trackSize(text: string, size: number): EmailTrackSize | undefined {
	if (text === 'auto') return 'auto';
	if (text === 'min-content') return 'min';
	if (text === 'max-content') return 'max';
	const fr = /^(\d{1,6}(?:\.\d{0,12})?|\.\d{1,12})fr$/.exec(text);
	if (fr) return { fr: Math.min(Number(fr[1]), 1000) };
	const width = cssWidth(text, size);
	if (width) return width;
	if (cssLength(text, size) === 0 || /^0{1,6}%$/.test(text)) return { pt: 0 };
	const least = /^min\((.*)\)$/.exec(text);
	if (least) {
		// `min(100%, 250px)`: no track is wider than the grid, so the length says it all.
		const lengths = splitOutsideQuotes(least[1]!, ',', true).flatMap(
			(part) => cssLength(part, size) ?? [],
		);
		return lengths.length ? { pt: Math.max(Math.min(...lengths), 0) } : 'auto';
	}
	return /^(?:calc|max|clamp)\(.*\)$/.test(text) || OTHER_UNIT.test(text) ? 'auto' : undefined;
}

function track(text: string, size: number): EmailTrack | undefined {
	const call = /^(minmax|fit-content)\((.*)\)$/.exec(text);
	if (!call) {
		const own = trackSize(text, size);
		return own && { min: typeof own === 'object' && 'fr' in own ? 'auto' : own, max: own };
	}
	const parts = splitOutsideQuotes(call[2]!, ',', true).map((part) => part.trim());
	if (call[1] === 'fit-content') {
		const limit = cssWidth(parts[0], size);
		return parts.length === 1 ? { min: 'auto', max: 'auto', ...(limit && { limit }) } : undefined;
	}
	const [min, max] = parts.map((part) => trackSize(part, size));
	if (parts.length !== 2 || !min || !max || (typeof min === 'object' && 'fr' in min))
		return undefined;
	return { min, max };
}

/** At most `most` tracks of a list without `repeat()`; `undefined` when one is not valid. */
function plainTracks(text: string, size: number, most: number): EmailTrack[] | undefined {
	const tracks: EmailTrack[] = [];
	for (const token of splitOutsideQuotes(text, ' ', true)) {
		if (!token) continue;
		const own = track(token, size);
		if (!own) return undefined;
		if (tracks.length < most) tracks.push(own);
	}
	return tracks;
}

/** A track list of at most `most` tracks, or `undefined` when a browser would ignore it. */
export function gridTracks(value: string, size: number, most: number): EmailTrackList | undefined {
	if (value.length > MAX_VALUE) return undefined;
	// The names of lines are not read.
	const text = value
		.replace(/\[[^\][]*\]/g, ' ')
		.trim()
		.toLowerCase();
	const list: EmailTrackList = { tracks: [] };
	if (text === 'none') return list;
	const add = (tracks: readonly EmailTrack[]) =>
		list.tracks.push(...tracks.slice(0, most - list.tracks.length));
	for (const token of splitOutsideQuotes(text, ' ', true)) {
		if (!token) continue;
		const repeat = /^repeat\(([^,]*),(.*)\)$/.exec(token);
		const tracks = plainTracks(repeat ? repeat[2]! : token, size, most);
		if (!tracks?.length) return undefined;
		const count = repeat?.[1]!.trim() ?? '1';
		if (count === 'auto-fill' || count === 'auto-fit') {
			if (list.repeat) return undefined;
			list.repeat = { at: list.tracks.length, tracks, fit: count === 'auto-fit' };
		} else if (/^\d+$/.test(count) && Number(count) > 0)
			for (let left = Number(count); left > 0 && list.tracks.length < most; left--) add(tracks);
		else return undefined;
	}
	return list;
}

const line = (value: number) => Math.min(Math.max(value, -MAX_GRID_ROWS), MAX_GRID_ROWS);

/** One side of `grid-column` or `grid-row`; names of lines are read as `auto`. */
function gridLine(text: string, side: 'start' | 'end'): EmailGridLines {
	const span = /^(?:span (\d+)|(\d+) span)$/.exec(text);
	if (span) return { span: Math.max(line(Number(span[1] ?? span[2])), 1) };
	if (!/^-?\d+$/.test(text) || !Number(text)) return {};
	const number = line(Number(text));
	return side === 'start' ? { start: number } : { end: number };
}

const sides = (value: string) =>
	value.length > MAX_VALUE ? [] : value.split('/', 5).map((part) => part.trim().toLowerCase());

/** `grid-column` or `grid-row`: one line, or two with a slash between them. */
export function gridLines(value: string): EmailGridLines {
	const [start = '', end = ''] = sides(value);
	return { ...gridLine(end, 'end'), ...gridLine(start, 'start') };
}

export interface EmailGridAreas {
	columns: number;
	rows: number;
	places: Map<string, EmailGridPlace>;
}

/** `grid-area`: the name of an area, or up to four lines. */
export function gridArea(value: string, areas: EmailGridAreas | undefined): EmailGridPlace {
	const [row = '', column = '', rowEnd = '', columnEnd = ''] = sides(value);
	return (
		areas?.places.get(row) ?? {
			row: gridLines(`${row}/${rowEnd}`),
			column: gridLines(`${column}/${columnEnd}`),
		}
	);
}

/** The quoted rows of `grid-template-areas`, or `undefined` when there are none. */
export function gridAreas(value: string): EmailGridAreas | undefined {
	if (value.length > MAX_VALUE) return undefined;
	type Lines = { start: number; end: number };
	const places = new Map<string, { row: Lines; column: Lines }>();
	let columns = 0;
	let rows = 0;
	for (const [quoted] of value.matchAll(/"[^"]*"|'[^']*'/g)) {
		if (rows >= MAX_GRID_ROWS) break;
		rows++;
		const names = quoted.slice(1, -1).trim().toLowerCase().split(/\s+/, MAX_GRID_COLUMNS);
		columns = Math.max(columns, names.length);
		names.forEach((name, index) => {
			if (/^\.*$/.test(name)) return;
			const place = places.get(name);
			if (!place) {
				places.set(name, {
					row: { start: rows, end: rows + 1 },
					column: { start: index + 1, end: index + 2 },
				});
				return;
			}
			place.row.end = rows + 1;
			place.column.start = Math.min(place.column.start, index + 1);
			place.column.end = Math.max(place.column.end, index + 2);
		});
	}
	return rows ? { columns, rows, places } : undefined;
}

/** The least width the tracks of a grid ask for in lengths, with the gaps between them. */
export function fixedGridWidth({ columns: { tracks, repeat }, columnGap }: EmailGrid): number {
	const all = [...tracks, ...(repeat?.tracks ?? [])];
	return all.reduce(
		(sum, { min }) => sum + (typeof min === 'object' && 'pt' in min ? min.pt : 0),
		Math.max(all.length - 1, 0) * columnGap,
	);
}
