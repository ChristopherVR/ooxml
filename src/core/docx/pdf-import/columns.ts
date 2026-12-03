/**
 * Multi-column regions: a run of lines that a vertical gutter (no ink, text on both sides) cuts
 * all the way down is read column by column. Columns must be wide and mostly filled, so a
 * borderless table (wide gaps, or column-gap tabs inside a column) stays one column
 * (`borderless.ts` rebuilds it).
 */
import { markerOf } from './list-markers';
import type { Line } from './lines';
import type { TextArea } from './paragraphs';
import { inkIntervals, splitLine } from './sublines';

export interface SingleBand {
	kind: 'single';
	lines: Line[];
}

export interface ColumnBand {
	kind: 'columns';
	/** Each column's lines, top to bottom. */
	columns: Line[][];
	/** Each column's left and right ink edges. */
	bounds: [number, number][];
	top: number;
	bottom: number;
	/** The narrowest gap between two columns, points. */
	space: number;
}

export type Band = SingleBand | ColumnBand;

const MIN_GUTTER = 8;
/** Lines must cross a gutter this many times for it to count. */
const MIN_STRADDLES = 3;

type Gap = [number, number];

function freeGaps(line: Line, zone: Gap): Gap[] {
	const ink = inkIntervals(line, 4);
	const gaps: Gap[] = [];
	for (let at = 1; at < ink.length; at++) {
		const gap: Gap = [ink[at - 1]![1], ink[at]![0]];
		const middle = (gap[0] + gap[1]) / 2;
		if (gap[1] - gap[0] >= MIN_GUTTER && middle > zone[0] && middle < zone[1]) gaps.push(gap);
	}
	return gaps;
}

/** What is left of a gutter once `line`'s ink is taken out of it (the widest free piece). */
function narrow(gutter: Gap, line: Line): Gap | undefined {
	let pieces: Gap[] = [gutter];
	for (const [start, end] of inkIntervals(line, 0)) {
		pieces = pieces.flatMap(([a, b]): Gap[] => {
			if (end <= a || start >= b) return [[a, b]];
			const parts: Gap[] = [
				[a, Math.min(b, start)],
				[Math.max(a, end), b],
			];
			return parts.filter(([x, y]) => y - x > 0);
		});
	}
	const best = pieces.sort((x, y) => y[1] - y[0] - (x[1] - x[0]))[0];
	return best && best[1] - best[0] >= MIN_GUTTER * 0.75 ? best : undefined;
}

const straddles = (line: Line, gutter: Gap) => {
	const ink = inkIntervals(line, 0);
	return (
		ink.some(([, end]) => end <= gutter[0] + 0.5) && ink.some(([start]) => start >= gutter[1] - 0.5)
	);
};

/** Repeated internal tab stops on short lines are evidence for a table inside this band. */
function hasTableTabs(column: Line[], right: number): boolean {
	const stops: number[] = [];
	for (const line of column) {
		if (right - line.right <= Math.max(3, line.size * 0.4)) continue;
		const marker = markerOf(line);
		const local: number[] = [];
		let length = 0;
		for (const [index, fragment] of line.fragments.entries()) {
			length += fragment.text.length;
			if (fragment.leader || !fragment.text.endsWith('\t') || (marker && length <= marker.length))
				continue;
			const target = line.fragments[index + 1]?.x;
			if (target === undefined) continue;
			if (stops.some((stop) => Math.abs(stop - target) < 2)) return true;
			local.push(target);
		}
		stops.push(...local);
	}
	return false;
}

/**
 * Full lines in a text column can have gaps wider than a tab, especially with justification.
 * Keeps real hanging-list and leader tabs and normalizes the word gaps.
 */
function wordGaps(column: Line[], right: number): void {
	for (const line of column) {
		if (right - line.right > Math.max(3, line.size * 0.4)) continue;
		const marker = markerOf(line);
		let at = 0;
		for (const fragment of line.fragments) {
			at += fragment.text.length;
			if (!fragment.leader && (!marker || at > marker.length))
				fragment.text = fragment.text.replace(/\t/g, ' ');
		}
		// A space drawn past the gutter (the other column's) leaves no gap after a full line.
		while (line.fragments.length > 1 && !line.fragments.at(-1)!.text.trim()) line.fragments.pop();
		const last = line.fragments.at(-1)!;
		if (/\s\s$/.test(last.text)) last.text = `${last.text.trimEnd()} `;
		line.text = line.fragments.map((fragment) => fragment.text).join('');
	}
}

function region(
	lines: Line[],
	from: number,
	area: TextArea,
): { end: number; band: ColumnBand } | undefined {
	const width = area.right - area.left;
	const zone: Gap = [area.left + 0.15 * width, area.right - 0.15 * width];
	let gutters = freeGaps(lines[from]!, zone);
	if (!gutters.length) return undefined;
	let end = from + 1;
	while (end < lines.length) {
		const line = lines[end]!;
		if (line.baseline - lines[end - 1]!.baseline > 4 * line.size) break;
		const next = gutters.map((gutter) => narrow(gutter, line)).filter((gap): gap is Gap => !!gap);
		if (!next.length) break;
		gutters = next;
		end++;
	}
	const run = lines.slice(from, end);
	gutters = gutters.filter(
		(gutter) => run.filter((line) => straddles(line, gutter)).length >= MIN_STRADDLES,
	);
	if (!gutters.length || run.length < 4) return undefined;
	const cuts = gutters.map(([a, b]) => (a + b) / 2).sort((a, b) => a - b);
	const columns: Line[][] = cuts.map(() => []).concat([[]]);
	for (const line of run)
		splitLine(line, cuts, true).forEach((piece, index) => {
			if (piece) columns[index]!.push(piece);
		});
	if (columns.some((column) => column.length < 2)) return undefined;
	const bounds = columns.map((column): [number, number] => [
		Math.min(...column.map((line) => line.left)),
		Math.max(...column.map((line) => line.right)),
	]);
	const size = run[0]!.size;
	const widths = bounds.map(([a, b]) => b - a);
	const space = Math.min(...bounds.slice(1).map(([a], index) => a - bounds[index]![1]));
	const filled = columns.every((column, index) => {
		const ratios = column
			.map((line) => (line.right - line.left) / widths[index]!)
			.sort((a, b) => a - b);
		return ratios[Math.floor(ratios.length / 2)]! >= 0.5;
	});
	if (
		!filled ||
		space <= 0 ||
		Math.min(...widths) < 6 * size ||
		space > 0.5 * Math.min(...widths) ||
		columns.some((column, index) => hasTableTabs(column, bounds[index]![1])) ||
		// A narrow trailing band that ends well inside the page can be the tail of a table.
		(Math.max(...widths) > 1.5 * Math.min(...widths) && area.right - bounds.at(-1)![1] > 1.5 * size)
	)
		return undefined;
	columns.forEach((column, index) => wordGaps(column, bounds[index]![1]));
	return {
		end,
		band: {
			kind: 'columns',
			columns,
			bounds,
			top: Math.min(...run.map((line) => line.top)),
			bottom: Math.max(...run.map((line) => line.bottom)),
			space,
		},
	};
}

/**
 * The column a line sits in, if it crosses no gutter: it stays clear of the columns on either
 * side, which tolerates a line a little wider than the region's own lines of that column.
 */
function columnOf(line: Line, band: ColumnBand): number {
	const slack = Math.max(2, line.size * 0.2);
	const { bounds } = band;
	return bounds.findIndex(
		([left, right], index) =>
			line.left >= (index > 0 ? bounds[index - 1]![1] : left) - slack &&
			line.right <= (index < bounds.length - 1 ? bounds[index + 1]![0] : right) + slack,
	);
}

/**
 * How many of the lines just above a column region belong to it: columns whose first lines never
 * share a baseline (paragraph spacing offsets them) start above the first line with ink on both
 * sides of the gutter. Each such line stays inside one column, and together they reach more than
 * one column, so a heading over the first column alone stays above the region (#695). The end
 * of a full-width paragraph (lines in the first column right under a line that crosses the
 * gutter) stays above too.
 */
function linesAbove(single: Line[], band: ColumnBand): number {
	let count = 0;
	const reached = new Set<number>();
	let below = Math.min(...band.columns.map((column) => column[0]!.baseline));
	for (let at = single.length - 1; at >= 0; at--) {
		const line = single[at]!;
		const column = columnOf(line, band);
		if (column < 0 || below - line.baseline > 4 * line.size) break;
		reached.add(column);
		below = line.baseline;
		count++;
	}
	// Trade-off: when the region's first column starts a line's distance under a line that
	// crosses the gutter, with no paragraph spacing between them, its first lines are read as
	// the end of that full-width paragraph and stay above the region. The end of a paragraph is
	// far more common there than a column that starts with no space before it.
	let begin = single.length - count;
	let previous = single[begin - 1];
	if (previous && columnOf(previous, band) < 0) {
		while (
			begin < single.length &&
			columnOf(single[begin]!, band) === 0 &&
			single[begin]!.baseline - previous.baseline <= 1.6 * single[begin]!.size
		)
			previous = single[begin++]!;
		count = single.length - begin;
		reached.clear();
		for (const line of single.slice(begin)) reached.add(columnOf(line, band));
	}
	if (reached.size < 2) return 0;
	const above = single.slice(single.length - count);
	band.columns.forEach((column, index) => {
		const own = above.filter((line) => columnOf(line, band) === index);
		wordGaps(own, band.bounds[index]![1]);
		column.unshift(...own);
	});
	band.top = Math.min(band.top, ...above.map((line) => line.top));
	return count;
}

/** The page's lines as single-column runs and column regions, top to bottom. */
export function splitColumns(lines: Line[], area: TextArea): Band[] {
	const bands: Band[] = [];
	let single: Line[] = [];
	let at = 0;
	while (at < lines.length) {
		const found = region(lines, at, area);
		if (!found) {
			single.push(lines[at]!);
			at++;
			continue;
		}
		single = single.slice(0, single.length - linesAbove(single, found.band));
		if (single.length) bands.push({ kind: 'single', lines: single });
		single = [];
		bands.push(found.band);
		at = found.end;
	}
	if (single.length) bands.push({ kind: 'single', lines: single });
	return bands;
}
