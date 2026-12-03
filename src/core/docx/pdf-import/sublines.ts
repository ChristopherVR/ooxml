/**
 * Pieces of a line: the fragments a table cell or a page column takes from a line become a line of
 * their own, with the column-gap tab that joined them to their neighbours removed.
 */
import type { Fragment, Line } from './lines';

const blank = (fragment: Fragment) => !fragment.text.trim();

/** The ink extent of a fragment: trailing spaces and tabs (which producers draw) do not count. */
export function inkRight(fragment: Fragment): number {
	const kept = fragment.text.trimEnd().length / Math.max(1, fragment.text.length);
	return fragment.x + fragment.width * kept;
}

/**
 * The width of a line's first word, points (what a line before it lacked room for if it wrapped);
 * words a no-break space joins wrap together.
 */
export function firstWordWidth(line: Line): number {
	const fragment = line.fragments.find((item) => !blank(item));
	if (!fragment) return 0;
	const word = /^[\S\u00a0]+/.exec(fragment.text.trimStart())?.[0] ?? '';
	return (fragment.width * word.length) / Math.max(1, fragment.text.length);
}

/** A line made of some of `line`'s fragments, or undefined when they hold no text. */
export function subLine(line: Line, fragments: Fragment[], preserveTabs = false): Line | undefined {
	const kept = fragments.map((fragment) => ({
		...fragment,
		text: preserveTabs ? fragment.text : fragment.text.replace(/\t/g, ' '),
	}));
	while (kept.length && blank(kept[0]!)) kept.shift();
	while (kept.length && blank(kept[kept.length - 1]!)) kept.pop();
	if (!kept.length) return undefined;
	const last = kept[kept.length - 1]!;
	const right = inkRight(last);
	last.text = last.text.trimEnd();
	kept[0]!.text = kept[0]!.text.trimStart();
	return {
		...line,
		fragments: kept,
		left: kept[0]!.x,
		right: preserveTabs ? right : inkRight(last),
		text: kept.map((fragment) => fragment.text).join(''),
		bold: kept.every((fragment) => fragment.font.bold || blank(fragment)),
	};
}

/** The ink intervals of a line, left to right, joined where they are closer than `join` points. */
export function inkIntervals(line: Line, join: number): [number, number][] {
	const out: [number, number][] = [];
	for (const fragment of line.fragments) {
		if (blank(fragment)) continue;
		const start = fragment.x;
		const end = inkRight(fragment);
		const last = out[out.length - 1];
		if (last && start - last[1] < join) last[1] = Math.max(last[1], end);
		else out.push([start, end]);
	}
	return out;
}

/** Baselines from neighbouring columns can make an entire smaller line look like script. */
function restorePaintedMetrics(line: Line): void {
	const words = line.fragments.filter((fragment) => !blank(fragment));
	const first = words[0];
	const source = first?.scriptSource;
	if (
		!source ||
		words.some(
			(fragment) =>
				!fragment.scriptSource ||
				fragment.script !== first.script ||
				Math.abs(fragment.scriptSource.size - source.size) > 0.5 ||
				Math.abs(fragment.scriptSource.baseline - source.baseline) > 1,
		)
	)
		return;
	for (const fragment of words) {
		fragment.size = fragment.scriptSource?.size ?? source.size;
		delete fragment.script;
		delete fragment.scriptSource;
	}
	line.size = source.size;
	line.baseline = source.baseline;
	line.top = source.baseline - source.size * 0.8;
	line.bottom = source.baseline + source.size * 0.25;
}

/** Splits a line at the `cuts` (x positions, ascending): one piece (maybe undefined) per band. */
export function splitLine(line: Line, cuts: number[], preserveTabs = false): (Line | undefined)[] {
	const groups: Fragment[][] = Array.from({ length: cuts.length + 1 }, () => []);
	let band = 0;
	for (const fragment of line.fragments) {
		const middle = blank(fragment) ? fragment.x : fragment.x + fragment.width / 2;
		if (!blank(fragment)) {
			band = 0;
			while (band < cuts.length && middle >= cuts[band]!) band++;
		}
		groups[band]!.push(fragment);
	}
	const pieces = groups.map((fragments) => subLine(line, fragments, preserveTabs));
	if (pieces.filter(Boolean).length > 1)
		for (const piece of pieces) if (piece) restorePaintedMetrics(piece);
	return pieces;
}
