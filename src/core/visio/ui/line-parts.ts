import type { VisioParagraph, VisioTextRun } from '../model';
import { hasRightToLeft, visioScaleParts, type VisioScalePart } from '../scale-parts';
import type { VisioTabStop } from '../shape-sections-types';
import { visioTabStarts, type VisioTabSegment } from '../tab-stops';

/** A line of text and the room it has, from the left edge of that room. */
export interface VisioLineBox {
	runs: readonly VisioTextRun[];
	align: VisioParagraph['horizontalAlign'];
	direction: 'ltr' | 'rtl';
	/** Whether it is the last of its paragraph. */
	last: boolean;
	left: number;
	room: number;
	/** Whether it starts after a line break within its paragraph. */
	afterBreak?: boolean;
	/** The room for the spaces at its end that `runs` leaves out. */
	hanging?: number;
	/** The paragraph's stops and where they are measured from, both from the edge the line starts at. */
	tabs?: { stops: readonly VisioTabStop[]; origin: number; spacing: number };
}

/** Text of a line that is drawn as one: of one direction and one character scale, without a tab. */
export interface VisioLinePart {
	runs: VisioTextRun[];
	rtl: boolean;
	scale: number;
	x: number;
	width: number;
	/** What a justified line adds to each space, and a distributed one to each character. */
	wordSpacing: number;
	letterSpacing: number;
	/** Whether the line ends with this part. */
	last: boolean;
}

/** The spaces a justified line makes wider: no other than these two, in Visio and in a browser. */
const SPACES = /[ \u00a0]/g;
const LETTERS = /\P{M}/gu;
const count = (runs: readonly Pick<VisioTextRun, 'text'>[], what: RegExp): number =>
	runs.reduce((sum, run) => sum + (run.text.match(what)?.length ?? 0), 0);
export const countSpaces = (runs: readonly Pick<VisioTextRun, 'text'>[]) => count(runs, SPACES);
/** Characters, each with the marks on it. */
export const countLetters = (runs: readonly Pick<VisioTextRun, 'text'>[]) => count(runs, LETTERS);

/**
 * Whether the browser can place a line as one row: it has no tab, one character scale, nothing that runs
 * from the right, and no space between its letters.
 */
export const isPlainLine = ({ runs, align }: Pick<VisioLineBox, 'runs' | 'align'>): boolean =>
	align !== 'distributed' &&
	!runs.some(
		(run) => run.fontScale !== undefined || run.text.includes('\t') || hasRightToLeft(run.text),
	);

/** The runs of a line between its tab characters, which are not drawn. */
function betweenTabs(runs: readonly VisioTextRun[]): VisioTextRun[][] {
	const segments: VisioTextRun[][] = [[]];
	for (const run of runs)
		for (const [index, text] of run.text.split('\t').entries()) {
			if (index) segments.push([]);
			if (text) segments.at(-1)!.push(text === run.text ? run : { ...run, text });
		}
	return segments;
}

/** The runs up to the first decimal point. */
function beforePoint(runs: readonly VisioTextRun[]): VisioTextRun[] | undefined {
	const at = runs.findIndex((run) => run.text.includes('.'));
	if (at < 0) return undefined;
	const run = runs[at]!;
	return [...runs.slice(0, at), { ...run, text: run.text.slice(0, run.text.indexOf('.')) }];
}

/**
 * How many characters of a part, with `next` after it, a distributed line moves the next one away from: not the last of the
 * line, and not one that touches a letter of a script that runs the other way.
 */
function charactersOf(part: VisioScalePart, next: VisioScalePart | undefined, hanging: number) {
	if (part.rtl) return 0;
	const joined = next ? next.rtl && !/\s$/u.test(part.runs.at(-1)!.text) : !hanging;
	return countLetters(part.runs) - (joined ? 1 : 0);
}

/**
 * Places the text of a line as Visio 16 does (`mixed-direction-native.md`), in reading order. The
 * letters of right-to-left scripts run from the right, everything else from the left, and these
 * blocks follow the direction of the paragraph (`visioScaleParts`). In a right-to-left one the tab
 * stops are measured from the right too. An aligned line moves as a whole. A justified line widens the
 * spaces after its last tab, a distributed one all characters there, its last line included, but no
 * right-to-left letters. The shares of that room are equal.
 */
export function placeVisioLine(
	line: VisioLineBox,
	measure: (text: string, run: VisioTextRun) => number,
): VisioLinePart[] {
	const { align, room, hanging = 0 } = line;
	const rtl = line.direction === 'rtl';
	const widthOf = (runs: readonly VisioTextRun[]) =>
		runs.reduce((sum, run) => sum + (run.text ? measure(run.text, run) : 0), 0);
	const segments = betweenTabs(line.runs).map((runs, index, all) => {
		const parts = visioScaleParts(runs, line.direction).map((part) => ({
			...part,
			width: widthOf(part.runs),
			shares: 0,
		}));
		const width =
			parts.reduce((sum, part) => sum + part.width, 0) + (index === all.length - 1 ? hanging : 0);
		const point = line.tabs?.stops.some((stop) => stop.align === 'decimal') && beforePoint(runs);
		const decimal = point ? widthOf(point) : width;
		return { parts, width, decimal, end: Math.max(0, ...parts.map((part) => part.end)) };
	});
	const { stops, origin, spacing } = line.tabs ?? { stops: [], origin: 0 };
	const starts = visioTabStarts(
		segments satisfies VisioTabSegment[],
		stops,
		origin,
		0,
		spacing,
		room - origin,
	);
	const tail = segments.at(-1)!;
	const free = Math.max(0, room - starts.at(-1)! - tail.width);
	const ending = tail.parts.find((part) => part.end === tail.end);
	let shift = align === 'center' ? free / 2 : align === 'right' ? free : 0;
	let wider = 0;
	const spreads = align === 'distributed';
	if (spreads || (align === 'justify' && !line.last)) {
		const mixed = tail.parts.some((part) => part.rtl);
		// In a right-to-left paragraph the tab or line break before such text takes a share of the room
		// as a space does, and so does the end of the line after a letter that runs from the right.
		const before = rtl && mixed && (segments.length > 1 || line.afterBreak) ? 1 : 0;
		let shares = before + (rtl && ending?.rtl && !hanging ? 1 : 0);
		const starting = new Map(tail.parts.map((part) => [part.start, part]));
		for (const part of tail.parts) {
			const next = starting.get(part.end);
			part.shares = spreads ? charactersOf(part, next, hanging) : countSpaces(part.runs);
			shares += part.shares;
		}
		if (shares) {
			wider = free / shares;
			starts[starts.length - 1]! += before * wider;
			for (const part of tail.parts) {
				part.width += part.shares * wider;
				tail.width += part.shares * wider;
			}
		} else if (spreads) shift = free / 2;
	}
	return segments.flatMap(({ parts, width, end }, index) => {
		const isTail = index === segments.length - 1;
		const start = starts[index]! + shift;
		let x = line.left + (rtl ? room - start - width : start);
		const edges = new Map<VisioScalePart, number>();
		for (const part of parts) {
			const last = isTail && part.end === end;
			// The spaces at the end follow the letters: left of those that run from the right.
			const [before, after] = last ? (part.rtl ? [hanging, 0] : [0, hanging]) : [0, 0];
			edges.set(part, x + before);
			x += before + part.width + after;
		}
		return parts
			.sort((a, b) => a.start - b.start)
			.map((part) => ({
				runs: part.runs,
				rtl: part.rtl,
				scale: part.scale,
				x: edges.get(part)!,
				width: part.width,
				wordSpacing: isTail && !spreads ? wider : 0,
				letterSpacing: isTail && spreads && !part.rtl ? wider : 0,
				last: isTail && part.end === end,
			}));
	});
}
