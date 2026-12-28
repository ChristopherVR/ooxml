import type { VisioTextRun } from '../model';
import { letterLinePieces } from '../run-measures';
import { countLetters, countSpaces, type VisioLinePart } from './line-parts';
import { runBaselineShift, runDisplaySize } from './run-position';

/** A line under, over or through letters: a rectangle from the baseline of the text, down-positive. */
export interface VisioLetterLine {
	kind: 'underline' | 'overline' | 'strikethrough';
	run: VisioTextRun;
	x: number;
	y: number;
	width: number;
	height: number;
}

/** Letters of one run in one font, `right` being where the next ones start. */
interface Letters {
	run: VisioTextRun;
	x: number;
	right: number;
	/** The baseline below that of the line (or below its middle in vertical text), down-positive. */
	shift: number;
	under: number;
	thickness: number;
	strike: number;
	strikeThickness: number;
	over: number;
}

/** The letters of the parts of a line from left to right. */
function lettersOf(
	parts: readonly Omit<VisioLinePart, 'scale' | 'last'>[],
	measure: (text: string, run: VisioTextRun) => number,
	vertical: boolean,
): Letters[] {
	const all: Letters[] = [];
	for (const part of parts) {
		let at = 0;
		for (const run of part.runs) {
			const size = runDisplaySize(run);
			for (const { text, lines } of letterLinePieces(run)) {
				const wider =
					part.wordSpacing * countSpaces([{ text }]) +
					part.letterSpacing * countLetters([{ text }]);
				const start = Math.min(at, part.width);
				at += measure(text, run) + wider;
				const end = Math.min(at, part.width);
				const [under, thickness, strike, strikeThickness, over, , middle, left] = lines;
				// Through upright letters it goes just beside the middle.
				const beside = vertical && left !== undefined;
				all.push({
					run,
					x: part.x + (part.rtl ? part.width - end : start),
					right: part.x + (part.rtl ? part.width - start : end),
					shift: runBaselineShift(run) + (vertical ? middle * size : 0),
					under: under * size,
					thickness: thickness * size,
					strike: (beside ? middle - strikeThickness / 2 : strike) * size,
					strikeThickness: strikeThickness * size,
					over: over * size,
				});
			}
		}
	}
	return all.sort((a, b) => a.x - b.x);
}

/** How far apart letters are that a line does not join: more than a rounding error. */
const GAP = 1e-4;
/** How far apart two places are that count as one. */
const SAME = 1e-9;

/**
 * Neighbouring letters whose line has the same `kind`, those for which it is empty left out. Letters in
 * the position `alone` are only grouped with others that are raised or lowered as much.
 */
function groupsOf(
	letters: readonly Letters[],
	kind: (run: VisioTextRun) => string,
	alone: VisioTextRun['position'],
): Letters[][] {
	const groups: Letters[][] = [];
	let last: Letters | undefined;
	for (const each of letters) {
		const own = kind(each.run);
		const apart =
			!last ||
			kind(last.run) !== own ||
			each.x - last.right > GAP ||
			([last, each].some(({ run }) => run.position === alone) &&
				Math.abs(runBaselineShift(last.run) - runBaselineShift(each.run)) > SAME);
		last = each;
		if (!own) continue;
		if (apart) groups.push([each]);
		else groups.at(-1)!.push(each);
	}
	return groups;
}

/** The letters of a group that lie farthest to the page's left in vertical text, or to its right. */
function outermost(group: readonly Letters[], side: 'left' | 'right'): Letters[] {
	const shifts = group.map(({ shift }) => shift);
	const reduce = side === 'left' ? Math.max : Math.min;
	const outer = shifts.reduce((a, b) => reduce(a, b));
	return group.filter(({ shift }) => Math.abs(shift - outer) <= SAME);
}

/**
 * Where the one line of a group is, below the baseline, and how thick. Visio averages those of its
 * letters by their widths, `passed` letters left out; where there are no others, it is the lowest.
 */
function averageLine(
	group: readonly Letters[],
	at: (letters: Letters) => number,
	passed?: VisioTextRun['position'],
): { at: number; thickness: number } {
	const counted = passed ? group.filter(({ run }) => run.position !== passed) : group;
	if (!counted.length) {
		const lowest = group.reduce((low, each) => (at(each) > at(low) ? each : low));
		return { at: at(lowest), thickness: lowest.thickness };
	}
	const width = ({ x, right }: Letters) => Math.max(right - x, 1e-9);
	const total = counted.reduce((sum, each) => sum + width(each), 0);
	const mean = (value: (letters: Letters) => number) =>
		counted.reduce((sum, each) => sum + value(each) * width(each), 0) / total;
	return { at: mean(at), thickness: mean((each) => each.thickness) };
}

/**
 * The underlines, overlines and strikethroughs of a line of text as Visio 16 draws them
 * (`text-decorations-native.md`), each letter's place and thickness being those of its font. One underline
 * goes below normal and raised letters, at the average of the normal ones; lowered letters have their
 * own, one for neighbours that are lowered as much. One overline goes above normal and lowered letters
 * without an underline, and raised ones have their own in the same way; with an underline every run has its
 * own. A strikethrough changes with the font and size. A double underline is two lines half as thick, a double
 * strikethrough two whole ones; either replaces the single one. No line goes past `edge`, where the
 * spaces at the end of a line begin.
 *
 * In `vertical` text (`vertical-text-native.md`) `y` is from the middle of the line and nothing else changes but
 * whose letters the one line is averaged of: an underline of those whose baseline is farthest to the
 * page's left, raised ones too, and an overline of those farthest to its right, lowered ones too.
 */
export function visioLetterLines(
	parts: readonly Omit<VisioLinePart, 'scale' | 'last'>[],
	measure: (text: string, run: VisioTextRun) => number,
	edge = Infinity,
	vertical = false,
): VisioLetterLine[] {
	const letters = lettersOf(parts, measure, vertical);
	const lines: VisioLetterLine[] = [];
	/** The line of each kind that letters went on with last, `at` telling the two of a double one apart. */
	const open = new Map<string, VisioLetterLine>();
	const add = (
		kind: VisioLetterLine['kind'],
		of: Letters,
		middle: number,
		height: number,
		at = 0,
	) => {
		const width = Math.min(of.right, edge) - of.x;
		if (width <= 0) return;
		const y = middle - height / 2;
		const key = kind + at;
		const last = open.get(key);
		if (
			last &&
			Math.abs(last.y - y) < SAME &&
			Math.abs(last.x + last.width - of.x) <= GAP &&
			Math.abs(last.height - height) < SAME &&
			last.run.color === of.run.color &&
			last.run.opacity === of.run.opacity
		)
			last.width += width;
		else {
			const line = { kind, run: of.run, x: of.x, y, width, height };
			open.set(key, line);
			lines.push(line);
		}
	};
	const underlineOf = (run: VisioTextRun) =>
		run.doubleUnderline ? 'double' : run.underline ? 'single' : '';
	for (const group of groupsOf(letters, underlineOf, 'subscript')) {
		const place = (each: Letters) => each.shift + each.under;
		const { at, thickness } = vertical
			? averageLine(outermost(group, 'left'), place)
			: averageLine(group, place, 'superscript');
		for (const each of group)
			if (each.run.doubleUnderline)
				for (const by of [-0.75, 1.25])
					add('underline', each, at + by * thickness, thickness / 2, by);
			else add('underline', each, at, thickness);
	}
	const overlineOf = (run: VisioTextRun) => (run.overline && !underlineOf(run) ? 'single' : '');
	for (const group of groupsOf(letters, overlineOf, 'superscript')) {
		const place = (each: Letters) => each.shift - each.over;
		const { at, thickness } = vertical
			? averageLine(outermost(group, 'right'), place)
			: averageLine(group, place, 'subscript');
		for (const each of group) add('overline', each, at, thickness);
	}
	for (const each of letters) {
		if (each.run.overline && underlineOf(each.run))
			add('overline', each, each.shift - each.over, each.thickness);
		const at = each.shift - each.strike;
		const thickness = each.strikeThickness;
		if (each.run.doubleStrikethrough)
			for (const by of [-1, 1]) add('strikethrough', each, at + by * thickness, thickness, by);
		else if (each.run.strikethrough) add('strikethrough', each, at, thickness);
	}
	return lines;
}
