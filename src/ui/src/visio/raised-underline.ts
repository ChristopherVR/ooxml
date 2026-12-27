import type { VisioTextRun } from 'ooxml-core/visio';
import type { MeasureText } from './text-layout';
import { runBaselineShift, runDisplaySize } from './text-run-style';

/** Where the middle of an underline is below the baseline, and its thickness, by displayed size. */
const UNDERLINE_AT = 0.1;
const UNDERLINE_THICKNESS = 0.06;

/** A rectangle from the start of a row and from its baseline, down-positive. */
export interface UnderlineRectangle {
	x: number;
	y: number;
	width: number;
	height: number;
	run: VisioTextRun;
}

const isLowered = (run: VisioTextRun): boolean => run.position === 'subscript';

/**
 * The underlines of a row that cross raised letters. Visio 16 draws one straight line below them and
 * the letters beside them, at the lowest place one of those has it, where a browser gives each its
 * own; lowered letters keep their own in Visio too. Strikethrough is not among them: Visio sets that
 * by the letters of each font. The runs in `covered` need no line of their own. No line goes past
 * `edge`, where the spaces at the end of the row begin.
 */
export function levelUnderlines(
	runs: readonly VisioTextRun[],
	measure: MeasureText,
	wordSpacing = 0,
	edge = Infinity,
): { covered: ReadonlySet<VisioTextRun>; rectangles: UnderlineRectangle[] } {
	const covered = new Set<VisioTextRun>();
	const rectangles: UnderlineRectangle[] = [];
	const groups: VisioTextRun[][] = [];
	let last: VisioTextRun | undefined;
	for (const run of runs) {
		if (last?.underline && run.underline && ![last, run].some(isLowered)) groups.at(-1)!.push(run);
		else groups.push([run]);
		last = run;
	}
	const uneven = groups.map((group) => new Set(group.map((run) => runBaselineShift(run))).size > 1);
	const end = uneven.lastIndexOf(true);
	let x = 0;
	for (const [index, group] of groups.slice(0, end + 1).entries()) {
		const bottom = Math.max(
			...group.map((run) => runBaselineShift(run) + UNDERLINE_AT * runDisplaySize(run)),
		);
		const height = UNDERLINE_THICKNESS * Math.max(...group.map(runDisplaySize));
		let line: UnderlineRectangle | undefined;
		for (const run of group) {
			const spaces = wordSpacing ? (run.text.match(/\s/gu)?.length ?? 0) : 0;
			const width = measure(run.text, run) + spaces * wordSpacing;
			if (uneven[index]) {
				covered.add(run);
				if (line && line.run.color === run.color && line.run.opacity === run.opacity)
					line.width += width;
				else rectangles.push((line = { x, y: bottom - height / 2, width, height, run }));
			}
			x += width;
		}
	}
	for (const line of rectangles) line.width = Math.min(line.width, edge - line.x);
	return { covered, rectangles: rectangles.filter(({ width }) => width > 0) };
}
