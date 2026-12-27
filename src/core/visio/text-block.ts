import type { VisioParagraph, VisioText, VisioTextRun } from './model';
import { breakVisioLines, type VisioLineBreaking, type VisioTextLine } from './text-lines';

/** Where the baseline of a line is: three quarters of the line's height below its top. */
const BASELINE = 0.75;

/** One line of a laid-out text block: inches from the block's left edge and its first line's top. */
export interface VisioPlacedLine extends VisioTextLine {
	paragraph: VisioParagraph;
	/** The run its paragraph mark belongs to. */
	mark: VisioTextRun;
	/** Its index in the paragraph, and whether it is the paragraph's last. */
	index: number;
	last: boolean;
	left: number;
	right: number;
	top: number;
	height: number;
	baseline: number;
}
export interface VisioTextBlock {
	lines: VisioPlacedLine[];
	/** All lines and the space between the paragraphs, without the margins. */
	height: number;
	/** Where the first line starts, from the top of the text box. */
	top: number;
	/** Whether the text is higher than the box between its margins. */
	overflows: boolean;
}
export type VisioTextBlockHooks = Pick<VisioLineBreaking, 'measure' | 'fits' | 'line' | 'fragment'>;

/** The paragraphs of a text, or one of Visio's defaults over all of it. */
const paragraphsOf = (text: VisioText): readonly VisioParagraph[] =>
	text.paragraphs?.length
		? text.paragraphs
		: [
				{
					start: 0,
					end: text.plainText.length,
					horizontalAlign: text.horizontalAlign,
					indentLeft: 0,
					indentRight: 0,
					indentFirst: 0,
					spaceBefore: 0,
					spaceAfter: 0,
					lineSpacing: { kind: 'multiple', value: 1.2 },
					direction: 'ltr',
				},
			];

/** The runs of a text, or its default format where it has none. */
const runsOf = (text: VisioText): readonly VisioTextRun[] =>
	text.runs.length
		? text.runs
		: [
				{
					text: text.plainText,
					fontFamily: text.fontFamily,
					fontSize: text.fontSize,
					color: text.color,
					bold: !!text.bold,
					italic: !!text.italic,
					underline: !!text.underline,
				},
			];

/** Cuts runs at offsets, finding the first one by bisection. */
function runSlicer(runs: readonly VisioTextRun[]) {
	const offsets = [0];
	for (const run of runs) offsets.push(offsets.at(-1)! + run.text.length);
	/** The first run that ends after `at`. */
	const runAt = (at: number): number => {
		let lo = 0,
			hi = runs.length;
		while (lo < hi) {
			const mid = (lo + hi) >>> 1;
			if (offsets[mid + 1]! <= at) lo = mid + 1;
			else hi = mid;
		}
		return lo;
	};
	return {
		/** The run of the character at `at`; past the end, the last one (the stored end mark). */
		at: (at: number): VisioTextRun => runs[runAt(at)] ?? runs.at(-1)!,
		slice(start: number, end: number): VisioTextRun[] {
			const result: VisioTextRun[] = [];
			if (start === end) return result;
			for (let index = runAt(start); index < runs.length && offsets[index]! < end; index++) {
				const run = runs[index]!,
					offset = offsets[index]!;
				const text = run.text.slice(Math.max(0, start - offset), Math.max(0, end - offset));
				if (text) result.push({ ...run, text });
			}
			return result;
		},
	};
}

/**
 * Lays a text block out as Visio 16 does (`scripts/office/visio/record-visio-text-lines.ps1`). A
 * line is as high as its paragraph's line spacing says, of its own largest font size, paragraph
 * mark included; no font metric counts, and its baseline is at three quarters of that height.
 * Space before the first paragraph and after the last one is not used, and an indent never moves
 * text out of the block. Lines that mix typefaces are up to a tenth higher in Visio (it adds the
 * largest typographic ascent and descent), which a browser cannot tell and is not done here.
 */
export function layoutVisioText(text: VisioText, hooks: VisioTextBlockHooks): VisioTextBlock {
	const runs = runSlicer(runsOf(text));
	const lines: VisioPlacedLine[] = [];
	let y = 0,
		after = 0;
	for (const [position, paragraph] of paragraphsOf(text).entries()) {
		if (position > 0) y += after + paragraph.spaceBefore;
		after = paragraph.spaceAfter;
		const { left: margin, right: rightMargin } = text.margins;
		// Neither edge leaves the box, and a box narrower than its margins has no room, not less.
		const right = Math.max(
			margin,
			Math.min(text.width, text.width - rightMargin - paragraph.indentRight),
		);
		const rest = Math.max(0, margin + paragraph.indentLeft);
		const starts = [Math.max(0, rest + paragraph.indentFirst), rest].map((at) =>
			Math.min(at, right),
		);
		const start = (index: number) => starts[Math.min(index, 1)]!;
		const { kind, value } = paragraph.lineSpacing;
		const mark = runs.at(paragraph.end);
		const broken = breakVisioLines(runs.slice(paragraph.start, paragraph.end), {
			...hooks,
			room: (index) => right - start(index),
			start: (index) => start(index) - margin,
			tabs: paragraph.tabs ?? [],
			mark,
		});
		for (const [index, line] of broken.entries()) {
			const height = kind === 'exact' ? value : value * line.size;
			lines.push({
				...line,
				paragraph,
				mark,
				index,
				last: index === broken.length - 1,
				left: start(index),
				right,
				top: y,
				height,
				baseline: y + height * BASELINE,
			});
			y += height;
		}
	}
	// Text is aligned between the margins, and text higher than that overflows them the same way.
	const { top, bottom } = text.margins;
	const free = text.height - top - bottom - y;
	const above = { top: 0, middle: free / 2, bottom: free }[text.verticalAlign];
	return { lines, height: y, top: top + above, overflows: free < 0 };
}
