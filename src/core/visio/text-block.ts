import type { VisioParagraph, VisioText, VisioTextRun } from './model';
import { laidOutPieces } from './run-measures';
import type { VisioTabStop } from './shape-sections-types';
import { VISIO_DEFAULT_TAB_SPACING, visioTabStop } from './tab-stops';
import { withInitialCaps } from './text-case';
import { VISIO_LINE_SPACES } from './text-breaks';
import { breakVisioLines, type VisioLineBreaking, type VisioTextLine } from './text-lines';

/** Where the baseline of a line is: three quarters of the line's height below its top. */
const BASELINE = 0.75;

/**
 * One line of a laid-out text block, in inches. `start` and `end` are the edges it lies between,
 * from the edge its paragraph starts at: the left one of the box, or the right one for a
 * right-to-left paragraph. The other values are from the top of the first line.
 */
export interface VisioPlacedLine extends VisioTextLine {
	paragraph: VisioParagraph;
	/** The run its paragraph mark belongs to. */
	mark: VisioTextRun;
	/** The spaces at its end are left out of `runs`. */
	trimmed: boolean;
	/** Its index in the paragraph, and whether it is the paragraph's last. */
	index: number;
	last: boolean;
	start: number;
	end: number;
	top: number;
	height: number;
	baseline: number;
	/** The tab stops of the paragraph with its left indent, which is one too. */
	tabs: readonly VisioTabStop[];
	/** The bullet, drawn like a run `gap` before the line's text. */
	bullet?: VisioTextRun & { gap: number };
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
export type VisioTextBlockHooks = Pick<
	VisioLineBreaking,
	'measure' | 'fits' | 'line' | 'fragment'
> & {
	/** The character and font a bullet is drawn with; by default those of Visio. */
	bullet?(bullet: VisioBullet, textFamily: string): Pick<VisioTextRun, 'text' | 'fontFamily'>;
};
type VisioBullet = NonNullable<VisioParagraph['bullet']>;

/** A bullet is drawn like the first character of its paragraph, without its position or case. */
function bulletRun(
	bullet: VisioBullet,
	first: VisioTextRun,
	drawn: Pick<VisioTextRun, 'text' | 'fontFamily'>,
): VisioTextRun {
	return {
		text: drawn.text,
		fontFamily: drawn.fontFamily,
		fontSize: bullet.fontSize,
		color: first.color,
		...(first.opacity === undefined ? {} : { opacity: first.opacity }),
		...(first.fontScale === undefined ? {} : { fontScale: first.fontScale }),
		bold: !bullet.glyph && first.bold,
		italic: !bullet.glyph && first.italic,
		underline: false,
		...(bullet.ascent === undefined ? {} : { ascent: bullet.ascent }),
	};
}

/**
 * How far the text starts after its bullet. The bullet stands at IndLeft + IndFirst and the text at
 * the next stop: TextPosAfterBullet when that is past the start of the bullet, and otherwise
 * IndLeft or the next default tab stop, whichever comes first. The paragraph's own tab stops do not
 * count, and where the bullet is wider than the gap the text follows it directly.
 */
function bulletGap(paragraph: VisioParagraph, width: number, spacing: number): number {
	const { indentLeft, indentFirst } = paragraph;
	const { offset } = paragraph.bullet!;
	// A hanging bullet left of the margin has its stops measured from the bullet.
	const start = indentFirst < 0 ? Math.max(0, indentLeft + indentFirst) : indentLeft + indentFirst;
	const past = (position: number) => position > start + 1e-9;
	let stop = offset;
	if (!past(offset)) {
		stop = visioTabStop([], start, spacing).position;
		if (past(indentLeft)) stop = Math.min(stop, indentLeft);
	}
	return Math.max(stop - start, width);
}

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

/** The runs without the spaces at their end, found from the end: the text may be all spaces. */
function withoutHanging(runs: readonly VisioTextRun[]): VisioTextRun[] {
	const kept = [...runs];
	for (let last = kept.pop(); last; last = kept.pop()) {
		let end = last.text.length;
		while (end && VISIO_LINE_SPACES.includes(last.text[end - 1]!)) end--;
		if (end) return [...kept, { ...last, text: last.text.slice(0, end) }];
	}
	return kept;
}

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

/** An indent from a margin: a negative one goes no further than the edge of the box. */
const indented = (indent: number, margin: number): number =>
	indent < 0 ? Math.max(indent, -margin) : indent;

/**
 * Lays a text block out as Visio 16 does (`scripts/office/visio/record-visio-text-lines.ps1`). A
 * line is as high as its paragraph's line spacing says, of its own largest font size, paragraph
 * mark included, and its baseline is at three quarters of that height. Where a line mixes fonts, the
 * most that one of them has above the baseline and the most that one has below it stand in for that
 * size (`font-measures.ts`), and the font of a bullet counts like any other. A line with a font this is
 * not known of is as high as in one font, and so is every line of vertical text.
 * Space before the first paragraph and after the last one is not used, and an indent never moves
 * text out of the block. A bullet stands where its first line would start, and the text after it at
 * the next stop.
 */
export function layoutVisioText(text: VisioText, hooks: VisioTextBlockHooks): VisioTextBlock {
	const runs = runSlicer(withInitialCaps(runsOf(text), text.fields));
	const spacing = text.defaultTabStop ?? VISIO_DEFAULT_TAB_SPACING;
	const lines: VisioPlacedLine[] = [];
	let y = 0,
		after = 0;
	for (const [position, paragraph] of paragraphsOf(text).entries()) {
		if (position > 0) y += after + paragraph.spaceBefore;
		after = paragraph.spaceAfter;
		// Right-to-left paragraphs mirror their indents, but the margins stay where they are.
		const rtl = paragraph.direction === 'rtl';
		const { left, right } = text.margins;
		const [margin, endMargin] = rtl ? [right, left] : [left, right];
		// A negative margin makes the room between them wider, to the right (`negative-margins-native.md`).
		const from = Math.max(0, left);
		const beyond = Math.min(0, left);
		// Counted from the side the paragraph starts at. The width can be without end.
		const origin = rtl ? right + beyond : from;
		const limit = text.width - (rtl ? from : right + beyond);
		// No negative indent leaves the box, and a box narrower than its margins has no room, not less.
		const end = Math.max(origin, limit - indented(paragraph.indentRight, endMargin));
		const indent = indented(paragraph.indentLeft, margin);
		const rest = origin + indent;
		const first = runs.at(paragraph.start);
		const bullet =
			paragraph.bullet &&
			bulletRun(
				paragraph.bullet,
				first,
				hooks.bullet?.(paragraph.bullet, first.fontFamily) ??
					paragraph.bullet.glyph ??
					paragraph.bullet,
			);
		const gap = bullet ? bulletGap(paragraph, hooks.measure(bullet.text, bullet), spacing) : 0;
		const { indentFirst } = paragraph;
		const hanging =
			indentFirst < 0 ? Math.max(indent + indentFirst, -margin) : indent + indentFirst;
		const starts = [origin + hanging + gap, rest].map((at) => Math.min(at, end));
		// The left indent is a tab stop too: that is how a hanging indent works.
		const tabs = [...(paragraph.tabs ?? []), { position: indent, align: 'left' as const }].sort(
			(a, b) => a.position - b.position,
		);
		const start = (index: number) => starts[Math.min(index, 1)]!;
		// Hanging spaces would move a line off the edge it is anchored to.
		const trims = rtl || paragraph.horizontalAlign !== 'left';
		const { kind, value } = paragraph.lineSpacing;
		const mark = runs.at(paragraph.end);
		const content = runs.slice(paragraph.start, paragraph.end);
		const broken = breakVisioLines(content.flatMap(laidOutPieces), {
			...hooks,
			room: (index) => end - start(index),
			start: (index) => start(index) - origin,
			tabs,
			tabSpacing: spacing,
			rtl,
			mark,
			bullet,
		});
		for (const [index, line] of broken.entries()) {
			// A larger bullet makes its line higher.
			const larger = index === 0 && bullet ? bullet.fontSize : 0;
			const size = Math.max(line.size, larger);
			const extent = text.vertical ? size : Math.max(line.extent, larger);
			const height = kind === 'exact' ? value : value * extent;
			lines.push({
				...line,
				size,
				tabs,
				...(index === 0 && bullet ? { bullet: { ...bullet, gap } } : {}),
				runs: trims ? withoutHanging(line.runs) : line.runs,
				trimmed: trims && line.hanging > 0,
				paragraph,
				mark,
				index,
				last: index === broken.length - 1,
				start: start(index),
				end,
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
	// The heights are sums, so a text that just fits may come out a rounding error too high.
	return { lines, height: y, top: top + above, overflows: free < -1e-6 };
}
