import {
	layoutVisioText,
	VISIO_DEFAULT_TAB_SPACING,
	type VisioParagraph,
	type VisioTabStop,
	type VisioText,
	type VisioTextBlock,
	type VisioTextRun,
} from 'ooxml-core/visio';
import { visioLineMargin, visioVerticalFrame } from 'ooxml-core/visio/ui';
import { displayableBullet } from './bullet-glyph';
import {
	measureBrowserText,
	measureVerticalText,
	createTextLayoutBudget,
	TextLayoutBudgetError,
	type TextLayoutBudget,
	type MeasureText,
} from './text-layout';
export interface PositionedLine {
	runs: VisioTextRun[];
	/** The spaces at its end are left out of `runs`. */
	trimmed: boolean;
	/** What the line is aligned by: without the spaces that hang at its end, but with them in rtl. */
	width: number;
	/** The width it is drawn in: all of the line where that is stretched, `width` where it is not. */
	span: number;
	/** The line's box, `y` being its baseline. */
	top: number;
	height: number;
	x: number;
	y: number;
	/** The left edge of the room of the line, and its width. */
	left: number;
	availableWidth: number;
	/** The room for the spaces at the end of a right-to-left line, which are not in `runs`. */
	hanging: number;
	align: VisioParagraph['horizontalAlign'];
	/** Which part of the line `x` is: its left side, its middle or its right side. */
	anchor: 'start' | 'middle' | 'end';
	direction: 'ltr' | 'rtl';
	last: boolean;
	/** Whether it starts after a line break within its paragraph. */
	afterBreak?: boolean;
	/** The bullet, drawn like a run `gap` before the line's text. */
	bullet?: VisioTextRun & { gap: number };
	/**
	 * The paragraph's tab stops, the edge they are measured from, itself from where the line starts,
	 * and the spacing past the last.
	 */
	tabs?: { stops: readonly VisioTabStop[]; origin: number; spacing: number };
}
export interface ParagraphLayout extends Omit<VisioTextBlock, 'lines'> {
	lines: PositionedLine[];
	/** How much higher than text in one font its lines are where they mix fonts, 1 where none does. */
	rise: number;
}
/** {@link ParagraphLayout.rise} of a text, for an editor that shows it in one font. */
export function mixedFontRise(text: VisioText): number {
	if (text.vertical || !text.runs.some((run) => run.ascent !== undefined)) return 1;
	try {
		return layoutParagraphs(text).rise;
	} catch {
		return 1; // More text than is laid out: it is not painted either.
	}
}
/**
 * The lines of a text block as `layoutVisioText` breaks and places them, within a work budget. Those of
 * vertical text are placed in its turned box (`visioVerticalFrame`).
 */
export function layoutParagraphs(
	source: VisioText,
	measure: MeasureText = source.vertical ? measureVerticalText : measureBrowserText,
	budget: TextLayoutBudget = createTextLayoutBudget(),
): ParagraphLayout {
	const text = source.vertical ? visioVerticalFrame(source) : source;
	const scope = budget.forShape();
	const paragraphs = text.paragraphs ?? [];
	if (![text.width, text.margins.left, text.margins.right].every(Number.isFinite))
		throw new TextLayoutBudgetError('Text layout has invalid dimensions.');
	if (text.runs.length > 10_000 || paragraphs.length > 5000)
		throw new TextLayoutBudgetError('Text layout exceeds its per-shape run/paragraph limit.');
	// Reserve before tokenization or browser measurement, separators and uncovered ranges included.
	scope.reserveCharacters(text.plainText.length);
	let previousEnd = 0;
	for (const { start, end } of paragraphs) {
		if (
			!Number.isSafeInteger(start) ||
			!Number.isSafeInteger(end) ||
			start < previousEnd ||
			end < start ||
			end > text.plainText.length
		)
			throw new TextLayoutBudgetError(
				'Paragraph ranges must be ordered, non-overlapping and within the text.',
			);
		previousEnd = end;
	}
	const block = layoutVisioText(text, {
		measure: (value, run) => scope.measure(value, run, measure),
		// Unlike a horizontal line, a vertical one can be filled to its end.
		...(text.vertical && { fits: (width, room) => width < room + 1e-4 }),
		line: () => scope.reserveLine(),
		fragment: () => scope.reserveFragment(),
		bullet: displayableBullet,
	});
	const sum = (key: 'size' | 'extent') => block.lines.reduce((total, line) => total + line[key], 0);
	return {
		...block,
		rise: sum('extent') / sum('size') || 1,
		lines: block.lines.map(({ paragraph, start, end, hanging, ...line }) => {
			const { horizontalAlign: align, direction } = paragraph;
			const rtl = direction === 'rtl';
			// As Visio aligns them: a right-to-left line by all of it that fits, another by what shows.
			const width = rtl
				? Math.max(line.width, Math.min(line.width + hanging, end - start))
				: line.width;
			// A character wider than the line starts at its first edge, however it is aligned.
			const free = Math.max(0, end - start - width);
			const at = start + (align === 'center' ? free / 2 : align === 'right' ? free : 0);
			// A justified line without a space stays as it is.
			const filled =
				align === 'distributed' ||
				(align === 'justify' && !line.last && line.runs.some((run) => /\s/u.test(run.text)));
			const span = filled ? Math.max(0.001, end - start) : width;
			const left = rtl ? text.width - at - span : at;
			const anchor: PositionedLine['anchor'] =
				!rtl && align === 'center' ? 'middle' : !rtl && align === 'right' ? 'end' : 'start';
			return {
				runs: line.runs,
				trimmed: line.trimmed,
				width,
				span,
				top: line.top,
				height: line.height,
				x: left + { start: 0, middle: span / 2, end: span }[anchor],
				y: line.baseline,
				anchor,
				left: rtl ? text.width - end : start,
				availableWidth: Math.max(0.001, end - start),
				hanging: width - line.width,
				align,
				direction,
				last: line.last,
				...(line.afterBreak ? { afterBreak: true } : {}),
				tabs: {
					stops: line.tabs,
					origin: visioLineMargin(text.margins, rtl ? 'right' : 'left') - start,
					spacing: text.defaultTabStop ?? VISIO_DEFAULT_TAB_SPACING,
				},
				...(line.bullet ? { bullet: line.bullet } : {}),
			};
		}),
	};
}
