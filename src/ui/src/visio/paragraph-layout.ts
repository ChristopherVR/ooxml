import {
	layoutVisioText,
	type VisioParagraph,
	type VisioTabStop,
	type VisioText,
	type VisioTextBlock,
	type VisioTextRun,
} from 'ooxml-core/visio';
import {
	measureBrowserText,
	createTextLayoutBudget,
	TextLayoutBudgetError,
	type TextLayoutBudget,
	type MeasureText,
} from './text-layout';
export interface PositionedLine {
	runs: VisioTextRun[];
	/** Up to the last visible character: the spaces that hang at the end do not count. */
	width: number;
	/** The line's box, `y` being its baseline. */
	top: number;
	height: number;
	x: number;
	y: number;
	availableWidth: number;
	align: VisioParagraph['horizontalAlign'];
	direction: 'ltr' | 'rtl';
	last: boolean;
	bullet?: NonNullable<VisioParagraph['bullet']> & { x: number };
	/** The paragraph's tab stops and the edge their positions are measured from. */
	tabs?: { stops: VisioTabStop[]; origin: number };
}
export interface ParagraphLayout extends Omit<VisioTextBlock, 'lines'> {
	lines: PositionedLine[];
}
/** The runs without the spaces at their end, which would move an aligned line off its edge. */
function withoutHanging(runs: VisioTextRun[]): VisioTextRun[] {
	const kept = [...runs];
	for (let last = kept.pop(); last; last = kept.pop()) {
		const text = last.text.replace(/[ \u2002\u2003]+$/, '');
		if (text) return [...kept, { ...last, text }];
	}
	return kept;
}
/** The lines of a text block as `layoutVisioText` breaks and places them, within a work budget. */
export function layoutParagraphs(
	text: VisioText,
	measure: MeasureText = measureBrowserText,
	budget: TextLayoutBudget = createTextLayoutBudget(),
): ParagraphLayout {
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
		line: () => scope.reserveLine(),
		fragment: () => scope.reserveFragment(),
	});
	return {
		...block,
		lines: block.lines.map(({ paragraph, index, left, right, ...line }) => {
			const align = paragraph.horizontalAlign;
			// A character wider than the line starts at its left edge, however it is aligned.
			const end = left + Math.max(right - left, line.width);
			return {
				runs: align === 'left' ? line.runs : withoutHanging(line.runs),
				width: line.width,
				top: line.top,
				height: line.height,
				x: align === 'center' ? (left + end) / 2 : align === 'right' ? end : left,
				y: line.baseline,
				availableWidth: Math.max(0.001, right - left),
				align,
				direction: paragraph.direction,
				last: line.last,
				tabs: { stops: paragraph.tabs ?? [], origin: text.margins.left },
				...(index === 0 && paragraph.bullet
					? {
							bullet: {
								...paragraph.bullet,
								x: text.margins.left + paragraph.indentLeft - paragraph.bullet.offset,
							},
						}
					: {}),
			};
		}),
	};
}
