/**
 * Fills the layouts of a design with the content of planned slides. Text goes into the layout's
 * placeholders and takes its look from them. Only a size that had to give way to long text is
 * written on the slide.
 *
 * @module outline/slides
 */
import type { SlideBuilder } from '../builders/sdk/SlideBuilder';
import type { TextSegmentInput } from '../builders/sdk/types';
import { addOutlineChart } from './chart';
import type { DeckDesign } from './deck-design-types';
import { BEFORE, BODY, figureFrames, QUOTE, SIZE, splitFrames, TITLE } from './deck-grid';
import { figureLayout } from './deck-layouts';
import { fitSize, PX_PER_PT, stepsDown, textWidth, type TextBlock } from './fit';
import type { PlannedSlide } from './plan';
import { addSteps } from './process';
import { addTable } from './table';

type Line = TextBlock & { level?: number };

export const LAYOUT_NAMES = {
	cover: 'Title Slide',
	section: 'Section Header',
	bullets: 'Title and Content',
	comparison: 'Comparison',
	figures: '',
	quote: 'Quote',
	chart: 'Title and Content',
	table: 'Title and Content',
	process: 'Title Only',
	closing: 'Closing',
} as const;

/** The layout a planned slide is made from. */
export function layoutName({ layout, content }: PlannedSlide): string {
	if (layout === 'figures') return figureLayout(content.figures?.length ?? 1);
	if ((layout === 'chart' || layout === 'table') && content.bullets?.length)
		return 'Content with Caption';
	return LAYOUT_NAMES[layout];
}

/** Paragraphs for a placeholder. `usual` holds the sizes its levels have already, points. */
function paragraphs(lines: readonly Line[], usual: readonly number[]): TextSegmentInput[] {
	return lines.flatMap(({ text, size, level = 0 }, i) => [
		...(i ? [{ text: '\n' }] : []),
		{
			text: text.replace(/[\r\n]+/gu, ' '),
			...(level && { level }),
			...(size !== usual[level] && { style: { fontSize: size * PX_PER_PT } }),
		},
	]);
}

const tooLong = (what: string, where: string, text: string) =>
	new Error(`${what} on ${where} is too long. Shorten "${text.slice(0, 40)}"`);

/** Puts one text into a placeholder at the largest of `sizes` that fits. */
function addLine(
	builder: SlideBuilder,
	slot: { type: 'title' | 'ctrTitle' | 'subTitle' | 'body'; idx: number },
	text: string,
	frame: { width: number; height: number },
	sizes: readonly number[],
	look: { bold?: boolean; leading?: number },
	what: string,
	where: string,
	longest = text,
): void {
	const size = fitSize(sizes, frame, (points) => [{ text: longest, size: points, ...look }]);
	if (!size) throw tooLong(what, where, text);
	builder.addPlaceholder(slot.type, paragraphs([{ text, size }], [sizes[0]!]), { idx: slot.idx });
}

function addList(
	builder: SlideBuilder,
	idx: number,
	bullets: readonly string[],
	size: number,
	usual: number,
) {
	const lines = bullets.map((text) => ({ text, size }));
	builder.addPlaceholder('body', paragraphs(lines, [usual]), { idx });
}

function addStage(builder: SlideBuilder, slide: PlannedSlide, design: DeckDesign, where: string) {
	const { layout, content } = slide;
	const stage = design[layout as 'cover' | 'section' | 'closing'];
	const cover = layout === 'cover';
	addLine(
		builder,
		{ type: cover ? 'ctrTitle' : 'title', idx: 0 },
		content.title,
		stage.title,
		stepsDown(cover ? SIZE.cover : SIZE.section, 24),
		{ bold: design.titleBold, leading: 90 },
		'The title',
		where,
	);
	const { subtitle, byline, bullets = [] } = content;
	if (layout === 'closing' && (subtitle || bullets.length)) {
		const lines = (size: number): Line[] => [
			...(subtitle ? [{ text: subtitle, size: Math.min(SIZE.detail, size + 2) }] : []),
			...bullets.map((text) => ({ text, size, level: 1, before: 12, indent: 28 })),
		];
		const size = fitSize([20, 18], { ...stage.detail, height: 360 }, lines);
		if (!size) throw tooLong('The text', where, subtitle ?? bullets[0]!);
		builder.addPlaceholder('body', paragraphs(lines(size), [SIZE.detail, 20]), { idx: 1 });
	} else if (subtitle)
		addLine(
			builder,
			{ type: cover ? 'subTitle' : 'body', idx: 1 },
			subtitle,
			stage.detail,
			stepsDown(SIZE.detail, 16),
			{},
			'The subtitle',
			where,
		);
	if (byline && layout !== 'section')
		addLine(
			builder,
			{ type: 'body', idx: 13 },
			byline,
			{ width: 640, height: 32 },
			[SIZE.byline, 14, 12],
			{},
			'The byline',
			where,
		);
}

function addComparison(
	builder: SlideBuilder,
	slide: PlannedSlide,
	design: DeckDesign,
	where: string,
) {
	const frames = splitFrames(design);
	const columns = slide.content.columns!;
	const size = [SIZE.column, 18].find((points) =>
		columns.every(({ bullets }, i) =>
			fitSize([points], frames.columns[i]!, (p) =>
				bullets.map((text) => ({ text, size: p, before: BEFORE, indent: 28 })),
			),
		),
	);
	if (!size)
		throw new Error(`The columns on ${where} are too long. Use fewer or shorter points in each`);
	for (const [i, { heading, bullets }] of columns.entries()) {
		addLine(
			builder,
			{ type: 'body', idx: 1 + i * 2 },
			heading,
			frames.headings[i]!,
			stepsDown(SIZE.heading, 18),
			{ bold: true, leading: 90 },
			'The heading',
			where,
		);
		addList(builder, 2 + i * 2, bullets, size, SIZE.column);
	}
}

/** Figures of a bold serif are up to this much wider than the estimate, which suits sentences. */
const WIDE_DIGITS = 1.12;

function addFigures(builder: SlideBuilder, slide: PlannedSlide, where: string) {
	const figures = slide.content.figures!;
	const frames = figureFrames(figures.length);
	const usual = SIZE.figure[figures.length]!;
	const { width, height } = frames[0]!.value;
	const size = stepsDown(usual, 28).find((points) =>
		figures.every(
			({ value }) =>
				textWidth(value, points, true) * WIDE_DIGITS <= width && points * PX_PER_PT * 1.1 <= height,
		),
	);
	if (!size)
		throw new Error(
			`A key figure on ${where} is too long. Round it, such as $4.2M, and put words in its label`,
		);
	const one = figures.length === 1;
	const levels = one ? [28, 20] : [SIZE.caption, SIZE.note];
	const lines = ({ label, detail }: (typeof figures)[number], step: number): Line[] => [
		{ text: label, size: levels[0]! - step, bold: true },
		...(detail
			? [{ text: detail, size: Math.max(14, levels[1]! - step), level: 1, before: 6 }]
			: []),
	];
	const step = [0, 2, 4].find((less) =>
		figures.every(
			(figure, i) => fitSize([less], frames[i]!.caption, (by) => lines(figure, by)) !== undefined,
		),
	);
	if (step === undefined)
		throw new Error(`The text under the key figures on ${where} is too long. Shorten it`);
	for (const [i, figure] of figures.entries()) {
		builder.addPlaceholder('body', paragraphs([{ text: figure.value, size }], [usual]), {
			idx: 31 + i,
		});
		builder.addPlaceholder('body', paragraphs(lines(figure, step), levels), { idx: 21 + i });
	}
}

function addQuote(builder: SlideBuilder, slide: PlannedSlide, where: string) {
	const { text, attribution } = slide.content.quote!;
	// Marks belong to the text, but only once.
	const quoted = `\u201C${text.trim().replace(/^["\u201C\u201D]+|["\u201C\u201D]+$/gu, '')}\u201D`;
	addLine(
		builder,
		{ type: 'body', idx: 1 },
		quoted,
		QUOTE.text,
		stepsDown(SIZE.quote, 20),
		{ leading: 110 },
		'The quote',
		where,
	);
	if (attribution)
		addLine(
			builder,
			{ type: 'body', idx: 2 },
			attribution,
			QUOTE.source,
			[SIZE.source, 16],
			{},
			'The attribution',
			where,
		);
}

/** Adds everything a planned slide shows to a slide made from `layoutName(slide)`. */
export function fillSlide(builder: SlideBuilder, slide: PlannedSlide, design: DeckDesign): void {
	const { layout, content } = slide;
	const where = `slide ${slide.source + 1}`;
	if (layout === 'cover' || layout === 'section' || layout === 'closing') {
		addStage(builder, slide, design, where);
		return;
	}
	addLine(
		builder,
		{ type: 'title', idx: 0 },
		content.title,
		TITLE,
		stepsDown(design.titleSize, 20),
		{ bold: design.titleBold, leading: 90 },
		'The title',
		where,
		slide.longestTitle,
	);
	const { bullets = [] } = content;
	const beside = bullets.length > 0 && (layout === 'chart' || layout === 'table');
	const frame = beside ? splitFrames(design).visual : BODY;
	if (layout === 'chart') addOutlineChart(builder, content.chart!, design, frame, content.title);
	else if (layout === 'table')
		addTable(
			builder,
			slide.table!,
			design,
			{ ...frame, width: slide.table!.columnWidths.reduce((a, b) => a + b, 0) },
			content.title,
		);
	else if (layout === 'comparison') addComparison(builder, slide, design, where);
	else if (layout === 'figures') addFigures(builder, slide, where);
	else if (layout === 'quote') addQuote(builder, slide, where);
	else if (layout === 'process') addSteps(builder, content.steps!, design, where);
	if (beside) addList(builder, 2, bullets, slide.listSize ?? SIZE.takeaway, SIZE.takeaway);
	else if (bullets.length) addList(builder, 1, bullets, slide.listSize ?? SIZE.body, SIZE.body);
	builder.addPlaceholder(
		'sldNum',
		[{ text: String(builder.build().slideNumber), field: 'slidenum' }],
		{ idx: 12 },
	);
}
