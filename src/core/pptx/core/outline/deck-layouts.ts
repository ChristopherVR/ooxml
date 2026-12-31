/**
 * The layouts of a design, for `PresentationOptions.design`. Slides made from an outline put their
 * text in these placeholders, and a slide someone adds later gets the same grid and type sizes.
 *
 * @module outline/deck-layouts
 */
import type { PresentationDesignInput } from '../builders/sdk/types';
import {
	placeholderSpXml,
	type LayoutDefinition,
	type PlaceholderDefinition,
} from '../builders/sdk/layout-operations';
import { block, ink } from './deck-decor';
import type { DeckDesign, DecorShape, Frame, Stage } from './deck-design-types';
import {
	backgroundXml,
	decorXml,
	levelsXml,
	slideNumberXml,
	textXml,
	type TextLook,
} from './deck-design-xml';
import {
	half,
	BEFORE,
	BODY,
	figureFrames,
	GRID,
	QUOTE,
	SIZE,
	splitFrames,
	TITLE,
} from './deck-grid';

const slot = (
	type: string,
	idx: number,
	frame: Frame,
	name: string,
	text?: string,
): PlaceholderDefinition => ({ type, idx, ...frame, name, ...(text && { textXml: text }) });

const figureNames = ['Key Figure', 'Two Key Figures', 'Three Key Figures', 'Four Key Figures'];
export const figureLayout = (count: number): string => figureNames[count - 1]!;

function looksOf(design: DeckDesign) {
	const text = ink('tx1');
	const accent = ink('accent1');
	const body = (size: number): TextLook[] => [
		{ size, color: text, bullet: accent, indent: 28, before: BEFORE },
		{ size: 18, color: text, bullet: accent, indent: 56, hanging: 24, before: 6 },
		{ size: 18, color: design.muted, bullet: accent, indent: 80, hanging: 24, before: 6 },
		{ size: 18, color: design.muted, bullet: accent, indent: 104, hanging: 24, before: 6 },
		{ size: 18, color: design.muted, bullet: accent, indent: 128, hanging: 24, before: 6 },
	];
	const title: TextLook = {
		size: design.titleSize,
		color: text,
		bold: design.titleBold,
		heading: true,
		leading: 90,
	};
	return { text, accent, body, title };
}

const LEVELS = ['Click to edit text', 'Second level', 'Third level', 'Fourth level', 'Fifth level'];

export function deckDesignParts(design: DeckDesign): PresentationDesignInput {
	const { text, accent, body, title } = looksOf(design);
	const small: TextLook = { size: 12, color: design.muted };
	const footers = (color = design.muted): PlaceholderDefinition[] => [
		slot(
			'dt',
			10,
			{ x: 800, y: 664, width: 240, height: 24 },
			'Date',
			textXml([{ ...small, color, align: 'r' }], '', 'ctr'),
		),
		slot(
			'ftr',
			11,
			{ x: GRID.left, y: 664, width: 640, height: 24 },
			'Footer',
			textXml([{ ...small, color }], '', 'ctr'),
		),
		slot(
			'sldNum',
			12,
			{ x: 1104, y: 664, width: 96, height: 24 },
			'Slide Number',
			slideNumberXml({ ...small, color, align: 'r' }),
		),
	];
	const titleSlot = slot('title', 0, TITLE, 'Title', textXml([title], 'Click to edit title'));
	const content = (idx: number, frame: Frame, size: number, name = 'Content') =>
		slot('obj', idx, frame, `${name} ${idx}`, textXml(body(size), LEVELS));
	const line = (idx: number, frame: Frame, look: TextLook, prompt: string, anchor?: 'b' | 'ctr') =>
		slot('body', idx, frame, `Text ${idx}`, textXml([look], prompt, anchor));

	const stage = (
		name: string,
		type: string,
		from: Stage,
		size: number,
		detail: PlaceholderDefinition[],
		titleType = 'title',
	): LayoutDefinition => ({
		name,
		type,
		hideMasterShapes: true,
		backgroundXml: backgroundXml(from.background),
		shapesXml: decorXml(from.decor),
		placeholders: [
			slot(
				titleType,
				0,
				from.title,
				'Title',
				textXml([{ ...title, size, color: from.text }], 'Click to edit title', 'b'),
			),
			...detail,
			...footers(from.muted),
		],
	});
	const { cover, section, closing } = design;
	const split = splitFrames(design);
	const soft = ink('bg2');
	const panels = (frames: readonly Frame[]): DecorShape[] =>
		design.panel === 'card'
			? frames.map((f) => block(f.x, f.y, f.width, f.height, soft))
			: frames.filter((f) => f.x > GRID.left).map((f) => block(f.x, f.y, 2, f.height, design.rule));
	const columnsBehind = panels([
		{ x: GRID.left, y: GRID.top, width: half, height: GRID.height },
		{ x: GRID.left + half + GRID.gap, y: GRID.top, width: half, height: GRID.height },
	]);
	const asideBehind = panels([{ x: 840, y: GRID.top, width: 360, height: GRID.height }]);

	const figures = [1, 2, 3, 4].map((count): LayoutDefinition => {
		const frames = figureFrames(count);
		return {
			name: figureLayout(count),
			type: 'cust',
			shapesXml: decorXml(
				frames.slice(1).map(({ value }) => block(value.x - GRID.gap - 1, 232, 2, 288, design.rule)),
			),
			placeholders: [
				titleSlot,
				...frames.flatMap(({ value, caption }, i) => [
					line(
						31 + i,
						value,
						{ size: SIZE.figure[count]!, color: accent, bold: true, heading: true, leading: 90 },
						'00',
						'b',
					),
					slot(
						'body',
						21 + i,
						caption,
						`Label ${i + 1}`,
						textXml(
							[
								{ size: count === 1 ? 28 : SIZE.caption, color: text, bold: true },
								{ size: count === 1 ? 20 : SIZE.note, color: design.muted, before: 6 },
							],
							['What it measures', 'Context'],
						),
					),
				]),
				...footers(),
			],
		};
	});

	const layouts: LayoutDefinition[] = [
		stage(
			'Title Slide',
			'title',
			cover,
			SIZE.cover,
			[
				slot(
					'subTitle',
					1,
					cover.detail,
					'Subtitle',
					textXml([{ size: SIZE.detail, color: cover.muted }], 'Click to edit subtitle'),
				),
				slot(
					'body',
					13,
					{ x: GRID.left, y: 640, width: 640, height: 32 },
					'Author and date',
					textXml([{ size: SIZE.byline, color: cover.muted }], 'Author, date', 'ctr'),
				),
			],
			'ctrTitle',
		),
		{
			name: 'Title and Content',
			type: 'obj',
			placeholders: [titleSlot, content(1, BODY, SIZE.body), ...footers()],
		},
		stage('Section Header', 'secHead', section, SIZE.section, [
			slot(
				'body',
				1,
				section.detail,
				'Text 1',
				textXml([{ size: SIZE.detail, color: section.muted }], 'What this part covers'),
			),
		]),
		{
			name: 'Two Content',
			type: 'twoObj',
			placeholders: [
				titleSlot,
				content(1, { ...BODY, width: half }, SIZE.column),
				content(2, { ...BODY, x: GRID.left + half + GRID.gap, width: half }, SIZE.column),
				...footers(),
			],
		},
		{
			name: 'Comparison',
			type: 'twoTxTwoObj',
			shapesXml: decorXml(columnsBehind),
			placeholders: [
				titleSlot,
				...[0, 1].flatMap((i) => [
					line(
						1 + i * 2,
						split.headings[i]!,
						{ size: SIZE.heading, color: accent, bold: true, leading: 90 },
						'Heading',
						'b',
					),
					content(2 + i * 2, split.columns[i]!, SIZE.column),
				]),
				...footers(),
			],
		},
		{ name: 'Title Only', type: 'titleOnly', placeholders: [titleSlot, ...footers()] },
		{ name: 'Blank', type: 'blank', placeholders: footers() },
		{
			name: 'Content with Caption',
			type: 'objTx',
			shapesXml: decorXml(asideBehind),
			placeholders: [
				titleSlot,
				content(1, split.visual, SIZE.column),
				slot(
					'body',
					2,
					split.aside,
					'Takeaways',
					textXml(body(SIZE.takeaway), LEVELS.slice(0, 2), 'ctr'),
				),
				...footers(),
			],
		},
		{
			name: 'Quote',
			type: 'cust',
			shapesXml: decorXml([block(144, 208, 8, 368, accent)]),
			placeholders: [
				titleSlot,
				line(
					1,
					QUOTE.text,
					{ size: SIZE.quote, color: text, heading: true, leading: 110 },
					'Quote',
					'ctr',
				),
				line(2, QUOTE.source, { size: SIZE.source, color: design.muted }, 'Name, role'),
				...footers(),
			],
		},
		...figures,
		stage('Closing', 'cust', closing, SIZE.section, [
			slot(
				'body',
				1,
				{ ...closing.detail, height: 360 },
				'Text 1',
				textXml(
					[
						{ size: SIZE.detail, color: closing.text },
						{ size: 20, color: closing.text, bullet: closing.text, indent: 28, before: 12 },
					],
					['Thank you', 'Next step'],
				),
			),
			slot(
				'body',
				13,
				{ x: GRID.left, y: 640, width: 640, height: 32 },
				'Contact',
				textXml([{ size: SIZE.byline, color: closing.muted }], 'Contact', 'ctr'),
			),
		]),
	];

	const masterShapes = [
		slot('title', 0, TITLE, 'Title', textXml([title], 'Click to edit title')),
		slot('body', 1, BODY, 'Text', textXml(body(SIZE.body), LEVELS)),
		...footers(),
	]
		.map((shape, i) => {
			const { idx, ...own } = shape;
			// PowerPoint numbers the master's body 1 and gives its title no index.
			return placeholderSpXml(idx ? { ...own, idx: own.type === 'body' ? 1 : i } : own, i + 2);
		})
		.join('');
	return {
		layouts,
		masterXml: (layoutRefs) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>${decorXml(design.content)}${masterShapes}</p:spTree></p:cSld><p:clrMap ${design.dark ? 'bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2"' : 'bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2"'} accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst>
${layoutRefs}
</p:sldLayoutIdLst><p:txStyles><p:titleStyle>${levelsXml([title])}</p:titleStyle><p:bodyStyle>${levelsXml(body(SIZE.body))}</p:bodyStyle><p:otherStyle>${levelsXml([{ size: 18, color: text }])}</p:otherStyle></p:txStyles></p:sldMaster>`,
	};
}
