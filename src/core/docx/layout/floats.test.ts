import { describe, expect, it } from 'vitest';
import { createDocument, signedTwips, twips } from '../index';
import { layoutDocument } from './layout';
import { layoutDocumentIncremental } from './incremental-layout';
import { FLOAT_WRAP_NOTE } from './floats';
import type { LayoutDocumentInput, LayoutFloat, LayoutParagraph } from './input';
import type { TextMeasurer } from './measure';
import { at } from './test-helpers';
import { layoutDocumentModel } from './index';
import { pxToTwips } from './units';

const measurer: TextMeasurer = { widthOf: (text) => text.length * 10, lineHeightOf: () => 20 };
const picture = {
	partName: 'word/media/a.png',
	contentType: 'image/png',
	widthPx: 100,
	heightPx: 50,
};

function input(blocks: LayoutParagraph[]): LayoutDocumentInput {
	return {
		sections: [
			{
				page: {
					widthPx: 800,
					heightPx: 1000,
					marginTopPx: 100,
					marginRightPx: 100,
					marginBottomPx: 100,
					marginLeftPx: 100,
				},
				blocks,
			},
		],
	};
}

const anchoredIn = (id: string, float: Partial<LayoutFloat>, lines = 1): LayoutParagraph => ({
	kind: 'paragraph',
	id,
	runs: [{ text: Array.from({ length: lines }, () => 'x').join('\n') }],
	floats: [{ ...picture, ...float }],
});

describe('pictures in pagination', () => {
	it.each([
		[true, 254, 182],
		[false, 140, 120],
	])('positions a non-wrapping sibling beside its paragraph text (legacy %s)', (legacy, x, y) => {
		const data = input([
			{
				kind: 'paragraph',
				id: 'anchor',
				runs: [{ text: '' }],
				floats: [
					{ ...picture, wrap: 'none', offsetXPx: 40, offsetYPx: 20 },
					{
						...picture,
						wrap: 'square',
						widthPx: 600,
						heightPx: 60,
						effectExtentPx: { left: 0, top: 0, right: 0, bottom: 2 },
					},
					{
						...picture,
						wrap: 'square',
						offsetYPx: 60,
						wrapSidesPx: { left: 12, right: 14 },
					},
				],
			},
		]);
		if (legacy) at(data.sections, 0).nonWrappingFloatsFollowText = true;
		const floats = at(layoutDocument(data, measurer).pages, 0).floats ?? [];
		expect(at(floats, 0)).toMatchObject({ xPx: x, yPx: y });
		expect(at(floats, 1)).toMatchObject({ xPx: 100, yPx: 100 });
		expect(at(floats, 2)).toMatchObject({ xPx: 100, yPx: 160 });
	});

	it('gives a wide inline object its own page beside a page-spanning header graphic', () => {
		const body: LayoutParagraph = {
			kind: 'paragraph',
			id: 'body',
			runs: [{ text: 'Heading' }, { text: '', object: { ...picture, widthPx: 620, heightPx: 2 } }],
		};
		const data: LayoutDocumentInput = {
			...input([body, { kind: 'paragraph', id: 'after', runs: [{ text: 'After' }] }]),
			storyWrap: () => () => [
				{ xPx: 100, yPx: 0, widthPx: 50, heightPx: 1050, topAndBottom: false },
			],
		};
		const { pages } = layoutDocument(data, measurer);
		expect(pages.map((page) => page.columns[0]?.blocks.map((block) => block.blockId))).toEqual([
			['body'],
			['body'],
			['after'],
		]);
		const page = pages[1]?.columns[0]?.blocks[0];
		expect(page?.kind === 'paragraph' && page.lines[0]?.fragments[0]?.object).toMatchObject({
			widthPx: 620,
		});
	});

	it('gives inline pictures their width on the line and raises the line to their height', () => {
		const result = layoutDocument(
			input([
				{ kind: 'paragraph', id: 'p', runs: [{ text: 'ab ' }, { text: '', object: picture }] },
			]),
			measurer,
		);
		const lines = (
			at(at(at(result.pages, 0).columns, 0).blocks, 0) as {
				lines: {
					heightPx: number;
					fragments: { xPx: number; widthPx: number; object?: unknown }[];
				}[];
			}
		).lines;
		const line = at(lines, 0);
		const object = line.fragments.find((fragment) => fragment.object)!;
		expect(object).toMatchObject({ xPx: 30, widthPx: 100 });
		expect(line.heightPx).toBe(54);
	});

	it.each([
		{ object: picture, usePictureRunFontForLeading: true as const },
		{
			object: {
				...picture,
				chart: { label: 'Shape', shape: true as const },
				textBox: { blocks: [] },
			},
		},
	])('adds multiple spacing below a standalone inline drawing using the run font', (inputRun) => {
		const { object, usePictureRunFontForLeading } = inputRun;
		const result = layoutDocument(
			input([
				{
					kind: 'paragraph',
					id: 'p',
					...(usePictureRunFontForLeading ? { usePictureRunFontForLeading } : {}),
					lineSpacingTwips: signedTwips(360),
					runs: [{ text: '', object }],
				},
			]),
			measurer,
		);
		const block = result.pages[0]?.columns[0]?.blocks[0];
		expect(block?.kind === 'paragraph' && block.lines[0]).toMatchObject({
			heightPx: 60,
			baselinePx: 50,
			extraBelowPx: 10,
		});
	});

	it.each([
		[12, 58],
		[14, 58],
		[15, 66],
	])('uses the matching font for standalone picture leading in Word mode %i', (mode, height) => {
		const model = createDocument();
		model.compatibilityMode = mode;
		model.blocks = [
			{
				type: 'paragraph',
				id: 'picture',
				lineSpacingTwips: signedTwips(360),
				lineSpacingRule: 'auto',
				sourceParagraphPropertiesXml:
					'<w:pPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:rPr><w:sz w:val="24"/></w:rPr></w:pPr>',
				runs: [{ text: '', fontSize: 24, image: { relId: 'picture', ...picture } }],
			},
		];
		const result = layoutDocumentModel(model, { ...measurer, lineHeightOf: (font) => font.sizePx });
		const block = result.pages[0]?.columns[0]?.blocks[0];
		expect(block?.kind === 'paragraph' && block.lines[0]).toMatchObject({
			heightPx: height,
			baselinePx: 50,
		});
	});

	it('reserves an inline shape’s effect bounds without resizing the shape', () => {
		const result = layoutDocument(
			input([
				{
					kind: 'paragraph',
					id: 'p',
					runs: [
						{
							text: '',
							object: {
								...picture,
								inlineEffectExtentPx: { left: 4, top: 4, right: 3, bottom: 2 },
							},
						},
						{ text: 'next' },
					],
				},
			]),
			measurer,
		);
		const block = result.pages[0]?.columns[0]?.blocks[0];
		expect(block?.kind === 'paragraph' && block.lines[0]).toMatchObject({
			heightPx: 60,
			fragments: [
				{ topPx: 4, widthPx: 107, object: { widthPx: 100, heightPx: 50 } },
				{ text: 'next', xPx: 107 },
			],
		});
	});

	it('positions floats from their reference frame, alignment and offsets', () => {
		const result = layoutDocument(
			input([
				anchoredIn('a', {
					relativeFromH: 'page',
					alignH: 'right',
					relativeFromV: 'page',
					alignV: 'bottom',
				}),
				anchoredIn('b', {
					relativeFromH: 'margin',
					alignH: 'center',
					relativeFromV: 'margin',
					offsetYPx: 30,
				}),
				anchoredIn('c', { offsetXPx: 25, offsetYPx: 5, behindText: true }),
				anchoredIn('d', {
					relativeFromH: 'leftMargin',
					alignH: 'left',
					relativeFromV: 'topMargin',
					alignV: 'center',
				}),
			]),
			measurer,
		);
		expect(at(result.pages, 0).floats).toEqual([
			expect.objectContaining({ blockId: 'a', xPx: 700, yPx: 950 }),
			expect.objectContaining({ blockId: 'b', xPx: 350, yPx: 130 }),
			// Column-relative X and paragraph-relative Y (the third paragraph starts at 100 + 2 × 20).
			expect.objectContaining({ blockId: 'c', xPx: 125, yPx: 145, behindText: true }),
			expect.objectContaining({ blockId: 'd', xPx: 0, yPx: 25 }),
		]);
		expect(result.approximations).toContain(FLOAT_WRAP_NOTE);
	});

	it.each<{ placement: Partial<LayoutFloat>; xPx: number }>([
		{ placement: {}, xPx: 0 },
		{ placement: { widthPx: 800 }, xPx: 99.5 },
		{ placement: { relativeFromH: 'page', offsetXPx: 20 }, xPx: 20 },
		{ placement: { offsetXPx: -110 }, xPx: -10 },
		{ placement: { wrap: 'none' }, xPx: 99.5 },
	])('positions a wide picture with placement overrides $placement', ({ placement, xPx }) => {
		const float: Partial<LayoutFloat> = {
			widthPx: 860,
			relativeFromH: 'column',
			offsetXPx: -0.5,
			wrap: 'square',
			wrapText: 'bothSides',
			...placement,
		};
		const { pages } = layoutDocument(input([anchoredIn('wide', float)]), measurer);
		expect(pages[0]?.floats?.[0]).toMatchObject({ xPx, yPx: 100, widthPx: float.widthPx });
	});

	it('reports the frame origin and picture index so an offset can be recomputed', () => {
		const result = layoutDocument(
			input([
				{
					...anchoredIn('m', { relativeFromH: 'margin', relativeFromV: 'page', offsetXPx: 40 }),
					floats: [
						{ ...picture, index: 0, relativeFromH: 'margin', relativeFromV: 'page', offsetXPx: 40 },
						{ ...picture, index: 1, relativeFromH: 'page', relativeFromV: 'margin', offsetYPx: 7 },
					],
				},
			]),
			measurer,
		);
		const [first, second] = at(result.pages, 0).floats!;
		expect(first).toMatchObject({ index: 0, originXPx: 100, originYPx: 0, xPx: 140, yPx: 0 });
		expect(second).toMatchObject({ index: 1, originXPx: 0, originYPx: 100, xPx: 0, yPx: 107 });
		// A new position is the old origin plus the offset the move produces.
		expect(first!.xPx - first!.originXPx).toBe(40);
	});

	it.each([
		[1, [0, 700, 20, 720]],
		[2, [700, 0, 720, 20]],
	])('places facing-page drawings using the displayed page number %d', (number, positions) => {
		const data = input([
			anchoredIn('inside', { relativeFromH: 'page', alignH: 'inside' }),
			anchoredIn('outside', { relativeFromH: 'page', alignH: 'outside' }),
			anchoredIn('inside-margin', { relativeFromH: 'insideMargin', offsetXPx: 20 }),
			anchoredIn('outside-margin', { relativeFromH: 'outsideMargin', offsetXPx: 20 }),
		]);
		data.pageNumberValues = () => [number];
		const result = layoutDocument(data, measurer);
		expect(result.pages[0]?.floats?.map((float) => float.xPx)).toEqual(positions);
	});

	it('aligns a floating drawing by the outside edges of its effect bounds', () => {
		// Native Word aligns asymmetric effect extents with the frame edges.
		const effectExtentPx = { left: 10, top: 12, right: 3, bottom: 6 };
		const blocks = [
			anchoredIn('top-left', {
				relativeFromH: 'margin',
				alignH: 'left',
				relativeFromV: 'margin',
				alignV: 'top',
				effectExtentPx,
			}),
			anchoredIn('bottom-right', {
				relativeFromH: 'margin',
				alignH: 'right',
				relativeFromV: 'margin',
				alignV: 'bottom',
				effectExtentPx,
			}),
			anchoredIn('center', {
				relativeFromH: 'margin',
				alignH: 'center',
				relativeFromV: 'margin',
				alignV: 'center',
				effectExtentPx,
			}),
		];
		const result = layoutDocument(input(blocks), measurer);
		expect(result.pages[0]?.floats?.map(({ xPx, yPx }) => [xPx, yPx])).toEqual([
			[110, 112],
			[597, 844],
			[353.5, 478],
		]);
	});

	it('keeps the painted drawing of a floating shape that has no media part', () => {
		const chart = { svg: '<svg xmlns="http://www.w3.org/2000/svg"/>', label: 'Shape' };
		const result = layoutDocument(
			input([anchoredIn('shape', { partName: '', contentType: '', chart, offsetXPx: 10 })]),
			measurer,
		);
		expect(at(result.pages, 0).floats?.[0]).toMatchObject({ blockId: 'shape', chart });
	});

	it('places a float on the page where its paragraph starts', () => {
		const filler: LayoutParagraph = {
			kind: 'paragraph',
			id: 'f',
			runs: [{ text: Array(45).fill('x').join('\n') }],
		};
		const result = layoutDocument(input([filler, anchoredIn('late', { offsetYPx: 0 })]), measurer);
		expect(result.pages).toHaveLength(2);
		expect(at(result.pages, 0).floats).toBeUndefined();
		// Five filler lines carry over, so the anchor paragraph starts at 100 + 5 × 20.
		expect(at(result.pages, 1).floats?.[0]).toMatchObject({ blockId: 'late', yPx: 200 });
	});

	// Word 16 leaves what is anchored after a last page break on the break's page, unless the file
	// splits the break from its paragraph mark (compatibility modes before 15).
	it.each([
		{ finalPageBreak: undefined, expected: [[0, 1, 2]] },
		{ finalPageBreak: 'splitMark' as const, expected: [[0], [1, 2]] },
	])(
		'places text boxes after a last page break ($finalPageBreak)',
		({ finalPageBreak, expected }) => {
			const paragraph: LayoutParagraph = {
				kind: 'paragraph',
				id: 'anchors',
				...(finalPageBreak ? { finalPageBreak } : {}),
				runs: [
					{ text: '', sourceLength: 1 },
					{ text: '', breakAfter: 'page', sourceLength: 1 },
					{ text: '', sourceLength: 1 },
					{ text: '', sourceLength: 1 },
				],
				floats: [0, 2, 3].map((sourceOffset, index) => ({
					...picture,
					index,
					sourceOffset,
					relativeFromV: 'page',
					textBox: { blocks: [] },
				})),
			};
			const data = input([paragraph]);
			at(data.sections, 0).endsDocument = true;
			const { pages } = layoutDocument(data, measurer);
			expect(pages.map((page) => page.floats?.map((float) => float.index))).toEqual(expected);
		},
	);

	it('does not create a trailing page for a picture without text after the break', () => {
		const data = input([
			{
				kind: 'paragraph',
				id: 'last',
				runs: [
					{ text: 'Body', breakAfter: 'page' },
					{ text: '', sourceLength: 1 },
				],
				floats: [{ ...picture, sourceOffset: 5, relativeFromV: 'page' }],
			},
		]);
		at(data.sections, 0).endsDocument = true;
		const { pages } = layoutDocument(data, measurer);
		expect(pages).toHaveLength(1);
		expect(pages[0]?.floats).toHaveLength(1);
	});

	it('takes a picture past a split page break to the new page and wraps the next paragraph', () => {
		const data = input([
			{ kind: 'paragraph', id: 'before', runs: [{ text: Array(35).fill('Before').join('\n') }] },
			{
				kind: 'paragraph',
				id: 'anchor',
				finalPageBreak: 'splitMark',
				runs: [
					{ text: '', breakAfter: 'page', sourceLength: 1 },
					{ text: '', sourceLength: 1 },
				],
				floats: [
					{
						...picture,
						sourceOffset: 1,
						widthPx: 600,
						heightPx: 250,
						wrap: 'square',
						offsetYPx: -20,
					},
				],
			},
			{ kind: 'paragraph', id: 'after', runs: [{ text: 'After' }] },
		]);
		const { pages } = layoutDocument(data, measurer);
		expect(pages).toHaveLength(2);
		expect(pages[0]?.floats).toBeUndefined();
		const float = pages[1]?.floats?.[0];
		expect(float).toMatchObject({ blockId: 'anchor', yPx: 80 });
		const following = pages[1]?.columns[0]?.blocks.find((block) => block.blockId === 'after');
		expect(following?.yPx).toBeGreaterThanOrEqual(230);
	});

	it('moves a wrapping float and its anchor when it crosses the bottom margin in mode 15', () => {
		// 38 lines = 760px; content height is 800px (1000 - 100 - 100).
		// Text line (20px) fits on page 0 (760 + 20 = 780 <= 800),
		// but float (100px) crosses bottom margin (100 + 760 + 100 = 960 > 900).
		const filler: LayoutParagraph = {
			kind: 'paragraph',
			id: 'f',
			runs: [{ text: Array(38).fill('x').join('\n') }],
		};
		const data = input([filler, anchoredIn('chart', { heightPx: 100, wrap: 'square' })]);
		at(data.sections, 0).keepWrappingFloatsAboveBottomMargin = true;
		const result = layoutDocument(data, measurer);
		expect(result.pages).toHaveLength(2);
		expect(at(result.pages, 0).floats).toBeUndefined();
		// The anchor paragraph moved to page 1, so the float starts at page top margin (100px).
		expect(at(result.pages, 1).floats?.[0]).toMatchObject({ blockId: 'chart', yPx: 100 });
		const page0Ids = at(result.pages, 0).columns[0]!.blocks.map((b) => b.blockId);
		const page1Ids = at(result.pages, 1).columns[0]!.blocks.map((b) => b.blockId);
		expect(page0Ids).toEqual(['f']);
		expect(page1Ids).toEqual(['chart']);
	});

	it('keeps a top-and-bottom float with its anchor when only its offset crosses the margin', () => {
		const filler: LayoutParagraph = {
			kind: 'paragraph',
			id: 'filler',
			runs: [{ text: Array(30).fill('x').join('\n') }],
		};
		const chart = anchoredIn('chart', { heightPx: 100, offsetYPx: 240, wrap: 'topAndBottom' });
		const data = input([filler, chart]);
		at(data.sections, 0).keepWrappingFloatsAboveBottomMargin = true;
		const { pages } = layoutDocument(data, measurer);
		expect(pages).toHaveLength(1);
		expect(at(pages, 0).floats?.[0]).toMatchObject({ blockId: 'chart', yPx: 800 });
	});

	it.each([
		[100, 0],
		[160, 1],
	])('places an autofitted square-wrapped box %i px high on page index %i', (heightPx, page) => {
		const filler: LayoutParagraph = {
			kind: 'paragraph',
			id: 'filler',
			runs: [{ text: Array(38).fill('x').join('\n') }],
		};
		const box = anchoredIn('textbox', {
			heightPx,
			wrap: 'square',
			textBox: { blocks: [], autofit: 'shape' },
		});
		const data = input([filler, box]);
		at(data.sections, 0).keepWrappingFloatsAboveBottomMargin = true;
		const { pages } = layoutDocument(data, measurer);
		expect(pages).toHaveLength(page + 1);
		expect(pages[page]?.floats?.[0]?.blockId).toBe('textbox');
	});

	it.each([false, true])(
		'moves an oversized autofitted wrapping box (table: %s) to a fresh page without splitting it',
		(withTable) => {
			const filler: LayoutParagraph = {
				kind: 'paragraph',
				id: 'filler',
				runs: [{ text: 'Intro' }],
			};
			const box = anchoredIn('tall-textbox', {
				heightPx: 1200,
				wrap: 'square',
				textBox: { blocks: [], autofit: 'shape' },
				...(withTable
					? {
							textBoxLayout: {
								widthPx: 300,
								heightPx: 1200,
								frame: { xPx: 0, yPx: 0, widthPx: 300, heightPx: 1200 },
								blocks: [
									{
										kind: 'table',
										blockId: 't1',
										yPx: 0,
										heightPx: 1200,
										rows: [],
									},
								],
							},
						}
					: {}),
			});
			const data = input([filler, box]);
			at(data.sections, 0).keepWrappingFloatsAboveBottomMargin = true;
			const { pages } = layoutDocument(data, measurer);
			expect(pages).toHaveLength(2);
			expect(at(pages, 0).floats).toBeUndefined();
			expect(at(pages, 1).floats).toHaveLength(1);
			expect(at(pages, 1).floats?.[0]).toMatchObject({
				blockId: 'tall-textbox',
				yPx: 100,
				heightPx: 1200,
			});
		},
	);

	it('keeps an oversized autofitted wrapping box on its page before Word 2013 layout', () => {
		const filler: LayoutParagraph = { kind: 'paragraph', id: 'filler', runs: [{ text: 'Intro' }] };
		const box = anchoredIn('tall-textbox', {
			heightPx: 1200,
			wrap: 'square',
			textBox: { blocks: [], autofit: 'shape' },
		});
		const { pages } = layoutDocument(input([filler, box]), measurer);
		expect(pages).toHaveLength(1);
		expect(at(pages, 0).floats?.[0]?.blockId).toBe('tall-textbox');
	});

	it('keeps a wrapping float that reaches the paper edge in legacy layout', () => {
		const filler: LayoutParagraph = {
			kind: 'paragraph',
			id: 'f',
			runs: [{ text: Array(38).fill('x').join('\n') }],
		};
		const result = layoutDocument(
			input([filler, anchoredIn('picture', { heightPx: 140, wrap: 'square' })]),
			measurer,
		);
		expect(result.pages).toHaveLength(1);
		const page = at(result.pages, 0);
		const float = at(page.floats, 0);
		expect(float.yPx + float.heightPx).toBe(page.heightPx);
	});

	it('places an oversized float on an empty page without an infinite loop', () => {
		// Float height (1500px) is taller than the page (1000px).
		const result = layoutDocument(
			input([anchoredIn('huge', { heightPx: 1500, wrap: 'square' })]),
			measurer,
		);
		expect(result.pages).toHaveLength(1);
		// Before mode 15 Word moves it up to the top of the paper.
		expect(at(result.pages, 0).floats?.[0]).toMatchObject({ blockId: 'huge', yPx: 0 });
	});

	it.each([
		['paragraph', false],
		['paragraph', true],
		['line', false],
	] as const)(
		'keeps a non-wrapping %s float on page 2 when it extends past the paper (behind text: %s)',
		(relativeFromV, behindText) => {
			const filler: LayoutParagraph = {
				kind: 'paragraph',
				id: 'f',
				pageBreakBefore: true,
				runs: [{ text: Array(38).fill('x').join('\n') }],
			};
			const result = layoutDocument(
				input([
					{ kind: 'paragraph', id: 'preface', runs: [{ text: 'Preface' }] },
					filler,
					anchoredIn('picture', { heightPx: 200, relativeFromV, behindText, wrap: 'none' }),
				]),
				measurer,
			);
			expect(result.pages).toHaveLength(2);
			const page = at(result.pages, 1);
			const float = at(page.floats, 0);
			expect(float).toMatchObject({ blockId: 'picture', yPx: 860, heightPx: 200 });
			expect(float.yPx + float.heightPx).toBeGreaterThan(page.heightPx);
		},
	);

	it('keeps an oversized float beside the text before it, or moves it once in mode 15', () => {
		const filler: LayoutParagraph = {
			kind: 'paragraph',
			id: 'f',
			runs: [{ text: 'hello' }],
		};
		const data = input([filler, anchoredIn('huge', { heightPx: 1500, wrap: 'square' })]);
		const legacy = layoutDocument(data, measurer);
		expect(legacy.pages).toHaveLength(1);
		expect(at(legacy.pages, 0).floats?.[0]).toMatchObject({ blockId: 'huge', yPx: 0 });
		at(data.sections, 0).keepWrappingFloatsAboveBottomMargin = true;
		const result = layoutDocument(data, measurer);
		expect(result.pages).toHaveLength(2);
		expect(at(result.pages, 0).floats).toBeUndefined();
		expect(at(result.pages, 1).floats?.[0]).toMatchObject({ blockId: 'huge', yPx: 100 });
	});

	it('does not move paragraph if float is page- or margin-anchored even if bottom crosses margin', () => {
		const filler: LayoutParagraph = {
			kind: 'paragraph',
			id: 'f',
			runs: [{ text: Array(38).fill('x').join('\n') }],
		};
		const result = layoutDocument(
			input([
				filler,
				anchoredIn('page-float', {
					relativeFromV: 'page',
					heightPx: 100,
					offsetYPx: 920,
					wrap: 'square',
				}),
			]),
			measurer,
		);
		// Page-anchored float stays on page 0 with its paragraph because its vertical
		// position does not depend on paragraph placement.
		expect(result.pages).toHaveLength(1);
		expect(at(result.pages, 0).floats?.[0]).toMatchObject({ blockId: 'page-float', yPx: 920 });
	});
});

describe('text wrapping around floats', () => {
	it('keeps a continued paragraph below an object at the top of its new page', () => {
		const text = Array.from({ length: 44 }, (_, index) => `line ${index}`).join('\n');
		const result = layoutDocument(
			input([
				{ kind: 'paragraph', id: 'text', runs: [{ text }] },
				anchoredIn('box', {
					relativeFromH: 'margin',
					relativeFromV: 'margin',
					wrap: 'topAndBottom',
				}),
			]),
			measurer,
		);
		const secondPage = at(result.pages, 1);
		const continued = at(at(secondPage.columns, 0).blocks, 0);
		expect(continued.blockId).toBe('text');
		expect(secondPage.floats?.[0]).toMatchObject({ blockId: 'box', yPx: 100, heightPx: 50 });
		expect((continued as import('./result').LayoutParagraphBox).lines[0]).toMatchObject({
			sourceStart: text.indexOf('line 40'),
			yPx: 50,
		});
	});

	it('wraps a heading moved to the same page as a later margin-relative anchor', () => {
		const doc = input([
			{ kind: 'paragraph', id: 'first', runs: [{ text: 'First page' }] },
			{ kind: 'paragraph', id: 'heading', pageBreakBefore: true, runs: [{ text: 'Heading' }] },
			anchoredIn('box', {
				relativeFromH: 'margin',
				relativeFromV: 'margin',
				offsetYPx: 7.56,
				wrap: 'square',
				wrapText: 'bothSides',
			}),
		]);
		const result = layoutDocument(doc, measurer);
		const page = at(result.pages, 1);
		const heading = at(at(page.columns, 0).blocks, 0);
		expect(heading.blockId).toBe('heading');
		expect(page.floats?.[0]).toMatchObject({ blockId: 'box', xPx: 100, yPx: 107.56 });
		expect((heading as import('./result').LayoutParagraphBox).lines[0]?.fragments[0]?.xPx).toBe(
			112,
		);
	});

	const words = Array.from({ length: 120 }, () => 'word').join(' ');
	const lineRights = (result: ReturnType<typeof layoutDocument>) => {
		const block = at(at(at(result.pages, 0).columns, 0).blocks, 0) as {
			lines: { yPx: number; fragments: { xPx: number; widthPx: number }[] }[];
		};
		return block.lines.map((line) => ({
			y: line.yPx,
			right: Math.max(...line.fragments.map((f) => f.xPx + f.widthPx)),
			left: Math.min(...line.fragments.map((f) => f.xPx)),
		}));
	};

	it('narrows lines beside a square-wrapped picture to its wider side', () => {
		// A 100×50 picture at the right margin, 0–50px below the paragraph top.
		const paragraph = anchoredIn('p', {
			wrap: 'square',
			relativeFromH: 'margin',
			alignH: 'right',
			offsetYPx: 0,
		});
		paragraph.runs = [{ text: words }];
		const lines = lineRights(layoutDocument(input([paragraph]), measurer));
		// Beside the picture (lines at y 0 and 20, overlapping its 50px): text stops before 600 - 100 - 12.
		expect(at(lines, 0).right).toBeLessThanOrEqual(488);
		expect(at(lines, 2).right).toBeLessThanOrEqual(488);
		// Below it (y ≥ 50): full width again.
		expect(at(lines, 3).right).toBeGreaterThan(488);
	});

	it('puts text on the right when the picture sits at the left', () => {
		const paragraph = anchoredIn('p', {
			wrap: 'tight',
			relativeFromH: 'margin',
			alignH: 'left',
			offsetYPx: 0,
		});
		paragraph.runs = [{ text: words }];
		const lines = lineRights(layoutDocument(input([paragraph]), measurer));
		expect(at(lines, 0).left).toBeGreaterThanOrEqual(112);
		expect(at(lines, 3).left).toBe(0);
	});

	it('moves text below a top-and-bottom picture, pushing later paragraphs down', () => {
		const anchor = anchoredIn('a', {
			wrap: 'topAndBottom',
			relativeFromH: 'margin',
			alignH: 'center',
			offsetYPx: 0,
		});
		const after: LayoutParagraph = { kind: 'paragraph', id: 'b', runs: [{ text: 'next' }] };
		const result = layoutDocument(input([anchor, after]), measurer);
		const first = at(at(at(result.pages, 0).columns, 0).blocks, 0);
		const second = at(at(at(result.pages, 0).columns, 0).blocks, 1);
		// The anchor paragraph's only line starts below the 50px picture.
		expect((first as { lines: { yPx: number; gapBeforePx?: number }[] }).lines[0]).toMatchObject({
			yPx: 50,
			gapBeforePx: 50,
		});
		expect(second.yPx).toBe(70);
		expect(at(result.pages, 0).floats?.[0]).toMatchObject({ yPx: 100 });
	});

	it('preserves collapsed space before a heading pushed below a preceding picture (#817)', () => {
		const anchor = anchoredIn('anchor', {
			wrap: 'topAndBottom',
			relativeFromV: 'paragraph',
			offsetYPx: 75,
			heightPx: 80,
		});
		const spacer: LayoutParagraph = {
			kind: 'paragraph',
			id: 'spacer',
			runs: [{ text: '' }],
			spacingAfterTwips: twips(pxToTwips(12)),
		};
		const heading: LayoutParagraph = {
			kind: 'paragraph',
			id: 'heading',
			runs: [{ text: 'Heading' }],
			spacingBeforeTwips: twips(pxToTwips(40)),
		};
		const page = at(layoutDocument(input([anchor, spacer, heading]), measurer).pages, 0);
		const boxes = at(page.columns, 0).blocks;
		const float = at(page.floats, 0);
		const lineTop = (index: number) => {
			const box = at(boxes, index);
			if (box.kind !== 'paragraph') throw new Error('Expected a paragraph');
			return page.marginTopPx + box.yPx + at(box.lines, 0).yPx;
		};
		expect(lineTop(1) + 20).toBeLessThan(float.yPx);
		expect(lineTop(2)).toBe(float.yPx + float.heightPx + (40 - 12));
	});

	it.each([
		['an empty mark', false, '', true],
		['an empty mark', true, '', false],
		['a text line', false, 'Line', true],
		['a text line', true, 'Line', false],
	])(
		'fits %s above a top-and-bottom picture with its spacing after only (legacy %s)',
		(_kind, legacy, text, above) => {
			// 25 px between the anchor line and the picture: room for the 20 px line, not with 12 px after.
			const anchor = anchoredIn('anchor', {
				wrap: 'topAndBottom',
				relativeFromV: 'paragraph',
				offsetYPx: 45,
				heightPx: 80,
			});
			const spacer: LayoutParagraph = {
				kind: 'paragraph',
				id: 'spacer',
				runs: [{ text }],
				spacingAfterTwips: twips(pxToTwips(12)),
			};
			const data = input([anchor, spacer]);
			if (legacy) at(data.sections, 0).spacingAfterAboveTopAndBottom = true;
			const page = at(layoutDocument(data, measurer).pages, 0);
			const box = at(at(page.columns, 0).blocks, 1);
			if (box.kind !== 'paragraph') throw new Error('Expected a paragraph');
			const float = at(page.floats, 0);
			const top = page.marginTopPx + box.yPx + at(box.lines, 0).yPx;
			expect(top).toBe(above ? page.marginTopPx + 20 : float.yPx + float.heightPx);
		},
	);

	it.each([
		[0, 0, 0],
		[16, 0, 16],
		[16, 12, 4],
	])(
		'applies space before (%d px) after its own picture, collapsing %d px (#642)',
		(before, after, effective) => {
			const anchor = anchoredIn('anchor', { wrap: 'topAndBottom', relativeFromV: 'paragraph' });
			anchor.spacingBeforeTwips = twips(pxToTwips(before));
			const blocks: LayoutParagraph[] = after
				? [
						{
							kind: 'paragraph',
							id: 'above',
							spacingAfterTwips: twips(pxToTwips(after)),
							runs: [{ text: 'Above' }],
						},
						anchor,
					]
				: [anchor];
			const page = at(layoutDocument(input(blocks), measurer).pages, 0);
			const box = at(page.columns, 0).blocks.at(-1);
			const float = at(page.floats, 0);
			expect(float.yPx).toBe(page.marginTopPx + (after ? 20 + after : 0));
			if (box?.kind !== 'paragraph') throw new Error('Expected the anchor paragraph');
			expect(page.marginTopPx + box.yPx + at(box.lines, 0).yPx).toBe(
				float.yPx + float.heightPx + effective,
			);
		},
	);

	it.each([2, 3, 4, 12])(
		'wraps every anchor around its own picture in a chain of %d (#646)',
		(count) => {
			const blocks = Array.from({ length: count }, (_, i): LayoutParagraph[] => [
				anchoredIn(`anchor-${i}`, { wrap: 'topAndBottom', relativeFromV: 'paragraph' }),
				{ kind: 'paragraph', id: `plain-${i}`, runs: [{ text: 'Plain line' }] },
			]).flat();
			const { pages } = layoutDocument(input(blocks), measurer);
			expect(pages.flatMap((page) => page.floats ?? [])).toHaveLength(count);
			for (const page of pages) {
				const placed = at(page.columns, 0).blocks;
				for (const float of page.floats ?? []) {
					const box = placed.find((block) => block.blockId === float.blockId);
					if (box?.kind !== 'paragraph') throw new Error('Expected the anchor paragraph');
					expect(float.yPx).toBe(page.marginTopPx + box.yPx);
					expect(page.marginTopPx + box.yPx + at(box.lines, 0).yPx).toBe(
						float.yPx + float.heightPx,
					);
				}
			}
		},
	);

	it.each([
		['layoutDocument', (data: LayoutDocumentInput) => layoutDocument(data, measurer)],
		[
			'layoutDocumentIncremental',
			(data: LayoutDocumentInput) => layoutDocumentIncremental(data, measurer, {}),
		],
	] as const)(
		'%s keeps text below a box that pushes its anchor to the next page (#699)',
		(_, layout) => {
			// 29 lines fill 580 of the 800 px; the box fits below them, its paragraph's line does not.
			const filler = Array.from({ length: 29 }, (_, i): LayoutParagraph => ({
				kind: 'paragraph',
				id: `p${i}`,
				runs: [{ text: 'line' }],
			}));
			const anchor = anchoredIn('anchor', {
				wrap: 'topAndBottom',
				relativeFromV: 'paragraph',
				offsetYPx: 6,
				heightPx: 200,
				sourceOffset: 1,
			});
			const { pages } = layout(input([...filler, anchor]));
			const page = pages.find((item) => item.floats?.length);
			const float = at(page?.floats, 0);
			const box = page?.columns[0]?.blocks.find((block) => block.blockId === 'anchor');
			if (box?.kind !== 'paragraph') throw new Error('Expected the anchor on the float page');
			expect(page?.index).toBe(1);
			expect(page!.marginTopPx + box.yPx + at(box.lines, 0).yPx).toBeGreaterThanOrEqual(
				float.yPx + float.heightPx,
			);
		},
	);

	it('keeps a pre-mode-15 square float on the paper and its anchor on the page (#354)', () => {
		// Page height 1000 px, margins 100 px top/bottom -> body height 800 px (y = 100..900).
		// 40 filler lines (800 px) would fill body; 39 lines = 780 px, so anchor starts at y = 880 px.
		const filler = Array.from({ length: 39 }, (_, i): LayoutParagraph => ({
			kind: 'paragraph',
			id: `f${i}`,
			runs: [{ text: 'line' }],
		}));
		// A 140 px tall square float at y = 880 extends to 1020 px, past the paper edge at 1000 px.
		const withinTolerance = anchoredIn('within', {
			wrap: 'square',
			relativeFromV: 'paragraph',
			offsetYPx: 0,
			heightPx: 140,
			widthPx: 100,
		});
		const legacyData = input([...filler, withinTolerance]);
		const kept = layoutDocument(legacyData, measurer);
		expect(kept.pages).toHaveLength(1);
		expect(at(kept.pages, 0).floats?.[0]).toMatchObject({
			blockId: 'within',
			yPx: 860, // clamped upward to pageBottom (1000) - heightPx (140)
		});

		// Word 16 does the same however far the object passes the edge.
		const farPast = anchoredIn('far', {
			wrap: 'tight',
			relativeFromV: 'paragraph',
			offsetYPx: 0,
			heightPx: 400,
			widthPx: 100,
		});
		const far = layoutDocument(input([...filler, farPast]), measurer);
		expect(far.pages).toHaveLength(1);
		expect(at(far.pages, 0).floats?.[0]).toMatchObject({ blockId: 'far', yPx: 600 });
	});

	it('anchors a line-relative float to its pre-wrap line position instead of oscillating', () => {
		const para: LayoutParagraph = {
			kind: 'paragraph',
			id: 'line-rel',
			runs: [{ text: 'word '.repeat(30) }],
			floats: [
				{
					...picture,
					index: 0,
					wrap: 'square',
					wrapText: 'bothSides',
					relativeFromH: 'column',
					relativeFromV: 'line',
					offsetXPx: 0,
					offsetYPx: 0,
					widthPx: 200,
					heightPx: 40,
					sourceOffset: 5,
				},
			],
		};
		const { pages } = layoutDocument(input([para]), measurer);
		const float = at(pages, 0).floats?.[0];
		// Pre-wrap line 0 starts at marginTopPx = 100; the float stays anchored to y = 100.
		expect(float).toMatchObject({ blockId: 'line-rel', yPx: 100 });
	});
});
