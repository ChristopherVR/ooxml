import { readFile } from 'node:fs/promises';
import { describe, expect, it } from 'vitest';
import { createDocument, loadDocx, sectionsOf, type DocumentModel } from '../index';
import { createFakeMeasurer, type TextMeasurer } from './measure';
import { layoutDocumentModel } from './layout';
import { layoutSections } from './page-flow';
import type { LayoutPageGeometry, LayoutParagraph } from './input';
import { twips } from '../units';

const fixture = (name: string) =>
	new URL(`./fixtures/continuous-sections/${name}`, import.meta.url);
const page: LayoutPageGeometry = {
	widthPx: 200,
	heightPx: 100,
	marginTopPx: 0,
	marginBottomPx: 0,
	marginLeftPx: 0,
	marginRightPx: 0,
};
const measurer: TextMeasurer = { widthOf: (text) => text.length * 5, lineHeightOf: () => 20 };
const paragraph = (id: string, lines = 1): LayoutParagraph => ({
	kind: 'paragraph',
	id,
	runs: [{ text: Array.from({ length: lines }, () => 'line').join('\n') }],
});

describe('native Word page section references', () => {
	it.each([
		['nextPage', 2, 3],
		['evenPage', 2, 4],
		['oddPage', 3, 3],
	] as const)(
		'shares a terminal manual break with a %s section boundary',
		(type, expected, withText) => {
			const model = createDocument();
			model.blocks = [
				{ type: 'paragraph', id: 'before', runs: [{ text: 'Before section boundary' }] },
				{ type: 'paragraph', id: 'marker', runs: [{ text: '', break: 'page' }] },
				{ type: 'paragraph', id: 'after', runs: [{ text: 'After section boundary' }] },
			];
			const defaults = sectionsOf(model)[0]!;
			model.sections = [
				{ ...defaults, endsAtBlockId: 'marker' },
				{ ...defaults, endsAtBlockId: 'after', type },
			];
			const { pages } = layoutDocumentModel(model, measurer);
			expect(pages).toHaveLength(expected);
			expect(pages.at(-1)?.columns[0]?.blocks[0]?.blockId).toBe('after');
			model.blocks[1] = {
				type: 'paragraph',
				id: 'marker',
				runs: [{ text: '', break: 'page' }, { text: 'Text after manual break' }],
			};
			expect(layoutDocumentModel(model, measurer).pages).toHaveLength(withText);
		},
	);
});

describe('native Word continuous section references', () => {
	it.each([
		'same',
		'left-margin',
		'top-margin',
		'columns',
		'page-size',
		'orientation',
		'balanced-columns',
		'balanced-odd',
		'balanced-overflow',
		'balanced-keep',
		'balanced-unequal',
		'balanced-unequal-odd',
		'balanced-unequal-overflow',
		'balanced-unequal-reverse',
	])('matches paragraph page and origin in the %s reference', async (name) => {
		const evidence = JSON.parse(await readFile(fixture('evidence.json'), 'utf8')) as {
			cases: {
				name: string;
				pages: number;
				positions: { text: string; page: number; xPt: number; yPt: number }[];
			}[];
		};
		const reference = evidence.cases.find((entry) => entry.name === name)!;
		const loaded = await loadDocx(new Uint8Array(await readFile(fixture(`${name}.docx`))));
		const result = layoutDocumentModel(loaded.model, createFakeMeasurer());
		expect(result.pages).toHaveLength(reference.pages);
		for (const position of reference.positions.filter((entry) => entry.text)) {
			const source = loaded.model.blocks.find(
				(block) =>
					block.type === 'paragraph' &&
					block.runs.map((run) => run.text).join('') === position.text,
			)!;
			const placements = result.pages.flatMap((sheet) =>
				sheet.columns.flatMap((column) =>
					column.blocks
						.filter((block) => block.blockId === source.id)
						.map((block) => ({
							page: sheet.index + 1,
							xPt: (sheet.marginLeftPx + column.xPx) * 0.75,
							yPt: (sheet.marginTopPx + block.yPx) * 0.75,
						})),
				),
			);
			expect(placements).toEqual([{ page: position.page, xPt: position.xPt, yPt: position.yPt }]);
		}
		expect(result.approximations).not.toContain(
			'Continuous section breaks are rendered as page breaks; changing page size, margins or column count without starting a new page is not modeled.',
		);
	});
});

describe('continuous section flow', () => {
	it('keeps the line of an empty section between a page break and a continuous section', () => {
		const model: DocumentModel = {
			warnings: [],
			page: {
				width: page.widthPx,
				height: page.heightPx,
				marginLeft: 0,
				marginRight: 0,
				marginTop: 0,
				marginBottom: 0,
			},
			blocks: [
				{ type: 'paragraph', id: 'first', runs: [{ text: 'Page one' }] },
				{ type: 'paragraph', id: 'mark', runs: [{ text: '' }] },
				{ type: 'paragraph', id: 'body', runs: [{ text: 'Page two' }] },
			],
		};
		const section = sectionsOf(model)[0]!;
		model.sections = [
			{ ...section, endsAtBlockId: 'first' },
			{ ...section, type: 'nextPage', endsAtBlockId: 'mark' },
			{ ...section, type: 'continuous' },
		];
		const { pages } = layoutDocumentModel(model, measurer);
		expect(pages).toHaveLength(2);
		expect(pages[1]?.columns.flatMap((column) => column.blocks)).toMatchObject([
			{ blockId: 'mark', yPx: 0, heightPx: 20 },
			{ blockId: 'body', yPx: 20 },
		]);
	});

	it('keeps the line of an empty section between two continuous breaks, not of a closing mark', () => {
		// Word 16: "Line one", an empty paragraph ending its section, an empty paragraph that is a
		// continuous section of its own, then "Line two" in the next continuous section. Only the
		// second empty paragraph adds a line.
		const model: DocumentModel = {
			warnings: [],
			page: {
				width: page.widthPx,
				height: page.heightPx,
				marginLeft: 0,
				marginRight: 0,
				marginTop: 0,
				marginBottom: 0,
			},
			blocks: [
				{ type: 'paragraph', id: 'first', runs: [{ text: 'Line one' }] },
				{ type: 'paragraph', id: 'closing', runs: [{ text: '' }] },
				{ type: 'paragraph', id: 'alone', runs: [{ text: '' }] },
				{ type: 'paragraph', id: 'body', runs: [{ text: 'Line two' }] },
			],
		};
		const section = sectionsOf(model)[0]!;
		model.sections = [
			{ ...section, endsAtBlockId: 'closing' },
			{ ...section, type: 'continuous', endsAtBlockId: 'alone' },
			{ ...section, type: 'continuous' },
		];
		const { pages } = layoutDocumentModel(model, measurer);
		expect(pages).toHaveLength(1);
		expect(pages[0]?.columns.flatMap((column) => column.blocks)).toMatchObject([
			{ blockId: 'first', yPx: 0 },
			{ blockId: 'alone', yPx: 20, heightPx: 20 },
			{ blockId: 'body', yPx: 40 },
		]);
	});

	it('justifies the last line at a legacy section break if expansion is enabled', () => {
		const model: DocumentModel = {
			warnings: [],
			page: {
				width: 200,
				height: 100,
				marginLeft: 0,
				marginRight: 0,
				marginTop: 0,
				marginBottom: 0,
			},
			blocks: [
				{ type: 'paragraph', id: 'p1', align: 'justify', runs: [{ text: 'Final words' }] },
				{ type: 'paragraph', id: 'p2', align: 'justify', runs: [{ text: 'Next paragraph' }] },
			],
		};
		const section = sectionsOf(model)[0]!;
		model.sections = [{ ...section, endsAtBlockId: 'p1' }, section];
		const endX = (options: Partial<DocumentModel>) => {
			const { pages } = layoutDocumentModel({ ...model, ...options }, measurer);
			const block = pages[0]?.columns[0]?.blocks[0];
			const last = block?.kind === 'paragraph' && block.lines[0]?.fragments.at(-1);
			if (!last) throw new Error('Expected section text');
			return last.xPx + last.widthPx;
		};
		expect(endX({ compatibilityMode: 14 })).toBe(200);
		expect(endX({ compatibilityMode: 15 })).toBe(55);
		expect(endX({ compatibilityMode: 14, doNotExpandShiftReturn: true })).toBe(55);
	});

	it('balances double-spaced paragraphs before the next continuous section', () => {
		const sheet = { ...page, heightPx: 480 };
		const blocks = Array.from({ length: 10 }, (_, i) => ({
			...paragraph(`field-${i + 1}`),
			lineSpacingTwips: twips(480),
		}));
		const { pages } = layoutSections(
			{
				sections: [
					{ page: sheet, blocks: [paragraph('before')] },
					{ page: sheet, break: 'continuous', columns: { count: 2, gapPx: 10 }, blocks },
					{ page: sheet, break: 'continuous', blocks: [paragraph('after')] },
				],
			},
			measurer,
		);
		expect(pages).toHaveLength(1);
		expect(pages[0]?.columns.map((column) => column.blocks.map((box) => box.blockId))).toEqual([
			['before'],
			['field-1', 'field-2', 'field-3', 'field-4', 'field-5'],
			['field-6', 'field-7', 'field-8', 'field-9', 'field-10'],
			['after'],
		]);
		expect(pages[0]?.columns[3]?.startYPx).toBe(220);
	});

	it('keeps the continued columns above the physical page footer', () => {
		const result = layoutSections(
			{
				storyMargins: (pages) => {
					const footerInsetPx = pages.length === 1 ? 40 : 0;
					return { marginTopPx: 0, marginBottomPx: footerInsetPx, footerInsetPx };
				},
				sections: [
					{ page, blocks: [paragraph('before')] },
					{ page, break: 'continuous', blocks: [paragraph('after', 6)] },
				],
			},
			measurer,
		);
		const continued = result.pages[0]?.columns[1]?.blocks[0];
		expect(continued).toMatchObject({ blockId: 'after', yPx: 20, heightPx: 40 });
		expect(result.pages[1]?.columns[0]?.blocks[0]).toMatchObject({
			blockId: 'after',
			heightPx: 80,
		});
	});

	it('balances continuous body bands above the original physical page footnotes', () => {
		const withNote = (id: string): LayoutParagraph => ({
			...paragraph(id),
			footnotes: [{ id, paragraphs: [paragraph(`note-${id}`)] }],
		});
		const sheet = { ...page, heightPx: 240 };
		const result = layoutSections(
			{
				sections: [
					{
						page: sheet,
						modernFootnoteSeparator: true,
						columns: { count: 2, gapPx: 10 },
						blocks: ['a', 'b', 'c', 'd'].map(withNote),
					},
					{
						page: sheet,
						modernFootnoteSeparator: true,
						break: 'continuous',
						blocks: [withNote('e'), { ...withNote('f'), pageBreakBefore: true }],
					},
				],
			},
			measurer,
		);
		expect(result.pages).toHaveLength(2);
		const [first, second] = result.pages;
		expect(first?.columns.map((column) => column.blocks.map((box) => box.blockId))).toEqual([
			['a', 'b'],
			['c', 'd'],
			['e'],
		]);
		expect(first?.columns[2]?.startYPx).toBe(40);
		expect(first?.footnotes?.map(({ id, widthPx }) => [id, widthPx])).toEqual(
			['a', 'b', 'c', 'd', 'e'].map((id) => [id, 95]),
		);
		expect(second?.footnotes?.map(({ id, widthPx }) => [id, widthPx])).toEqual([['f', 200]]);
	});

	it('keeps a whole paragraph together while balancing columns', () => {
		const result = layoutSections(
			{
				sections: [
					{
						page,
						columns: { count: 2, gapPx: 10 },
						blocks: [{ ...paragraph('whole', 3), keepLines: true }, paragraph('tail')],
					},
					{ page, break: 'continuous', blocks: [paragraph('after')] },
				],
			},
			measurer,
		);
		expect(result.pages).toHaveLength(1);
		const boxes = result.pages[0]!.columns.flatMap((column) => column.blocks);
		expect(boxes.filter((box) => box.blockId === 'whole')).toHaveLength(1);
		expect(boxes.find((box) => box.blockId === 'after')!.yPx).toBe(60);
		expect(result.approximations).toEqual([]);
	});
	it('continues into new columns at the section band top and uses new margins on overflow', () => {
		const result = layoutSections(
			{
				sections: [
					{ page, blocks: [paragraph('before')] },
					{
						page: { ...page, marginTopPx: 10, marginLeftPx: 10 },
						break: 'continuous',
						columns: { count: 2, gapPx: 10 },
						blocks: [paragraph('after', 10)],
					},
				],
			},
			measurer,
		);
		expect(result.pages).toHaveLength(2);
		expect(result.pages[0]).toMatchObject({ sectionIndex: 0, sectionIndices: [0, 1] });
		const columns = result.pages[0]!.columns;
		expect(columns[1]).toMatchObject({ sectionIndex: 1, xPx: 10, startYPx: 20 });
		expect(columns[2]!.blocks[0]!.yPx).toBe(20);
		expect(result.pages[1]).toMatchObject({
			sectionIndex: 1,
			pageInSection: 1,
			marginTopPx: 10,
			marginLeftPx: 10,
		});
		expect(result.pages[1]!.columns[0]!.blocks[0]!.yPx).toBe(0);
	});

	it('honors page-break-before at the first line of a shared band', () => {
		const result = layoutSections(
			{
				sections: [
					{ page, blocks: [paragraph('before')] },
					{ page, break: 'continuous', blocks: [{ ...paragraph('after'), pageBreakBefore: true }] },
				],
			},
			measurer,
		);
		expect(result.pages).toHaveLength(2);
		expect(result.pages[1]).toMatchObject({ sectionIndex: 1, pageInSection: 0 });
	});

	it('keeps consecutive continuous sections in physical flow order', () => {
		const result = layoutSections(
			{
				sections: [
					{ page, blocks: [paragraph('a')] },
					{ page, break: 'continuous', blocks: [paragraph('b')] },
					{ page, break: 'continuous', blocks: [paragraph('c')] },
				],
			},
			measurer,
		);
		expect(result.pages).toHaveLength(1);
		expect(result.pages[0]!.sectionIndices).toEqual([0, 1, 2]);
		expect(
			result.pages[0]!.columns.flatMap((column) => column.blocks.map((block) => block.yPx)),
		).toEqual([0, 20, 40]);
	});

	it('reports the balancing approximation for a wrapping picture on the final page', () => {
		const result = layoutSections(
			{
				sections: [
					{
						page,
						columns: { count: 2, gapPx: 10 },
						blocks: [
							{
								...paragraph('anchor'),
								floats: [
									{
										partName: 'word/media/image.png',
										contentType: 'image/png',
										widthPx: 25,
										heightPx: 25,
										offsetXPx: 0,
										offsetYPx: 0,
										wrap: 'square',
									},
								],
							},
						],
					},
					{ page, break: 'continuous', blocks: [paragraph('after')] },
				],
			},
			measurer,
		);
		expect(result.pages).toHaveLength(2);
		expect(result.approximations.some((note) => note.includes('balancing those layouts'))).toBe(
			true,
		);
	});
});
