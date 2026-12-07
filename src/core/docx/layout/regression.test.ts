import { describe, expect, it } from 'vitest';
import {
	createDocument,
	signedTwips,
	twips,
	type DocumentModel,
	type Paragraph,
	type SectionProperties,
	type Table,
} from '../index';
import { layoutDocumentModel } from './layout';
import { createFakeMeasurer } from './measure';
import { at } from './test-helpers';

const measurer = createFakeMeasurer();
const paragraph = (id: string, text: string, extra: Partial<Paragraph> = {}): Paragraph => ({
	type: 'paragraph',
	id,
	runs: [{ text }],
	...extra,
});
function model(blocks: DocumentModel['blocks'], height = 300): DocumentModel {
	const doc = createDocument();
	doc.blocks = blocks;
	doc.page = { ...doc.page, height, marginTop: 20, marginBottom: 20 };
	return doc;
}
const blockIds = (page: ReturnType<typeof layoutDocumentModel>['pages'][number]) =>
	page.columns.flatMap((column) => column.blocks.map((block) => block.blockId));

describe('pagination determinism', () => {
	const blocks = Array.from({ length: 60 }, (_, i) =>
		paragraph(`p${i}`, `Paragraph ${i} `.repeat(12)),
	);

	it('returns structurally identical results for the same model and measurer', () => {
		const first = layoutDocumentModel(model(blocks), measurer);
		const second = layoutDocumentModel(model(blocks), measurer);
		expect(first.pages.length).toBeGreaterThan(3);
		expect(JSON.stringify(second)).toBe(JSON.stringify(first));
	});

	it('does not mutate the model it lays out', () => {
		const doc = model(blocks);
		const before = JSON.stringify(doc);
		layoutDocumentModel(doc, measurer);
		expect(JSON.stringify(doc)).toBe(before);
	});

	it('places every block exactly once and in document order', () => {
		const result = layoutDocumentModel(model(blocks), measurer);
		const placed = result.pages.flatMap(blockIds);
		const unique = [...new Set(placed)];
		expect(unique).toEqual(blocks.map((block) => block.id));
		expect(result.pages.map((page) => page.index)).toEqual(result.pages.map((_, i) => i));
	});
});

describe('page breaks from the document model', () => {
	it('honours an explicit page-break run', () => {
		const result = layoutDocumentModel(
			model([
				{ type: 'paragraph', id: 'a', runs: [{ text: 'one' }, { text: '', break: 'page' }] },
				paragraph('b', 'two'),
			]),
			measurer,
		);
		expect(result.pages).toHaveLength(2);
		expect(blockIds(at(result.pages, 1))).toEqual(['b']);
	});

	it('moves a stand-alone break with no room for its marker to the next page, then breaks', () => {
		// Word 16: the break opens a page of its own, and the following paragraph starts after it.
		const { pages } = layoutDocumentModel(
			model(
				[
					paragraph('filled', 'one\ntwo\nthree'),
					paragraph('break', '', { runs: [{ text: '', break: 'page' }] }),
					paragraph('following', 'Next page'),
				],
				100,
			),
			measurer,
		);
		expect(pages.map(blockIds)).toEqual([['filled'], ['break'], ['following']]);
	});

	it('honours pageBreakBefore', () => {
		const result = layoutDocumentModel(
			model([paragraph('a', 'one'), paragraph('b', 'two', { pageBreakBefore: true })]),
			measurer,
		);
		expect(result.pages.map(blockIds)).toEqual([['a'], ['b']]);
	});

	it('does not add a blank page when the break is the last thing in the document', () => {
		const result = layoutDocumentModel(
			model([paragraph('a', 'one', { runs: [{ text: 'one' }, { text: '', break: 'page' }] })]),
			measurer,
		);
		const placed = result.pages.flatMap(blockIds);
		expect(placed).toEqual(['a']);
	});
});

describe('tables splitting across pages', () => {
	const table = (rows: number): Table => ({
		type: 'table',
		id: 't',
		rows: Array.from({ length: rows }, (_, i) => [
			{ paragraphs: [paragraph(`c${i}`, `Row ${i}`)] },
		]),
	});
	const placedRows = (result: ReturnType<typeof layoutDocumentModel>) =>
		result.pages.flatMap((page) =>
			page.columns.flatMap((column) =>
				column.blocks.flatMap((block) =>
					block.kind === 'table' ? block.rows.filter((row) => !row.repeated) : [],
				),
			),
		);

	it('splits a long table at row boundaries without losing or repeating rows', () => {
		const result = layoutDocumentModel(model([table(40)], 200), measurer);
		const texts = placedRows(result).map((row) => at(at(row.cells, 0), 0).lines.length);
		expect(result.pages.length).toBeGreaterThan(1);
		expect(texts).toHaveLength(40);
	});

	it('moves a fixed-height row intact when its text fits but its box does not', () => {
		const fixed = table(5);
		fixed.rowProperties = Array.from({ length: fixed.rows.length }, () => ({
			heightTwips: twips(600),
			heightRule: 'exact',
		}));
		const result = layoutDocumentModel(model([fixed], 150), measurer);
		const rowsPerPage = result.pages.map((page) =>
			page.columns.flatMap((column) =>
				column.blocks.flatMap((block) => (block.kind === 'table' ? block.rows : [])),
			),
		);
		expect(rowsPerPage.map((rows) => rows.length)).toEqual([2, 2, 1]);
		expect(rowsPerPage.flat().map((row) => row.heightPx)).toEqual([40, 40, 40, 40, 40]);
	});

	it('keeps every placed table inside the printable height of its page', () => {
		const result = layoutDocumentModel(model([table(40)], 200), measurer);
		for (const page of result.pages)
			for (const block of page.columns.flatMap((column) => column.blocks))
				expect(block.yPx + block.heightPx).toBeLessThanOrEqual(
					page.heightPx - page.marginBottomPx + 0.5,
				);
	});
});

describe('sections and the header/footer contract', () => {
	const section = (endsAtBlockId: string, type: 'nextPage' | 'continuous'): SectionProperties => ({
		endsAtBlockId,
		type,
		pageWidthTwips: twips(12240),
		pageHeightTwips: twips(3000),
		orientation: 'portrait',
		marginTopTwips: signedTwips(300),
		marginRightTwips: twips(1440),
		marginBottomTwips: signedTwips(300),
		marginLeftTwips: twips(1440),
		columns: { count: 1, equalWidth: true },
		titlePage: true,
	});

	it('does not give a full-page table’s section mark an empty page of its own', () => {
		const doc = model([
			{
				type: 'table',
				id: 'table',
				rows: [[{ paragraphs: [paragraph('cell', 'Cell')] }]],
				rowProperties: [{ heightTwips: twips(2400), heightRule: 'exact' }],
			},
			paragraph('marker', ''),
			paragraph('last', 'last'),
		]);
		doc.sections = [section('marker', 'nextPage'), section('last', 'nextPage')];
		expect(layoutDocumentModel(doc, measurer).pages.map(blockIds)).toEqual([['table'], ['last']]);
	});

	it.each([
		{ mode: 14, type: 'continuous', expected: [['first', 'boundary', 'last']] },
		{ mode: 15, type: 'continuous', expected: [['first', 'boundary'], ['last']] },
		{ mode: 14, type: 'nextPage', expected: [['first', 'boundary'], ['last']] },
		{ mode: 15, type: 'nextPage', expected: [['first', 'boundary'], ['last']] },
	] as const)(
		'lays out a terminal page break before a $type section in compatibility mode $mode',
		({ mode, type, expected }) => {
			const doc = model([
				paragraph('first', 'First'),
				paragraph('boundary', 'Boundary', {
					runs: [{ text: 'Boundary' }, { text: '', break: 'page' }],
				}),
				paragraph('last', 'Last'),
			]);
			doc.compatibilityMode = mode;
			doc.sections = [section('boundary', 'nextPage'), section('last', type)];
			expect(layoutDocumentModel(doc, measurer).pages.map(blockIds)).toEqual(expected);
		},
	);

	it.each([
		{
			mode: 14,
			type: 'continuous',
			expected: [
				['first', 'boundary'],
				['boundary', 'last'],
			],
		},
		{ mode: 14, type: 'nextPage', expected: [['first', 'boundary'], ['boundary'], ['last']] },
		{ mode: 15, type: 'nextPage', expected: [['first', 'boundary'], ['last']] },
	] as const)(
		'honours a split paragraph mark at a $type boundary in compatibility mode $mode',
		({ mode, type, expected }) => {
			const doc = model([
				paragraph('first', 'First'),
				paragraph('boundary', 'Boundary', {
					runs: [{ text: 'Boundary' }, { text: '', break: 'page' }],
				}),
				paragraph('last', 'Last'),
			]);
			doc.compatibilityMode = mode;
			doc.splitPageBreakAndParagraphMark = true;
			doc.sections = [section('boundary', 'nextPage'), section('last', type)];
			expect(layoutDocumentModel(doc, measurer).pages.map(blockIds)).toEqual(expected);
		},
	);

	it('keeps a page break followed by visible text in the section-ending paragraph', () => {
		const doc = model([
			paragraph('first', 'First'),
			paragraph('boundary', 'Boundary', {
				runs: [{ text: '', break: 'page' }, { text: 'Boundary' }],
			}),
			paragraph('last', 'Last'),
		]);
		doc.compatibilityMode = 14;
		doc.sections = [section('boundary', 'nextPage'), section('last', 'continuous')];
		const pages = layoutDocumentModel(doc, measurer).pages;
		expect(pages).toHaveLength(2);
		expect(blockIds(at(pages, 1))).toEqual(['boundary', 'last']);
	});

	it('gives an empty continuation page to its first section with body content', () => {
		const doc = model([
			paragraph('first', 'First'),
			paragraph('break', '', { runs: [{ text: '', break: 'page' }] }),
			paragraph('boundary', ''),
			paragraph('last', 'Last'),
		]);
		doc.compatibilityMode = 14;
		doc.sections = [section('boundary', 'nextPage'), section('last', 'continuous')];
		const { pages } = layoutDocumentModel(doc, measurer);
		expect(pages.map((page) => [page.sectionIndex, page.pageInSection, blockIds(page)])).toEqual([
			[0, 0, ['first', 'break']],
			[1, 0, ['last']],
		]);
	});

	it('reserves the opening section mark before a continuous section on the same page', () => {
		const doc = model([
			paragraph('opening', '', { spacingAfterTwips: twips(0) }),
			paragraph('body', 'Body', { spacingBeforeTwips: twips(0) }),
		]);
		doc.sections = [section('opening', 'nextPage'), section('body', 'continuous')];
		const { pages } = layoutDocumentModel(doc, measurer);
		expect(pages).toHaveLength(1);
		const blocks = at(pages, 0).columns.flatMap((column) => column.blocks);
		const mark = at(blocks, 0);
		const body = at(blocks, 1);
		expect(mark.blockId).toBe('opening');
		expect(body.blockId).toBe('body');
		expect(body.yPx).toBeCloseTo(mark.yPx + mark.heightPx);
	});

	it('allows a continuous section to follow a terminal column break beside a float on the same page', () => {
		const doc = model([
			paragraph('first', 'first', {
				runs: [
					{ text: 'first' },
					{
						text: '',
						image: {
							partName: 'word/media/image.png',
							relId: 'rImg',
							contentType: 'image/png',
							widthPx: 40,
							heightPx: 40,
							anchored: true,
						},
					},
					{ text: '', break: 'column' },
				],
			}),
			paragraph('marker', ''),
			paragraph('last', 'last'),
		]);
		doc.sections = [
			{ ...section('marker', 'nextPage'), columns: { count: 2, equalWidth: true } },
			section('last', 'continuous'),
		];
		expect(layoutDocumentModel(doc, measurer).pages.map(blockIds)).toEqual([['first', 'last']]);
	});

	it('keeps a continuous two-column band in its first column when a column break ends it', () => {
		const entries = Array.from({ length: 6 }, (_, i) => paragraph(`entry${i}`, `entry ${i}`));
		const doc = model([
			paragraph('heading', 'heading'),
			...entries,
			paragraph('marker', '', { runs: [{ text: '', break: 'column' }] }),
			paragraph('last', 'last'),
		]);
		doc.sections = [
			section('heading', 'nextPage'),
			{ ...section('marker', 'continuous'), columns: { count: 2, equalWidth: true } },
			section('last', 'continuous'),
		];
		const pages = layoutDocumentModel(doc, measurer).pages;
		expect(pages).toHaveLength(1);
		const boxes = pages[0]!.columns.flatMap((column) => column.blocks);
		const xOf = (id: string) => boxes.find((box) => box.blockId === id)!.xPx;
		// Word leaves the text before the break in the first column instead of balancing the band.
		expect(entries.map((entry) => xOf(entry.id))).toEqual(entries.map(() => xOf('heading')));
		const lastEntry = boxes.find((box) => box.blockId === 'entry5')!;
		const last = boxes.find((box) => box.blockId === 'last')!;
		expect(last.yPx).toBeGreaterThanOrEqual(lastEntry.yPx + lastEntry.heightPx - 1e-6);
	});

	it('reports section index and page-in-section on every page, for first-page headers', () => {
		const doc = model([paragraph('a', 'x '.repeat(500)), paragraph('b', 'y ')]);
		doc.sections = [section('a', 'nextPage'), section('b', 'nextPage')];
		const result = layoutDocumentModel(doc, measurer);
		const first = result.pages.filter((page) => page.sectionIndex === 0);
		const second = result.pages.filter((page) => page.sectionIndex === 1);
		expect(first.length).toBeGreaterThan(1);
		expect(first.map((page) => page.pageInSection)).toEqual(first.map((_, i) => i));
		expect(second.map((page) => page.pageInSection)).toEqual([0]);
		expect(result.pages.map((page) => page.index)).toEqual(result.pages.map((_, i) => i));
	});

	it('does not lay out header or footer content itself (hosts render it from the model)', () => {
		const result = layoutDocumentModel(model([paragraph('a', 'body')]), measurer);
		expect(result.pages.flatMap(blockIds)).toEqual(['a']);
	});
});
