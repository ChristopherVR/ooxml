import { describe, expect, it } from 'vitest';
import { createFakeMeasurer, layoutDocument } from './index';
import { flowStory } from './story-flow';
import type { LayoutBlock, LayoutDocumentInput, LayoutParagraph, LayoutTable } from './input';
import { NO_TWIPS, pxToTwips } from './units';
import type { DocumentModel } from '../index';

const measurer = createFakeMeasurer();

const PAGE = {
	widthPx: 600,
	heightPx: 500,
	marginTopPx: 50,
	marginBottomPx: 50,
	marginLeftPx: 50,
	marginRightPx: 50,
};

function p(id: string, text: string, opts: Partial<LayoutParagraph> = {}): LayoutParagraph {
	return {
		kind: 'paragraph',
		id,
		lineSpacingTwips: pxToTwips(20),
		lineSpacingRule: 'exact',
		spacingBeforeTwips: NO_TWIPS,
		spacingAfterTwips: NO_TWIPS,
		runs: [{ text, fontSizePt: 12 }],
		...opts,
	};
}

describe('floating tables and header/footer picture wrapping (#589, #593-#596)', () => {
	it('#589: wraps header/footer text around a wrapTopAndBottom floating picture and expands story height', () => {
		const model: DocumentModel = {
			page: {
				width: 600,
				height: 800,
				marginTop: 72,
				marginRight: 72,
				marginBottom: 72,
				marginLeft: 72,
			},
			blocks: [],
			warnings: [],
			compatibilityMode: 15,
		};
		const withWrap = flowStory(
			model,
			[
				{
					type: 'paragraph',
					id: 'f1',
					runs: [
						{
							text: '',
							image: {
								relId: 'rId1',
								partName: 'word/media/img1.png',
								contentType: 'image/png',
								widthPx: 60,
								heightPx: 40,
								anchored: true,
								placement: {
									wrap: 'topAndBottom',
									relativeFrom: 'margin',
									offsetXPx: 100,
									relativeFromV: 'paragraph',
									offsetYPx: 4,
								},
							},
						},
						{ text: 'www.example.com' },
					],
				},
			],
			456,
			measurer,
			{},
			() => {},
		);
		const withNone = flowStory(
			model,
			[
				{
					type: 'paragraph',
					id: 'f2',
					runs: [
						{
							text: '',
							image: {
								relId: 'rId1',
								partName: 'word/media/img1.png',
								contentType: 'image/png',
								widthPx: 60,
								heightPx: 40,
								anchored: true,
								placement: {
									wrap: 'none',
									relativeFrom: 'margin',
									offsetXPx: 100,
									relativeFromV: 'paragraph',
									offsetYPx: 4,
								},
							},
						},
						{ text: 'www.example.com' },
					],
				},
			],
			456,
			measurer,
			{},
			() => {},
		);
		expect(withWrap.heightPx).toBeGreaterThan(withNone.heightPx + 35);
	});

	it('leaves header and footer text over their own wrapping pictures before compatibility mode 15', () => {
		const story = (wrap: 'none' | 'topAndBottom' | 'square', compatibilityMode?: number) =>
			flowStory(
				{
					page: {
						width: 600,
						height: 800,
						marginTop: 72,
						marginRight: 72,
						marginBottom: 72,
						marginLeft: 72,
					},
					blocks: [],
					warnings: [],
					...(compatibilityMode !== undefined ? { compatibilityMode } : {}),
				},
				[
					{
						type: 'paragraph',
						id: 'f1',
						runs: [
							{
								text: '',
								image: {
									relId: 'rId1',
									partName: 'word/media/img1.png',
									contentType: 'image/png',
									widthPx: 456,
									heightPx: 40,
									anchored: true,
									placement: {
										wrap,
										relativeFrom: 'margin',
										relativeFromV: 'paragraph',
										offsetYPx: 4,
									},
								},
							},
							{ text: 'www.example.com' },
						],
					},
				],
				456,
				measurer,
				{},
				() => {},
			).heightPx;
		// Word 16 lays the header or footer of a document without compatibility mode 15 (no mode, 11,
		// 12 or 14) out as if its pictures did not wrap; they still wrap the body.
		for (const mode of [undefined, 11, 12, 14]) {
			expect(story('topAndBottom', mode)).toBe(story('none', mode));
			expect(story('square', mode)).toBe(story('none', mode));
		}
		expect(story('topAndBottom', 15)).toBeGreaterThan(story('none', 15) + 35);
	});

	it('#593: keeps a negative-offset floating table pinned when the previous line moves below it', () => {
		const floatTable: LayoutTable = {
			kind: 'table',
			id: 'ft1',
			widthPx: 490,
			floating: {
				relativeFromH: 'margin',
				offsetXPx: 0,
				relativeFromV: 'paragraph',
				offsetYPx: -10,
				distance: { topPx: 0, rightPx: 0, bottomPx: 0, leftPx: 0 },
			},
			rows: [
				{
					heightPx: 30,
					heightRule: 'exact',
					cells: [{ widthPx: 490, paragraphs: [p('tc', 'T')] }],
				},
			],
		};
		const input: LayoutDocumentInput = {
			sections: [
				{
					page: PAGE,
					blocks: [p('P1', 'P1'), p('P2', 'P2'), p('P3', 'P3'), floatTable, p('P4', 'P4')],
				},
			],
		};
		const result = layoutDocument(input, measurer);
		const boxes = result.pages[0]!.columns[0]!.blocks;
		const ft = boxes.find((b) => b.blockId === 'ft1')!;
		const p3 = boxes.find((b) => b.blockId === 'P3')!;
		const p4 = boxes.find((b) => b.blockId === 'P4')!;
		// P1 (0..20), P2 (20..40), P3 initially 40..60 -> ft pinned at 50..80.
		// P3 moves below ft (>= 80), P4 follows P3 (>= 100), and ft does NOT move onto P4!
		expect(ft.yPx).toBeCloseTo(50, 2);
		expect(p3.yPx + (p3.kind === 'paragraph' ? (p3.lines[0]?.yPx ?? 0) : 0)).toBeGreaterThanOrEqual(
			79,
		);
		expect(p4.yPx).toBeGreaterThanOrEqual(ft.yPx + ft.heightPx);
	});

	it('#594: places lines beside a floating table when side space exceeds 18 pt (24 px)', () => {
		const makeInput = (sideSpacePx: number): LayoutDocumentInput => ({
			sections: [
				{
					page: PAGE, // column width = 500 px
					blocks: [
						p('P1', 'P1'),
						{
							kind: 'table',
							id: 'ft',
							widthPx: 500 - sideSpacePx,
							floating: {
								relativeFromH: 'margin',
								offsetXPx: sideSpacePx,
								relativeFromV: 'paragraph',
								offsetYPx: 0,
								distance: { topPx: 0, rightPx: 0, bottomPx: 0, leftPx: 0 },
							},
							rows: [
								{
									heightPx: 40,
									heightRule: 'exact',
									cells: [{ widthPx: 500 - sideSpacePx, paragraphs: [p('tc', 'T')] }],
								},
							],
						},
						p('P2', 'Ab'),
					],
				},
			],
		});
		const wideEnough = layoutDocument(makeInput(32), measurer); // 24 pt > 18 pt -> beside
		const tooNarrow = layoutDocument(makeInput(20), measurer); // 15 pt < 18 pt -> below
		const p2Wide = wideEnough.pages[0]!.columns[0]!.blocks.find((b) => b.blockId === 'P2')!;
		const p2Narrow = tooNarrow.pages[0]!.columns[0]!.blocks.find((b) => b.blockId === 'P2')!;
		const yOf = (b: typeof p2Wide) => b.yPx + (b.kind === 'paragraph' ? (b.lines[0]?.yPx ?? 0) : 0);
		expect(yOf(p2Wide)).toBeCloseTo(20, 2); // beside the table at y = 20
		expect(yOf(p2Narrow)).toBeGreaterThanOrEqual(59); // below the table (20 + 40 = 60)
	});

	it('#595: moves a normal table below a full-width floating table, or beside a narrow one', () => {
		const fullWidth: LayoutDocumentInput = {
			sections: [
				{
					page: PAGE,
					blocks: [
						p('P1', 'P1'),
						{
							kind: 'table',
							id: 'ft',
							widthPx: 500,
							floating: {
								relativeFromH: 'margin',
								offsetXPx: 0,
								relativeFromV: 'paragraph',
								offsetYPx: 0,
								distance: { topPx: 0, rightPx: 0, bottomPx: 0, leftPx: 0 },
							},
							rows: [
								{
									heightPx: 40,
									heightRule: 'exact',
									cells: [{ widthPx: 500, paragraphs: [p('fc', 'F')] }],
								},
							],
						},
						{
							kind: 'table',
							id: 'nt',
							widthPx: 500,
							rows: [
								{
									heightPx: 30,
									heightRule: 'exact',
									cells: [{ widthPx: 500, paragraphs: [p('nc', 'N')] }],
								},
							],
						},
					],
				},
			],
		};
		const resFull = layoutDocument(fullWidth, measurer);
		const ftFull = resFull.pages[0]!.columns[0]!.blocks.find((b) => b.blockId === 'ft')!;
		const ntFull = resFull.pages[0]!.columns[0]!.blocks.find((b) => b.blockId === 'nt')!;
		expect(ntFull.yPx).toBeGreaterThanOrEqual(ftFull.yPx + ftFull.heightPx - 0.5);

		const narrow: LayoutDocumentInput = {
			sections: [
				{
					page: PAGE,
					blocks: [
						p('P1', 'P1'),
						{
							kind: 'table',
							id: 'ft',
							widthPx: 200,
							floating: {
								relativeFromH: 'margin',
								offsetXPx: 0,
								relativeFromV: 'paragraph',
								offsetYPx: 0,
								distance: { topPx: 0, rightPx: 10, bottomPx: 0, leftPx: 0 },
							},
							rows: [
								{
									heightPx: 40,
									heightRule: 'exact',
									cells: [{ widthPx: 200, paragraphs: [p('fc', 'F')] }],
								},
							],
						},
						{
							kind: 'table',
							id: 'nt',
							widthPx: 200,
							rows: [
								{
									heightPx: 30,
									heightRule: 'exact',
									cells: [{ widthPx: 200, paragraphs: [p('nc', 'N')] }],
								},
							],
						},
					],
				},
			],
		};
		const resNarrow = layoutDocument(narrow, measurer);
		const ntNarrow = resNarrow.pages[0]!.columns[0]!.blocks.find((b) => b.blockId === 'nt')!;
		expect(ntNarrow.xPx).toBeCloseTo(210, 2);
	});

	it('#596: moves a negative-offset floating table whole to the next page when it does not fit', () => {
		const blocks: LayoutBlock[] = [];
		// 18 lines (360 px) on a 400 px usable page -> 40 px left
		for (let i = 1; i <= 18; i++) blocks.push(p(`P${i}`, `P${i}`));
		blocks.push({
			kind: 'table',
			id: 'ft',
			widthPx: 400,
			floating: {
				relativeFromH: 'margin',
				offsetXPx: 0,
				relativeFromV: 'paragraph',
				offsetYPx: -2,
				distance: { topPx: 0, rightPx: 0, bottomPx: 0, leftPx: 0 },
			},
			rows: [
				{
					heightPx: 50,
					heightRule: 'exact',
					cells: [{ widthPx: 400, paragraphs: [p('r1', 'R1')] }],
				},
				{
					heightPx: 50,
					heightRule: 'exact',
					cells: [{ widthPx: 400, paragraphs: [p('r2', 'R2')] }],
				},
			],
		});
		blocks.push(p('END', 'END'));
		const result = layoutDocument({ sections: [{ page: PAGE, blocks }] }, measurer);
		expect(result.pages).toHaveLength(2);
		expect(result.pages[0]!.columns[0]!.blocks.some((b) => b.blockId === 'ft')).toBe(false);
		expect(result.pages[1]!.columns[0]!.blocks.some((b) => b.blockId === 'ft')).toBe(true);
	});

	it.each([
		{ sizes: [100], rowPages: [[100]], followingY: 90 },
		{ sizes: [200, 205, 60], rowPages: [[200, 205], [60]], followingY: 60 },
	])(
		'#633: retains the floating table anchor on relocated and continued pages ($sizes)',
		({ sizes, rowPages, followingY }) => {
			const table: LayoutTable = {
				kind: 'table',
				id: 'table',
				widthPx: 500,
				floating: {
					relativeFromH: 'margin',
					offsetXPx: -24,
					relativeFromV: 'paragraph',
					offsetYPx: -10,
					distance: { topPx: 0, rightPx: 0, bottomPx: 0, leftPx: 0 },
				},
				rows: sizes.map((heightPx, index) => ({
					heightPx,
					heightRule: 'exact',
					cantSplit: true,
					cells: [{ widthPx: 500, paragraphs: [p(`cell-${index}`, 'Cell')] }],
				})),
			};
			const blocks = [
				...Array.from({ length: 18 }, (_, index) => p(`filler-${index}`, 'Filler')),
				table,
				p('end', 'End'),
			];
			const { pages } = layoutDocument({ sections: [{ page: PAGE, blocks }] }, measurer);
			const fragments = pages.map((page) =>
				page.columns.flatMap((column) => column.blocks.filter((box) => box.kind === 'table')),
			);
			expect(fragments[0]).toEqual([]);
			expect(fragments[1]?.[0]?.yPx).toBe(-10);
			expect(fragments.flat().map((box) => box.xPx)).toEqual(rowPages.map(() => -24));
			expect(
				fragments
					.slice(1)
					.map((page) => page.flatMap((box) => box.rows.map((row) => row.heightPx))),
			).toEqual(rowPages);
			const last = pages.at(-1)?.columns[0]?.blocks.at(-1);
			expect(last?.kind).toBe('paragraph');
			if (last?.kind === 'paragraph') expect(last.yPx + (last.lines[0]?.yPx ?? 0)).toBe(followingY);
		},
	);

	it('offsets only the first fragment above the margin without fitting extra rows there', () => {
		const table: LayoutTable = {
			kind: 'table',
			id: 'tall-float',
			widthPx: 500,
			floating: {
				relativeFromH: 'margin',
				offsetXPx: 0,
				relativeFromV: 'margin',
				offsetYPx: -48,
				distance: { topPx: 0, rightPx: 0, bottomPx: 0, leftPx: 0 },
			},
			rows: Array.from({ length: 40 }, (_, index) => ({
				heightPx: 460 / 15,
				heightRule: 'exact',
				cells: [{ widthPx: 500, paragraphs: [p(`row-${index + 1}`, `Row ${index + 1}`)] }],
			})),
		};
		const page = { ...PAGE, heightPx: 1056, marginTopPx: 96, marginBottomPx: 96 };
		const { pages } = layoutDocument({ sections: [{ page, blocks: [table] }] }, measurer);
		const fragments = pages.flatMap((page) =>
			page.columns.flatMap((column) => column.blocks.filter((block) => block.kind === 'table')),
		);
		expect(fragments.map(({ yPx, rows }) => [yPx, rows.length])).toEqual([
			[-48, 28],
			[0, 12],
		]);
	});
});
