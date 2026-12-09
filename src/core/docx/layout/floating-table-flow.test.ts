import { describe, expect, it } from 'vitest';
import { layoutDocument } from './layout';
import { FLOATING_TABLE_IN_FLOW_NOTE, FLOATING_TABLE_NOTE } from './flow-floating-table';
import type {
	LayoutBlock,
	LayoutDocumentInput,
	LayoutParagraph,
	LayoutTable,
	LayoutTableFloating,
	LayoutTextFrame,
} from './input';
import type { TextMeasurer } from './measure';
import type { LayoutTableBox } from './result';

const measurer: TextMeasurer = { widthOf: (text) => text.length * 10, lineHeightOf: () => 20 };
const page = {
	widthPx: 800,
	heightPx: 1000,
	marginTopPx: 100,
	marginRightPx: 100,
	marginBottomPx: 100,
	marginLeftPx: 100,
};
const input = (blocks: LayoutBlock[], more: LayoutDocumentInput['sections'] = []) => ({
	sections: [{ page, blocks }, ...more],
});
const paragraph = (id: string, text = 'text', extra: Partial<LayoutParagraph> = {}) => ({
	kind: 'paragraph' as const,
	id,
	runs: [{ text }],
	...extra,
});
const frame: LayoutTableFloating = {
	relativeFromH: 'margin',
	offsetXPx: 0,
	relativeFromV: 'paragraph',
	offsetYPx: 0,
	distance: { topPx: 0, rightPx: 10, bottomPx: 0, leftPx: 0 },
};
function floatingTable(rows: number, extra: Partial<LayoutTable> = {}, cell = {}): LayoutTable {
	return {
		kind: 'table',
		id: 't',
		widthPx: 200,
		rows: Array.from({ length: rows }, (_, index) => ({
			cells: [{ paragraphs: [paragraph(`c${index}`, 'cell')], widthPx: 200, ...cell }],
		})),
		floating: frame,
		...extra,
	};
}
const tables = (result: ReturnType<typeof layoutDocument>) =>
	result.pages.flatMap((p) =>
		p.columns.flatMap((column) =>
			column.blocks.filter((block): block is LayoutTableBox => block.kind === 'table'),
		),
	);
const words = Array.from({ length: 80 }, () => 'word').join(' ');

describe('floating table placement', () => {
	it('stacks overlapping framed table rows and leaves room beside the frame for ordinary rows', () => {
		const textFrame = (offsetXPx: number): LayoutTextFrame => ({
			relativeFromH: 'page',
			offsetXPx,
			relativeFromV: 'paragraph',
			offsetYPx: 0,
			hSpacePx: 10,
			vSpacePx: 0,
			wrap: 'around',
		});
		const source: LayoutTable = {
			kind: 'table',
			id: 'framed-table',
			widthPx: 200,
			rows: [60, 80, undefined].map((x, index) => ({
				cells: [
					{
						widthPx: 200,
						paragraphs: [
							paragraph(
								`cell-${index}`,
								'cell',
								x === undefined ? {} : { textFrame: textFrame(x) },
							),
						],
					},
				],
			})),
		};
		const [first, second, ordinary] = tables(layoutDocument(input([source]), measurer));
		expect(first).toMatchObject({ blockId: source.id, xPx: -40, yPx: 0 });
		expect(second).toMatchObject({ blockId: source.id, xPx: -20, yPx: 20 });
		expect(ordinary).toMatchObject({ blockId: source.id, xPx: 171, yPx: 0 });
		expect(ordinary?.floating).toBeUndefined();
	});

	it.each([
		['left', 0],
		['center', 198.5],
		['right', 397],
	] as const)('aligns the outside frame of a %s floating table', (alignH, xPx) => {
		const source = floatingTable(
			1,
			{ floating: { ...frame, alignH } },
			{
				borders: {
					left: { widthPx: 2, style: 'solid', color: '#000000' },
					right: { widthPx: 4, style: 'solid', color: '#000000' },
				},
			},
		);
		const [table] = tables(layoutDocument(input([source]), measurer));
		expect(table).toMatchObject({ xPx, floating: { alignH } });
	});

	it('takes no room from the flow and wraps the next paragraph beside it', () => {
		const result = layoutDocument(input([floatingTable(3), paragraph('after', words)]), measurer);
		const [table] = tables(result);
		expect(table?.floating).toBeDefined();
		const after = result.pages[0]!.columns[0]!.blocks.find((block) => block.blockId === 'after');
		expect(after?.yPx).toBe(table?.yPx);
		const line = after?.kind === 'paragraph' ? after.lines[0] : undefined;
		// 200 px table plus its 10 px right distance.
		expect(line?.fragments[0]?.xPx).toBeGreaterThanOrEqual(210);
		expect(result.approximations).toContain(FLOATING_TABLE_NOTE);
	});

	it('wraps the text after each table of a chain around the place the table takes', () => {
		// Full-width tables, each anchored to the paragraph after it: Word stacks them with the
		// paragraphs between them, every paragraph below the table before it.
		const chain: LayoutBlock[] = [paragraph('p0')];
		for (let index = 1; index <= 5; index++)
			chain.push(
				floatingTable(2, { id: `t${index}`, widthPx: 600 }, { widthPx: 600 }),
				paragraph(`p${index}`),
			);
		const result = layoutDocument(input(chain), measurer);
		const blocks = result.pages[0]!.columns[0]!.blocks;
		const top = (id: string) => {
			const block = blocks.find((item) => item.blockId === id);
			if (!block) throw new Error(`missing ${id}`);
			return block.kind === 'paragraph' ? block.yPx + (block.lines[0]?.yPx ?? 0) : block.yPx;
		};
		// Each table: 2 rows of 20 px; each paragraph: one 20 px line.
		expect([1, 2, 3, 4, 5].map((index) => [top(`t${index}`), top(`p${index}`)])).toEqual([
			[20, 60],
			[80, 120],
			[140, 180],
			[200, 240],
			[260, 300],
		]);
	});

	it('moves text below two floating tables when their shared gap is too narrow', () => {
		const left = floatingTable(3, { id: 'left', widthPx: 275 }, { widthPx: 275 });
		const right = floatingTable(
			3,
			{ id: 'right', widthPx: 300, floating: { ...frame, offsetXPx: 300 } },
			{ widthPx: 300 },
		);
		const result = layoutDocument(input([left, right, paragraph('heading', 'Heading')]), measurer);
		const [first, second] = tables(result);
		const heading = result.pages[0]?.columns[0]?.blocks.find(
			(block) => block.blockId === 'heading',
		);
		expect(heading?.kind === 'paragraph' && heading.lines).toHaveLength(1);
		if (heading?.kind !== 'paragraph' || !first || !second)
			throw new Error('Expected layout boxes');
		expect(heading.yPx + heading.lines[0]!.yPx).toBeCloseTo(
			Math.max(first.yPx + first.heightPx, second.yPx + second.heightPx),
		);
		expect(heading.lines[0]?.fragments[0]?.xPx).toBe(0);
	});

	it('splits a row across floating fragments and wraps body text beside the continuation', () => {
		const source = floatingTable(1);
		source.rows[0]!.cells[0]!.paragraphs.push(paragraph('second'));
		const before = paragraph('before', Array<string>(39).fill('filler').join('\n'));
		const result = layoutDocument(input([before, source, paragraph('after')]), measurer);
		const fragments = tables(result);
		expect(fragments.map((box) => box.rows[0]?.cells[0]?.map((item) => item.blockId))).toEqual([
			['c0'],
			['second'],
		]);
		expect(fragments.every((box) => box.floating)).toBe(true);
		expect(result.approximations).not.toContain(FLOATING_TABLE_IN_FLOW_NOTE);
		const after = result.pages[1]!.columns[0]!.blocks.find((block) => block.blockId === 'after');
		expect(after?.kind === 'paragraph' && after.lines[0]?.fragments[0]?.xPx).toBe(210);
	});

	it.each([
		{ x: 0, y: 0, rows: 40 },
		{ x: 300, y: 100, rows: 35 },
	])(
		'positions the next float at ($x, $y) on the preceding float’s last page',
		({ x, y, rows }) => {
			const right = floatingTable(45, {
				id: 'right',
				floating: { ...frame, offsetXPx: 300, allowOverlap: false },
			});
			const left = floatingTable(45, {
				id: 'left',
				floating: { ...frame, offsetXPx: x, allowOverlap: false },
			});
			const result = layoutDocument(input([right, left, paragraph('after')]), measurer);
			const fragments = tables(result);
			expect(fragments.map((box) => [box.blockId, box.xPx ?? 0, box.yPx, box.rows.length])).toEqual(
				[
					['right', 300, 0, 40],
					['right', 300, 0, 5],
					['left', x, y, rows],
					['left', x, 0, 45 - rows],
				],
			);
			expect(result.pages.map((p) => p.columns[0]?.blocks.map((b) => b.blockId))).toEqual([
				['right'],
				['right', 'left'],
				['left', 'after'],
			]);
		},
	);

	it.each([
		{ rows: 6, page: 2 },
		{ rows: 45, page: 3 },
	])('places a vertically aligned float with $rows rows on page $page', ({ rows, page }) => {
		const right = floatingTable(45, {
			id: 'right',
			floating: { ...frame, offsetXPx: 300, allowOverlap: false },
		});
		const left = floatingTable(rows, {
			id: 'left',
			floating: { ...frame, alignV: 'center', allowOverlap: false },
		});
		const result = layoutDocument(input([right, left]), measurer);
		const leftPages = result.pages.filter((sheet) =>
			sheet.columns.some((column) => column.blocks.some((box) => box.blockId === 'left')),
		);
		expect(leftPages[0]?.index).toBe(page - 1);
		const aligned = tables(result).find((box) => box.blockId === 'left');
		expect(aligned?.xPx).toBe(0);
		expect(aligned?.yPx).toBeCloseTo(-8 / 15, 4);
	});

	it('reanchors a negative-offset table when its pinned position overlaps an earlier table', () => {
		const first = floatingTable(22, { widthPx: 600 }, { widthPx: 600 });
		const second = floatingTable(
			22,
			{ id: 'second', widthPx: 600, floating: { ...frame, offsetYPx: -4 } },
			{ widthPx: 600 },
		);
		const third = { ...second, id: 'third', rows: second.rows.slice(0, 1) };
		const { pages } = layoutDocument(
			input([
				paragraph('start'),
				first,
				paragraph('between'),
				second,
				paragraph('separator'),
				third,
				paragraph('end'),
			]),
			measurer,
		);
		const pageTables = pages.map((page) =>
			page.columns.flatMap((col) => col.blocks.filter((b) => b.kind === 'table')),
		);
		expect(pageTables.map((items) => items.map((table) => table.blockId))).toEqual([
			['t'],
			['second', 'third'],
		]);
		const [moved, following] = pageTables[1]!;
		expect(moved?.yPx).toBe(-4);
		expect(following!.yPx - moved!.yPx - moved!.heightPx).toBeCloseTo(16);
	});

	it('draws the outside rule on both sides of a page split in an unruled table', () => {
		const source = floatingTable(3);
		const rule = { style: 'solid' as const, widthPx: 2, color: '#000000' };
		source.rows[0]!.cells[0]!.borders = { top: rule };
		source.rows[1]!.cells[0]!.paragraphs.push(paragraph('tail'));
		source.rows[2]!.cells[0]!.borders = { bottom: rule };
		const before = paragraph('before', Array<string>(37).fill('filler').join('\n'));
		const [first, second] = tables(layoutDocument(input([before, source]), measurer));
		expect(first?.rows.at(-1)?.geometry?.[0]?.borders?.bottom).toEqual(rule);
		expect(second?.rows[0]?.geometry?.[0]?.borders?.top).toEqual(rule);
		expect(second?.rows[0]?.cells[0]?.[0]).toMatchObject({ blockId: 'tail', yPx: 2 });
	});

	it.each(['exact', 'atLeast'] as const)(
		'wraps text beside a continuation with %s single-line rows',
		(heightRule) => {
			const source = floatingTable(2);
			source.rows = source.rows.map((row) => ({ ...row, heightPx: 450, heightRule }));
			const result = layoutDocument(
				input([paragraph('before'), source, paragraph('after')]),
				measurer,
			);
			expect(result.pages).toHaveLength(2);
			const fragments = tables(result);
			expect(fragments.map((table) => table.rows.length)).toEqual([1, 1]);
			expect(fragments.every((table) => table.floating)).toBe(true);
			const after = result.pages[1]!.columns[0]!.blocks.find((block) => block.blockId === 'after');
			expect(after?.yPx).toBe(0);
			expect(after?.kind === 'paragraph' && after.lines[0]?.fragments[0]?.xPx).toBe(210);
		},
	);

	it('keeps floating tables with footnote references in the flow', () => {
		const note = { id: 'n1', paragraphs: [paragraph('n1p', 'note')] };
		const withNote: LayoutTable = {
			...floatingTable(1),
			rows: [
				{ cells: [{ paragraphs: [paragraph('c', 'cell', { footnotes: [note] })], widthPx: 200 }] },
			],
		};
		const noted = layoutDocument(input([withNote, paragraph('after')]), measurer);
		expect(tables(noted)[0]?.floating).toBeUndefined();
		expect(noted.pages[0]!.footnotes?.length).toBe(1);
	});

	it('keeps a negative-offset table with the anchor that wraps below an earlier table', () => {
		const result = layoutDocument(
			input([
				floatingTable(34, { id: 'prior', widthPx: 600 }, { widthPx: 600 }),
				paragraph('anchor'),
				floatingTable(10, { id: 'next', floating: { ...frame, offsetYPx: -10 } }),
			]),
			measurer,
		);
		expect(
			result.pages.map((sheet) =>
				sheet.columns.flatMap((column) =>
					column.blocks.filter((block) => block.kind === 'table').map((block) => block.blockId),
				),
			),
		).toEqual([['prior'], ['next']]);
	});

	it('does not count a low page-anchored table as body content for footnotes', () => {
		const low: LayoutTable = floatingTable(2, {
			floating: { ...frame, relativeFromV: 'page', offsetYPx: 820 },
		});
		const note = { id: 'n1', paragraphs: [paragraph('n1p', 'note')] };
		const body = [paragraph('p', 'text', { footnotes: [note] })];
		const plain = layoutDocument(input(body), measurer);
		const floated = layoutDocument(input([low, ...body]), measurer);
		expect(tables(floated)[0]?.floating).toBeDefined();
		expect(floated.pages.length).toBe(1);
		expect(floated.pages[0]!.footnotes?.[0]?.yPx).toBe(plain.pages[0]!.footnotes?.[0]?.yPx);
	});

	// M-115: a full-width table positioned 3745 twips from the top of the page, under four title
	// lines, too long for the page. Word starts it at its position and continues it on the next page.
	it('starts a page-anchored table that splits at its position, not under the text', () => {
		const long = floatingTable(60, {
			widthPx: 600,
			floating: { ...frame, relativeFromV: 'page', offsetYPx: 300 },
		});
		const result = layoutDocument(input([paragraph('title'), long, paragraph('after')]), measurer);
		const [first, second] = tables(result);
		expect(first!.yPx).toBe(200);
		expect(second!.yPx).toBe(0);
		expect(result.pages.length).toBe(2);
	});

	// 2293: a page-positioned table (w:tblpY 1774 twips) after the last line that fits on page 1.
	// Its anchor, the next paragraph, starts page 2, so Word puts the table there at its position
	// and leaves page 1's text where it is.
	it('puts a page-anchored table on the page where its anchor paragraph starts', () => {
		const lines = Array.from({ length: 40 }, (_, index) => paragraph(`l${index}`));
		const placed = floatingTable(5, {
			widthPx: 600,
			floating: { ...frame, relativeFromV: 'page', offsetYPx: 120 },
		});
		const result = layoutDocument(input([...lines, placed, paragraph('anchor')]), measurer);
		const pageOf = (id: string) =>
			result.pages.findIndex((sheet) =>
				sheet.columns.some((column) => column.blocks.some((block) => block.blockId === id)),
			);
		expect(pageOf('l39')).toBe(0);
		expect(pageOf('t')).toBe(1);
		expect(pageOf('anchor')).toBe(1);
		expect(tables(result)[0]!.yPx).toBe(20);
		const first = result.pages[0]!.columns[0]!.blocks.find((block) => block.blockId === 'l0');
		expect(first?.yPx).toBe(0);
	});

	it('lets a continuous section start below the flow, not below the table', () => {
		const low: LayoutTable = floatingTable(2, {
			floating: { ...frame, relativeFromV: 'page', offsetYPx: 600 },
		});
		const result = layoutDocument(
			input([low, paragraph('p')], [{ page, break: 'continuous', blocks: [paragraph('next')] }]),
			measurer,
		);
		expect(result.pages.length).toBe(1);
		const next = result.pages[0]!.columns.flatMap((column) => column.blocks).find(
			(block) => block.blockId === 'next',
		);
		expect(next?.yPx).toBeLessThan(500);
	});
});
