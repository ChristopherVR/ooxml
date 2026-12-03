import { describe, expect, it } from 'vitest';
import { layoutDocument } from './layout';
import { FLOATING_TABLE_IN_FLOW_NOTE, FLOATING_TABLE_NOTE } from './flow-floating-table';
import type {
	LayoutBlock,
	LayoutDocumentInput,
	LayoutParagraph,
	LayoutTable,
	LayoutTableFloating,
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

	it('lays a table taller than the page out in the flow, split across pages', () => {
		const result = layoutDocument(input([floatingTable(60), paragraph('after')]), measurer);
		const boxes = tables(result);
		expect(boxes.length).toBeGreaterThan(1);
		expect(boxes.every((box) => !box.floating)).toBe(true);
		expect(result.approximations).toContain(FLOATING_TABLE_IN_FLOW_NOTE);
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

	it('keeps tables with footnote references or vertical merges in the flow', () => {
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
		const merged = layoutDocument(
			input([floatingTable(2, {}, { verticalMerge: 'restart' }), paragraph('after')]),
			measurer,
		);
		expect(tables(merged)[0]?.floating).toBeUndefined();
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
