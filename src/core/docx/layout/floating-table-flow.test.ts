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
