import { describe, expect, it } from 'vitest';
import { twips } from '../../units';
import { layoutRow, splitRowAtHeight } from './table-layout';
import type { LayoutParagraph, LayoutTableRow } from './input';
import type { TextMeasurer } from './measure';
import { cellVerticalOffset } from './result';
import { at } from './test-helpers';

const measurer: TextMeasurer = {
	widthOf: (text) => text.length * 10,
	lineHeightOf: () => 20,
};
const noop = () => {};
function cellParagraph(id: string, text: string): LayoutParagraph {
	return { kind: 'paragraph', id, runs: [{ text }] };
}

function threeAndTwoLineRow(): LayoutTableRow {
	return {
		cells: [
			{ paragraphs: [cellParagraph('a', 'L1\nL2\nL3')] },
			{ paragraphs: [cellParagraph('b', 'X1\nX2')] },
		],
	};
}

describe('layoutRow', () => {
	it('keeps line coordinates relative to each stacked paragraph, including cell padding', () => {
		const row = layoutRow(
			{
				cells: [
					{
						padding: { top: 5, right: 0, bottom: 5, left: 0 },
						paragraphs: [cellParagraph('a', 'One'), cellParagraph('b', 'Two')],
					},
				],
			},
			200,
			measurer,
			noop,
		);
		expect(row.heightPx).toBe(50);
		expect(row.cells[0]!.map((paragraph) => [paragraph.yPx, paragraph.lines[0]!.yPx])).toEqual([
			[5, 0],
			[25, 0],
		]);
		// A complete line needs both cell margins on each physical fragment.
		expect(splitRowAtHeight(row, 25).before.cells[0]).toEqual([]);
		const split = splitRowAtHeight(row, 30);
		expect(split.before.cells[0]!.map((paragraph) => paragraph.blockId)).toEqual(['a']);
		expect(split.after!.cells[0]![0]).toMatchObject({ blockId: 'b', yPx: 5 });
		expect(split.after!.cells[0]![0]!.lines[0]!.yPx).toBe(0);
		expect([split.before.heightPx, split.after!.heightPx]).toEqual([30, 30]);
		expect([
			split.before.geometry[0]!.contentHeightPx,
			split.after!.geometry[0]!.contentHeightPx,
		]).toEqual([30, 30]);
	});
	it('sets the row below the top edge a vertical merge hides', () => {
		// Word 16 reserves the authored top of a continued cell, though it draws no edge there: the
		// text beside it sits below that edge (1.8 pt lower for a 2.25 pt double over a 0.5 pt single).
		const double = { widthPx: 3, style: 'double' as const, color: '#000000', compound: [1, 1, 1] };
		const single = { widthPx: 1, style: 'solid' as const, color: '#000000' };
		const row = layoutRow(
			{
				cells: [
					{ paragraphs: [], verticalMerge: 'continue', mergeEdges: { top: double } },
					{ paragraphs: [cellParagraph('b', 'Two')], borders: { top: single } },
				],
			},
			200,
			measurer,
			noop,
			undefined,
			undefined,
			true,
		);
		expect(row.cells[1]![0]!.yPx).toBe(3);
	});
	it('aligns a cell that ends before a row split with its space after', () => {
		const row = layoutRow(
			{
				cells: [
					{
						verticalAlign: 'center',
						paragraphs: [{ ...cellParagraph('a', 'One'), spacingAfterTwips: twips(300) }],
					},
					{ paragraphs: [cellParagraph('b', 'L1\nL2\nL3\nL4')] },
				],
			},
			200,
			measurer,
			noop,
		);
		// Word 16 centres the first cell's 20 px line and 20 px space after in the first fragment.
		expect(splitRowAtHeight(row, 50).before.geometry[0]!.contentHeightPx).toBe(40);
	});
	it('keeps an exactly fitting cell before a split despite fractional border padding', () => {
		const border = 2 / 3;
		const row = layoutRow(
			{
				cells: [
					{
						verticalAlign: 'center',
						padding: { top: border, right: 0, bottom: border, left: 0 },
						paragraphs: [{ ...cellParagraph('a', 'One'), spacingAfterTwips: twips(200) }],
					},
					{ paragraphs: [cellParagraph('b', 'L1\nL2\nL3')] },
				],
			},
			200,
			measurer,
			noop,
		);
		const full = at(row.geometry, 0).contentHeightPx;
		// Subtracting a footer and the preceding content lost a few floating-point ulps in the
		// matching Word 16 fixture. A geometrically exact fit must still keep the line.
		const exact = splitRowAtHeight(row, full - 1e-12);
		expect(exact.before.cells[0]?.map((box) => box.blockId)).toEqual(['a']);
		expect(exact.after?.cells[0]).toEqual([]);
		expect(exact.before.geometry[0]?.contentHeightPx).toBeCloseTo(full, 6);
		// A real shortfall of a twip still keeps the trailing spacing with its line.
		const short = splitRowAtHeight(row, full - 1 / 15);
		expect(short.before.cells[0]).toEqual([]);
		expect(short.after?.cells[0]?.map((box) => box.blockId)).toEqual(['a']);
	});

	it('sizes the row to the tallest cell', () => {
		const row = layoutRow(threeAndTwoLineRow(), 200, measurer, noop);
		expect(row.heightPx).toBe(60); // 3 lines * 20px
		expect(at(at(row.cells, 0), 0).lines).toHaveLength(3);
		expect(at(at(row.cells, 1), 0).lines).toHaveLength(2);
	});

	it.each([
		[30, 5],
		[90, 35],
	])('adds the largest bottom padding to an exact %d px row', (heightPx, offsetPx) => {
		const row = layoutRow(
			{
				heightPx,
				heightRule: 'exact',
				cells: [
					{
						paragraphs: [cellParagraph('a', 'One')],
						padding: { top: 0, right: 0, bottom: 40, left: 0 },
						verticalAlign: 'center',
					},
					{
						paragraphs: [cellParagraph('b', 'Two')],
						padding: { top: 0, right: 0, bottom: 50, left: 0 },
					},
				],
			},
			200,
			measurer,
			noop,
		);
		expect(row.heightPx).toBe(heightPx + 50);
		expect(cellVerticalOffset(at(row.geometry, 0), row.heightPx)).toBe(offsetPx);
	});

	// Word 16.0.20625, PDF export, modes 14 and 15: 12 pt lines in rows of an exact height, with
	// `w:tcMar` or `w:tblCellMar` margins (in points; here one unit is a pixel and a line 20).
	// `[row, top, bottom]` measured `[top, centre, bottom]`: [30, 5, 5] 5 / 11.5 / 18, [30, 11, 11]
	// 11 / 14.5 / 18, [30, 22, 8] 22 / 22 / 22, [60, 5, 20] 5 / 26.5 / 48, [60, 10, 45] 10 / 29 / 48.
	it.each([
		[50, 5, 5, 5, 17.5, 30],
		[50, 18, 18, 18, 24, 30],
		[50, 36, 14, 36, 36, 36],
		[100, 10, 30, 10, 45, 80],
		[100, 15, 75, 15, 47.5, 80],
	])(
		'aligns text of an exact %d px row between its top margin %d and its height, not its bottom margin %d',
		(heightPx, top, bottom, ...expected) => {
			const row = layoutRow(
				{
					heightPx,
					heightRule: 'exact',
					cells: (['top', 'center', 'bottom'] as const).map((verticalAlign) => ({
						paragraphs: [cellParagraph(verticalAlign, 'One')],
						padding: { top, right: 0, bottom, left: 0 },
						verticalAlign,
					})),
				},
				200,
				measurer,
				noop,
			);
			expect(row.heightPx).toBe(heightPx + bottom);
			expect(
				row.cells.map(
					(boxes, i) => at(boxes, 0).yPx + cellVerticalOffset(at(row.geometry, i), row.heightPx),
				),
			).toEqual(expected);
		},
	);

	// Word 16.0.20625: 60 pt with top margins 5, 20 and 0: every cell's text is at 20, or centred at 34.
	it.each([
		['top', 20],
		['center', 50],
		['bottom', 80],
	] as const)('starts %s text below the largest top margin of an exact row', (verticalAlign, y) => {
		const row = layoutRow(
			{
				heightPx: 100,
				heightRule: 'exact',
				cells: [5, 20, 0].map((top) => ({
					paragraphs: [cellParagraph(`t${top}`, 'One')],
					padding: { top, right: 0, bottom: 10, left: 0 },
					verticalAlign,
				})),
			},
			200,
			measurer,
			noop,
		);
		expect(
			row.cells.map(
				(boxes, i) => at(boxes, 0).yPx + cellVerticalOffset(at(row.geometry, i), row.heightPx),
			),
		).toEqual([y, y, y]);
	});

	it.each([
		[false, 35],
		[true, 45],
	])(
		'spaces paragraphs after a cell drawing with additive spacing %s',
		(addParagraphSpacing, y) => {
			const row = layoutRow(
				{
					cells: [
						{
							...(addParagraphSpacing ? { addParagraphSpacing: true } : {}),
							paragraphs: [
								{
									...cellParagraph('a', 'One'),
									spacingAfterTwips: twips(225),
									floats: [{ partName: '', contentType: 'image/png', widthPx: 20, heightPx: 20 }],
								},
								{ ...cellParagraph('b', 'Two'), spacingBeforeTwips: twips(150) },
							],
						},
					],
				},
				200,
				measurer,
				noop,
			);
			expect(at(at(row.cells, 0), 1).yPx).toBe(y);
		},
	);

	it('adds the largest bottom cell margin to an exact row height', () => {
		const row = layoutRow(
			{
				heightRule: 'exact',
				heightPx: 25,
				cells: [
					{
						paragraphs: [cellParagraph('a', 'One')],
						padding: { top: 9, right: 0, bottom: 2, left: 0 },
					},
					{
						paragraphs: [cellParagraph('b', 'Two')],
						padding: { top: 0, right: 0, bottom: 5, left: 0 },
					},
				],
			},
			200,
			measurer,
			noop,
		);
		expect(row.heightPx).toBe(30);
	});

	it('places a cell-width floating table and its trailing empty anchor in the same band', () => {
		const before = cellParagraph('before', 'Before');
		const anchor = cellParagraph('anchor', '');
		const nested = cellParagraph('nested-text', 'Inside');
		const row = layoutRow(
			{
				cells: [
					{
						paragraphs: [before, anchor],
						blocks: [
							before,
							{
								kind: 'table',
								id: 'nested',
								widthPx: 200,
								floating: {
									relativeFromH: 'margin',
									relativeFromV: 'paragraph',
									offsetXPx: -5,
									offsetYPx: 3,
									distance: { topPx: 0, rightPx: 0, bottomPx: 2, leftPx: 0 },
								},
								rows: [{ cells: [{ paragraphs: [nested] }] }],
							},
							anchor,
						],
					},
				],
			},
			200,
			measurer,
			noop,
		);
		expect(row.heightPx).toBe(45);
		expect(row.cellTables?.[0]?.[0]).toMatchObject({ xPx: -5, yPx: 23, heightPx: 20 });
		expect(row.cells[0]?.find((box) => box.blockId === 'anchor')?.yPx).toBe(20);
	});

	it.each([
		{ authored: 0, right: 2 / 3, offset: -1 / 3 },
		{ authored: 0, right: 4 / 3, offset: 0 },
		{ authored: -8 / 15, right: 2 / 3, offset: -0.64 },
	])(
		'positions a nested floating table against the enclosing cell edges',
		({ authored, right, offset }) => {
			const following = cellParagraph('after', 'Cell text');
			const row = layoutRow(
				{
					cells: [
						{
							paragraphs: [following],
							padding: { left: 2 / 3, right, top: 0, bottom: 0 },
							blocks: [
								{
									kind: 'table',
									id: 'nested',
									widthPx: 200,
									floating: {
										relativeFromH: 'margin',
										relativeFromV: 'paragraph',
										offsetXPx: authored,
										offsetYPx: 0,
										distance: { topPx: 0, rightPx: 0, bottomPx: 0, leftPx: 0 },
									},
									rows: [{ cells: [{ paragraphs: [cellParagraph('inner', 'Inside')] }] }],
								},
								following,
							],
						},
					],
				},
				200,
				measurer,
				noop,
			);
			expect(row.cellTables?.[0]?.[0]?.xPx).toBeCloseTo(offset);
			expect(row.cells[0]?.find((box) => box.blockId === 'after')?.yPx).toBe(20);
		},
	);

	it('splits the table width evenly across cells without explicit widths', () => {
		const row = layoutRow(
			{
				cells: [
					{ paragraphs: [cellParagraph('a', 'x')] },
					{ paragraphs: [cellParagraph('b', 'x')] },
				],
			},
			200,
			measurer,
			noop,
		);
		expect(row.cells).toHaveLength(2);
	});
});

describe('splitRowAtHeight', () => {
	it('clips every cell at the same shared line boundary, never mid-line', () => {
		const row = layoutRow(threeAndTwoLineRow(), 200, measurer, noop);
		const { before, after } = splitRowAtHeight(row, 40);
		expect(before.heightPx).toBe(40);
		expect(at(at(before.cells, 0), 0).lines).toHaveLength(2); // L1, L2
		expect(at(at(before.cells, 1), 0).lines).toHaveLength(2); // X1, X2 (fit entirely)
		expect(after).not.toBeNull();
		expect(after!.heightPx).toBe(20);
		expect(at(at(after!.cells, 0), 0).lines).toHaveLength(1); // L3, restarted at y=0
		expect(at(at(at(after!.cells, 0), 0).lines, 0).yPx).toBe(0);
		expect(after!.cells[1]).toHaveLength(0); // nothing left over for the shorter cell
	});

	it('returns a null continuation when the whole row fits', () => {
		const row = layoutRow(threeAndTwoLineRow(), 200, measurer, noop);
		const { after } = splitRowAtHeight(row, 1000);
		expect(after).toBeNull();
	});
});
