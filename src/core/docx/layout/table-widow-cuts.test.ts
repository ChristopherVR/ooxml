import { describe, expect, it } from 'vitest';
import type { LayoutParagraph, LayoutTable } from './input';
import { layoutSections } from './page-flow';
import { twips } from '../units';

const measure = { widthOf: (text: string) => text.length * 5, lineHeightOf: () => 16 };
const paragraph = (id: string, widowControl: boolean): LayoutParagraph => ({
	kind: 'paragraph',
	id,
	widowControl,
	runs: [{ text: `${id}a\n${id}b` }],
});
const table = (widowControl: boolean): LayoutTable => ({
	kind: 'table',
	id: 'table',
	widthPx: 200,
	rows: ['r1', 'r2', 'r3'].map((id) => ({
		cells: [
			{ widthPx: 100, xPx: 0, paragraphs: [paragraph(`${id}x`, widowControl)] },
			{
				widthPx: 100,
				xPx: 100,
				paragraphs: [{ kind: 'paragraph', id: `${id}y`, runs: [{ text: id }] }],
			},
		],
	})),
});
/** Each page's rows, as the lines of their first cell. */
function pages(widowControl: boolean, content = table(widowControl), trailingSpace = false) {
	if (trailingSpace) content.rows[2]!.cells[0]!.paragraphs[0]!.spacingAfterTwips = twips(120);
	const result = layoutSections(
		{
			sections: [
				{
					page: {
						widthPx: 200,
						heightPx: trailingSpace ? 100 : 80,
						marginTopPx: 0,
						marginRightPx: 0,
						marginBottomPx: 0,
						marginLeftPx: 0,
					},
					blocks: [content],
				},
			],
		},
		measure,
	);
	return result.pages.map((page) =>
		page.columns[0]!.blocks.flatMap((block) =>
			block.kind === 'table'
				? block.rows.map((row) => row.cells.map((cell) => cell.flatMap((box) => box.lines.length)))
				: [],
		),
	);
}

// Word 16 (`pdf-export/__fixtures__/word-reference/table-header*.docx`): with widow control the
// row whose two-line paragraph has room for one line moves to the next page whole, one-line cells
// included; with it off the row splits after the first line.
describe('table rows and widow control', () => {
	it('moves a row whole rather than leave one line of a cell paragraph', () => {
		expect(pages(true)).toEqual([
			[
				[[2], [1]],
				[[2], [1]],
			],
			[[[2], [1]]],
		]);
	});
	it('splits the row after the first line before mode 15, widow control or not', () => {
		// Word 16, a two-line cell paragraph with room for one line, no w:widowControl anywhere:
		// in mode 15 the row moves whole, in mode 14 it splits after the first line.
		const legacy = { ...table(true), rowSplitIgnoresParagraphKeeps: true as const };
		expect(pages(true, legacy)).toEqual(pages(false));
	});
	it('splits the row after the first line with widow control off', () => {
		expect(pages(false)).toEqual([
			[
				[[2], [1]],
				[[2], [1]],
				[[1], [1]],
			],
			[[[1], []]],
		]);
	});

	it.each([
		[true, [[[[1, 1, 1, 1]]], [[[2, 1, 1, 1]]]]],
		[false, [[[[1, 1, 1, 1, 1]]], [[[1, 1, 1, 1]]]]],
	] as const)(
		'applies widow control (%s) to an oversized row on an empty page',
		(enabled, expected) => {
			const single = (id: string): LayoutParagraph => ({
				kind: 'paragraph',
				id,
				runs: [{ text: id }],
			});
			const source: LayoutTable = {
				...table(enabled),
				rows: [
					{
						cantSplit: true,
						cells: [
							{
								widthPx: 200,
								paragraphs: [
									...['first', 'second', 'third', 'fourth'].map(single),
									paragraph('boundary', enabled),
									...['fifth', 'sixth', 'seventh'].map(single),
								],
							},
						],
					},
				],
			};
			expect(pages(enabled, source)).toEqual(expected);
		},
	);
	it.each([
		[
			0,
			[
				[[[1, 1, 1]]],
				[
					[[1], [1]],
					[[2], [1]],
				],
			],
		],
		[1, [[[[1, 1, 1]], [[1], [1]]], [[[2], [1]]]]],
	] as const)(
		'links a row to the next through its first cell only (kept cell %d)',
		(keptCell, expected) => {
			const line = (id: string, keepNext = false): LayoutParagraph => ({
				kind: 'paragraph',
				id,
				runs: [{ text: id }],
				...(keepNext ? { keepNext: true } : {}),
			});
			const cell = (paragraphs: LayoutParagraph[], xPx = 0) => ({ widthPx: 100, xPx, paragraphs });
			const source: LayoutTable = {
				...table(true),
				rows: [
					{ cells: [cell(['a', 'b', 'c'].map((id) => line(id)))] },
					// Word 16: a kept last paragraph in the first cell moves this row on with the next
					// one, which cannot split; the same paragraph in the second cell does not.
					{ cells: [cell([line('x', keptCell === 0)]), cell([line('y', keptCell === 1)], 100)] },
					{ cantSplit: true, cells: [cell([paragraph('z', true)]), cell([line('w')], 100)] },
				],
			};
			expect(pages(true, source)).toEqual(expected);
		},
	);
	it.each([
		[false, [[[[1, 1, 1]], [[1]]], [[[1, 1]]]]],
		[true, [[[[1, 1, 1]], [[1, 1]]], [[[1]]]]],
	] as const)(
		'cuts a row through a keep-with-next chain of its cell only before mode 15 (%s)',
		(legacy, expected) => {
			const single = (id: string, keepNext = false): LayoutParagraph => ({
				kind: 'paragraph',
				id,
				runs: [{ text: id }],
				...(keepNext ? { keepNext: true } : {}),
			});
			const cell = (paragraphs: LayoutParagraph[]) => ({ widthPx: 200, paragraphs });
			const source: LayoutTable = {
				...table(true),
				...(legacy ? { rowSplitIgnoresParagraphKeeps: true as const } : {}),
				rows: [
					{ cells: [cell(['a', 'b', 'c'].map((id) => single(id)))] },
					// Word 16: in mode 15 the kept heading moves on with its next paragraph; in mode
					// 14 the row splits where the page ends, the heading left behind.
					{ cells: [cell([single('x'), single('heading', true), single('body')])] },
				],
			};
			expect(pages(true, source)).toEqual(expected);
		},
	);
	it.each([
		[false, [[[[1, 1, 1]]], [[[1, 1, 1]], [[1]]]]],
		[true, [[[[1, 1, 1]]], [[[1, 1, 1]], [[1]]]]],
	] as const)(
		'moves a row whose first cell is all keep-with-next with the next row, before mode 15 too (%s)',
		(legacy, expected) => {
			const kept = (id: string): LayoutParagraph => ({
				kind: 'paragraph',
				id,
				runs: [{ text: id }],
				keepNext: true,
			});
			const cell = (paragraphs: LayoutParagraph[]) => ({ widthPx: 200, paragraphs });
			const source: LayoutTable = {
				...table(true),
				...(legacy ? { rowSplitIgnoresParagraphKeeps: true as const } : {}),
				rows: [
					{
						cells: [
							cell(
								['a', 'b', 'c'].map(
									(id) => ({ kind: 'paragraph', id, runs: [{ text: id }] }) as LayoutParagraph,
								),
							),
						],
					},
					{ cells: [cell([kept('x'), kept('heading'), kept('body')])] },
					{ cells: [cell([{ kind: 'paragraph', id: 'z', runs: [{ text: 'z' }] }])] },
				],
			};
			// Word 16, mode 14 (R-keepnext-tableau-36): rows whose first cell is all keep-with-next
			// stay with the next row whole, although the row cut ignores the chains inside a cell.
			expect(pages(true, source)).toEqual(expected);
		},
	);
	it('keeps the final paragraph spacing with its line when a row almost fits', () => {
		const whole = [[2], [1]];
		expect(pages(true, table(true), true)).toEqual([[whole, whole], [whole]]);
		expect(pages(false, table(false), true)).toEqual([[whole, whole, [[1], [1]]], [[[1], []]]]);
	});
	// 15 (Word 16, mode 15): each cell keeps what fits; only the paragraph widow control moves
	// leaves its cell (the French column's two-line paragraph stays whole at the page foot while
	// the English column's next two-line paragraph moves on).
	it('cuts each cell for itself when every cell keeps content on the page', () => {
		const one = (id: string): LayoutParagraph => ({ kind: 'paragraph', id, runs: [{ text: id }] });
		const source: LayoutTable = {
			kind: 'table',
			id: 'table',
			widthPx: 200,
			rows: [
				{
					cells: [
						{
							widthPx: 100,
							xPx: 0,
							paragraphs: [one('a'), one('b'), one('c'), paragraph('d', true)],
						},
						{
							widthPx: 100,
							xPx: 100,
							paragraphs: [one('e'), one('f'), one('g'), one('h'), paragraph('i', true)],
						},
					],
				},
			],
		};
		expect(pages(true, source)).toEqual([
			[
				[
					[1, 1, 1, 2],
					[1, 1, 1, 1],
				],
			],
			[[[], [2]]],
		]);
	});
});
