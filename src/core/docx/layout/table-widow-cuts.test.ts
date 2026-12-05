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
	it('keeps the final paragraph spacing with its line when a row almost fits', () => {
		const whole = [[2], [1]];
		expect(pages(true, table(true), true)).toEqual([[whole, whole], [whole]]);
		expect(pages(false, table(false), true)).toEqual([[whole, whole, [[1], [1]]], [[[1], []]]]);
	});
});
