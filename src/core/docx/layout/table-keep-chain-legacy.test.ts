import { describe, expect, it } from 'vitest';
import type { LayoutBlock, LayoutParagraph, LayoutTable } from './input';
import { layoutSections } from './page-flow';
import { tableKeepNext } from './table-keep-next';

const measure = { widthOf: (text: string) => text.length * 5, lineHeightOf: () => 16 };
const line = (id: string, keepNext: boolean): LayoutParagraph => ({
	kind: 'paragraph',
	id,
	runs: [{ text: id }],
	...(keepNext ? { keepNext: true } : {}),
});
const keptTable = (id: string): LayoutTable => ({
	kind: 'table',
	id,
	widthPx: 200,
	rowSplitIgnoresParagraphKeeps: true,
	rows: [1, 2, 3].map((row) => ({
		cells: [
			{
				widthPx: 200,
				xPx: 0,
				paragraphs: [line(`${id}r${row}a`, true), line(`${id}r${row}b`, true)],
			},
		],
	})),
});
const last: LayoutTable = {
	kind: 'table',
	id: 'last',
	widthPx: 200,
	rows: [{ cells: [{ widthPx: 200, xPx: 0, paragraphs: [line('last', false)] }] }],
};

/** Each page's blocks, a table as its rows' line counts. */
function pages(blocks: LayoutBlock[]) {
	const result = layoutSections(
		{
			sections: [
				{
					page: {
						widthPx: 200,
						heightPx: 200,
						marginTopPx: 0,
						marginRightPx: 0,
						marginBottomPx: 0,
						marginLeftPx: 0,
					},
					blocks,
				},
			],
		},
		measure,
	);
	return result.pages.map((page) =>
		page.columns[0]!.blocks.map((block) =>
			block.kind === 'table'
				? `${block.blockId}:${block.rows.map((row) => row.cells[0]!.reduce((sum, box) => sum + box.lines.length, 0)).join('')}`
				: block.blockId,
		),
	);
}

// Word 16, mode 14 (R-keepnext-tableau-36, from document 36): every paragraph keeps with the
// next, so the rows of a table whose first cells are all keep-with-next are linked whole, and the
// table keeps with the paragraphs after it and the next table's first row.
describe('a legacy keep-with-next chain through a table', () => {
	const after = [line('f1', true), line('f2', true), last];
	it('leaves the table whole where it starts when the chain from the top of the page cannot fit a page', () => {
		const before = ['p1', 'p2', 'p3', 'p4'].map((id) => line(id, true));
		expect(pages([...before, keptTable('t'), ...after])).toEqual([
			['p1', 'p2', 'p3', 'p4', 't:222', 'f1', 'f2'],
			['last:1'],
		]);
	});
	it('moves the whole table when the chain starts at the table', () => {
		const before = ['p1', 'p2', 'p3', 'p4'].map((id) => line(id, false));
		expect(pages([...before, keptTable('t'), ...after])).toEqual([
			['p1', 'p2', 'p3', 'p4'],
			['t:222', 'f1', 'f2', 'last:1'],
		]);
	});
});

// Word 16, mode 12 (tdf152298 in LibreOffice's Writer tests): a first cell that starts a vertical
// merge holds an empty paragraph and its label, both keep-with-next, but its text spreads over the
// rows it spans. Word does not move that row with the next: the rows above it stay on the page.
describe('a legacy row whose first cell starts a vertical merge', () => {
	const row = (rowSpan?: number) => ({
		cells: [
			{
				widthPx: 200,
				xPx: 0,
				...(rowSpan ? { rowSpan, verticalMerge: 'restart' as const } : {}),
				paragraphs: [line('empty', true), line('10', true)],
			},
		],
	});
	it('links an unmerged first cell of keep-with-next paragraphs whole', () => {
		expect(tableKeepNext(row(), true, false)?.wholeRow).toBe(true);
	});
	it('does not link the row whole when the merged cell spans further rows', () => {
		const keep = tableKeepNext(row(4), true, false);
		expect(keep?.wholeRow).toBe(false);
		expect(keep?.trailsRow).toBe(true);
	});
});
