import { describe, expect, it } from 'vitest';
import { layoutSections } from './page-flow';
import { createFakeMeasurer } from './measure';
import type { LayoutParagraph, LayoutTableRow } from './input';
import type { LayoutTableBox } from './result';

const measurer = { widthOf: (text: string) => text.length * 5, lineHeightOf: () => 20 };
function row(id: string, isHeader: boolean, text = id): LayoutTableRow {
	return { isHeader, cells: [{ paragraphs: [{ kind: 'paragraph', id, runs: [{ text }] }] }] };
}
function paginate(rows: LayoutTableRow[], before: LayoutParagraph[] = []) {
	return layoutSections(
		{
			sections: [
				{
					page: {
						widthPx: 200,
						heightPx: 60,
						marginTopPx: 0,
						marginRightPx: 0,
						marginBottomPx: 0,
						marginLeftPx: 0,
					},
					blocks: [...before, { kind: 'table', id: 'table', rows }],
				},
			],
		},
		measurer,
	);
}
function fragments(rows: LayoutTableRow[]) {
	return paginate(rows).pages.flatMap((page) =>
		page.columns.flatMap((column) =>
			column.blocks.filter((block): block is LayoutTableBox => block.kind === 'table'),
		),
	);
}
const repeatedIds = (rows: LayoutTableRow[]) =>
	fragments(rows).flatMap((fragment) =>
		fragment.rows
			.filter((r) => r.repeated)
			.flatMap((r) => r.cells.flatMap((cell) => cell.map((paragraph) => paragraph.blockId))),
	);

describe('Word table header pagination', () => {
	it('starts a floating table after the page a stand-alone break at the bottom moves to', () => {
		// Word 16: a break paragraph that does not fit takes the next page, with a floating table or not.
		const data = {
			sections: [
				{
					page: {
						widthPx: 200,
						heightPx: 60,
						marginTopPx: 0,
						marginRightPx: 0,
						marginBottomPx: 0,
						marginLeftPx: 0,
					},
					blocks: [
						{ kind: 'paragraph', id: 'filler', runs: [{ text: 'a\nb\nc' }] },
						{ kind: 'paragraph', id: 'break', runs: [{ text: '', breakAfter: 'page' }] },
						{
							kind: 'table',
							id: 'table',
							floating: {
								relativeFromH: 'column',
								relativeFromV: 'paragraph',
								offsetXPx: 0,
								offsetYPx: 0,
								distance: { topPx: 0, rightPx: 0, bottomPx: 0, leftPx: 0 },
							},
							rows: ['a', 'b', 'c', 'd'].map((id) => row(id, false)),
						},
					],
				},
			],
		} satisfies import('./input').LayoutDocumentInput;
		const { pages } = layoutSections(data, measurer);
		expect(pages.map((page) => page.columns[0]?.blocks.map((block) => block.blockId))).toEqual([
			['filler'],
			['break'],
			['table'],
			['table'],
		]);
	});
	it('starts an oversized all-header table on the next page and treats its rows as ordinary rows', () => {
		const { pages } = paginate(
			['a', 'b', 'c', 'd'].map((id) => row(id, true)),
			[{ kind: 'paragraph', id: 'before', runs: [{ text: 'Before' }] }],
		);
		expect(pages.map((page) => page.columns[0]?.blocks.map((block) => block.blockId))).toEqual([
			['before'],
			['table'],
			['table'],
		]);
		expect(
			pages
				.flatMap((page) => page.columns[0]?.blocks ?? [])
				.flatMap((block) => (block.kind === 'table' ? block.rows.map((row) => row.repeated) : [])),
		).toEqual([false, false, false, false]);
	});
	it('never splits a row of an all-header table', () => {
		// Two 20px paragraphs per row: on a 60px page the second row would otherwise split.
		const twoLines = (id: string): LayoutTableRow => ({
			isHeader: true,
			cells: [
				{
					paragraphs: [
						{ kind: 'paragraph', id: `${id}1`, runs: [{ text: id }] },
						{ kind: 'paragraph', id: `${id}2`, runs: [{ text: id }] },
					],
				},
			],
		});
		const { pages } = paginate(['a', 'b', 'c'].map(twoLines));
		expect(
			pages
				.flatMap((page) => page.columns[0]?.blocks ?? [])
				.flatMap((block) => (block.kind === 'table' ? block.rows.map((row) => row.heightPx) : [])),
		).toEqual([40, 40, 40]);
	});

	it('moves a table onto a new page when its first cell starts with pageBreakBefore', () => {
		const first = row('a', false);
		first.cells[0]!.paragraphs[0]!.pageBreakBefore = true;
		const { pages } = paginate(
			[first, row('b', false)],
			[{ kind: 'paragraph', id: 'before', runs: [{ text: 'Before' }] }],
		);
		expect(pages.map((page) => page.columns[0]?.blocks.map((block) => block.blockId))).toEqual([
			['before'],
			['table'],
		]);
	});

	it('repeats only the initial contiguous header group', () => {
		expect(
			repeatedIds([
				row('h1', true),
				row('h2', true),
				row('body', false),
				row('ignored', true),
				row('end', false),
			]),
		).toEqual(['h1', 'h2', 'h1', 'h2']);
	});

	it('does not repeat a marked row when the first row is not a header', () => {
		expect(
			repeatedIds([
				row('body', false),
				row('ignored', true),
				row('body2', false),
				row('body3', false),
			]),
		).toEqual([]);
	});

	it('allows a noncontiguous header flag to split as an ordinary body row', () => {
		const result = fragments([row('body', false), row('ignored', true, 'a\nb\nc\nd')]);
		expect(result).toHaveLength(2);
		expect(result.flatMap((f) => f.rows).some((r) => r.repeated)).toBe(false);
		const ignored = result
			.flatMap((f) => f.rows.flatMap((r) => r.cells.flatMap((c) => c)))
			.filter((p) => p.blockId === 'ignored');
		expect(ignored).toHaveLength(2);
		expect(ignored.map((p) => p.lines.length)).toEqual([2, 2]);
	});
});

describe('table flow progress', () => {
	it('preserves body text when repeated headers leave no room for a line', () => {
		const result = layoutSections(
			{
				sections: [
					{
						page: {
							widthPx: 200,
							heightPx: 20,
							marginTopPx: 0,
							marginBottomPx: 0,
							marginLeftPx: 0,
							marginRightPx: 0,
						},
						blocks: [
							{ kind: 'table', id: 'table', rows: [row('header', true), row('body', false)] },
						],
					},
				],
			},
			measurer,
		);
		const body = result.pages.flatMap((page) =>
			page.columns.flatMap((column) =>
				column.blocks.flatMap((block) =>
					block.kind === 'table'
						? block.rows.flatMap((row) =>
								row.cells.flatMap((cell) =>
									cell.filter((paragraph) => paragraph.blockId === 'body'),
								),
							)
						: [],
				),
			),
		);
		expect(body).toHaveLength(1);
		expect(body[0]!.lines[0]!.fragments.map((fragment) => fragment.text).join('')).toBe('body');
		expect(result.pages).toHaveLength(2);
		const continuation = result.pages[1]?.columns[0]?.blocks[0];
		expect(continuation).toMatchObject({
			kind: 'table',
			heightPx: 20,
			rows: [{ repeated: false }],
		});
	});
	it('reports and preserves an oversized splittable row when no line fits an empty column', () => {
		const result = layoutSections(
			{
				sections: [
					{
						page: {
							widthPx: 200,
							heightPx: 10,
							marginTopPx: 0,
							marginBottomPx: 0,
							marginLeftPx: 0,
							marginRightPx: 0,
						},
						blocks: [
							{
								kind: 'table',
								id: 'table',
								rows: [
									{
										cells: [
											{
												paragraphs: [
													{ kind: 'paragraph', id: 'text', runs: [{ text: 'Oversized line' }] },
												],
											},
										],
									},
								],
							},
						],
					},
				],
			},
			createFakeMeasurer(),
		);
		expect(result.pages).toHaveLength(1);
		const table = result.pages[0]!.columns[0]!.blocks[0]!;
		if (table.kind !== 'table') throw new Error('Expected table');
		expect(
			table.rows[0]!.cells[0]![0]!.lines[0]!.fragments.map((fragment) => fragment.text).join(''),
		).toBe('Oversized line');
		expect(result.approximations).toContain(
			'A table row cannot fit a line in an empty page/column and was placed without splitting.',
		);
	});
});
