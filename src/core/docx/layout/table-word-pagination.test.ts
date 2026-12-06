import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import type { Block } from '../model';
import type { LayoutParagraph, LayoutTable } from './input';
import { layoutDocument, layoutDocumentModel } from './layout';
import type { LayoutTableBox } from './result';

// Fixtures written by `__fixtures__/table-word-layout/generate.py`; each test states what Word 16's
// PDF export of the fixture shows. The measurer approximates Calibri 11 pt (13.4 pt lines).
const root = new URL('../__fixtures__/table-word-layout/', import.meta.url);

/** For each page, the first line of each table row placed there; a repeated header is marked. */
async function pages(name: string): Promise<string[][]> {
	const { model } = await loadDocx(new Uint8Array(readFileSync(new URL(`${name}.docx`, root))));
	const text = new Map<string, string>();
	const collect = (blocks: readonly Block[]): void => {
		for (const block of blocks)
			if (block.type === 'paragraph')
				text.set(block.id, block.runs.map((run) => ('text' in run ? run.text : '')).join(''));
			else if (block.type === 'table')
				for (const row of block.rows) for (const cell of row) collect(cell.paragraphs);
	};
	collect(model.blocks);
	const result = layoutDocumentModel(model, {
		widthOf: (value) => value.length * 7,
		lineHeightOf: () => 18,
	});
	return result.pages.map((page) =>
		page.columns.flatMap((column) =>
			column.blocks
				.filter((block): block is LayoutTableBox => block.kind === 'table')
				.flatMap((table) =>
					table.rows.map((row) => {
						const first = row.cells[0]?.[0];
						const label = (first && text.get(first.blockId)) ?? '';
						return row.repeated ? `${label} (repeated)` : label;
					}),
				),
		),
	);
}

describe('table rows across pages, as Word paginates them', () => {
	it('keeps following text off the page where a whole row displaces the repeated header', () => {
		// Word's PDF for Cool16066_addRowsUnderOmittedHeading.docx puts the header, the body row,
		// and the following text on separate pages. The body row paints at the top of its page.
		const paragraph = (id: string): LayoutParagraph => ({
			kind: 'paragraph',
			id,
			runs: [{ text: id }],
		});
		const table: LayoutTable = {
			kind: 'table',
			id: 'table',
			rows: [
				{
					isHeader: true,
					heightRule: 'exact',
					heightPx: 300,
					cells: [{ paragraphs: [paragraph('header')] }],
				},
				{
					cantSplit: true,
					cells: [
						{ paragraphs: Array.from({ length: 33 }, (_, index) => paragraph(`body-${index}`)) },
					],
				},
			],
		};
		const { pages: result } = layoutDocument(
			{
				sections: [
					{
						page: {
							widthPx: 800,
							heightPx: 1000,
							marginTopPx: 100,
							marginBottomPx: 100,
							marginLeftPx: 100,
							marginRightPx: 100,
						},
						blocks: [table, paragraph('after')],
					},
				],
			},
			{ widthOf: (text) => text.length * 7, lineHeightOf: () => 18 },
		);
		expect(
			result.map((page) =>
				page.columns.flatMap((column) => column.blocks.map((block) => block.blockId)),
			),
		).toEqual([['table'], ['table'], ['after']]);
		expect(result[1]?.columns[0]?.blocks[0]).toMatchObject({
			heightPx: 594,
			rows: [{ repeated: false }],
		});
	});

	it('p30: a cantSplit row that fits a page only without the header rows drops them there', async () => {
		// Word: page 2 holds L line 1-48 and no header; page 3 repeats the header.
		const laid = await pages('p30-cantsplit-fits-only-without-header');
		expect(laid[1]).toEqual(['L line 1']);
		expect(laid[2]![0]).toBe('Head A (repeated)');
	});

	it('p03: an unsplittable row taller than a page starts its page without the header', async () => {
		// Word: page 2 starts with L line 1, page 3 with the repeated header and the rest of the row.
		const laid = await pages('p03-cantsplit-taller-than-page');
		expect(laid[1]![0]).toBe('L line 1');
		expect(laid[2]!.slice(0, 2)).toEqual(['Head A (repeated)', expect.stringMatching(/^L line/)]);
	});

	it('p05/p31: an exact-height row taller than a page is never split', async () => {
		// Word: the row runs past the bottom margin on page 2 (L line 1-54) and the next rows follow
		// on page 3; with header rows, page 2 leaves them off.
		for (const name of ['p05-exact-taller-than-page', 'p31-exact-taller-than-page-with-header']) {
			const laid = await pages(name);
			expect(laid[1], name).toEqual(['L line 1']);
			expect(
				laid.flat().filter((label) => label.startsWith('L line')),
				name,
			).toHaveLength(1);
		}
	});

	it('p23: Word 2013 and later split a floating table despite doNotBreakWrappedTables', async () => {
		// Word (compatibility mode 15): rows r1-r23 on page 1, r24-r40 on page 2.
		const laid = await pages('p23-floating-short-donotbreak');
		expect(laid[0]!.length).toBeGreaterThan(0);
		expect(laid[1]!.at(-1)).toBe('r40 a');
	});
});
