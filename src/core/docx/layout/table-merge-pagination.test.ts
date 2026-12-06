import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { LayoutResult, LayoutTableBox } from './result';

// Fixtures from `__fixtures__/table-word-layout/generate.py`. Word 16's PDFs: a vertical merge
// cut by a page break shows the lines that fit beside its rows on the first page and carries the
// rest to the top of its next row on the next page; a merge taller than its rows grows the last
// row, which splits; the cut closes and reopens the merged cell's borders.
const root = new URL('../__fixtures__/table-word-layout/', import.meta.url);

async function layout(name: string): Promise<LayoutResult> {
	const { model } = await loadDocx(new Uint8Array(readFileSync(new URL(`${name}.docx`, root))));
	return layoutDocumentModel(model, { widthOf: (text) => text.length * 7, lineHeightOf: () => 18 });
}

const tableOn = (result: LayoutResult, page: number) =>
	result.pages[page]!.columns[0]!.blocks.find(
		(block): block is LayoutTableBox => block.kind === 'table',
	)!;

/** Each merged-cell text line as [page, its bottom inside the table, the table's height]. */
function mergedLines(result: LayoutResult, column: number) {
	return result.pages.flatMap((_, page) => {
		const table = tableOn(result, page);
		return table.rows.flatMap((row) => {
			const cell = row.cells[column] ?? [];
			return cell.flatMap((box) =>
				box.lines.map((line) => ({
					page,
					bottom: row.yPx + box.yPx + line.yPx + line.heightPx,
					tableHeight: table.heightPx,
				})),
			);
		});
	});
}

describe('a vertical merge across a page break', () => {
	it.each([
		['p07-vmerge-across-break', 5],
		['p08-vmerge-long-content', 20],
		['p32-vmerge-carry-and-grow', 25],
	])('%s keeps its %i lines inside the table on both pages', async (name, count) => {
		const lines = mergedLines(await layout(name), 0).filter((line) => line.bottom > 0);
		// Only the merge's lines (and the ordinary rows' one line each) sit in column 0.
		const merged = lines.slice(0);
		expect(merged.every((line) => line.bottom <= line.tableHeight + 1e-6)).toBe(true);
		expect(new Set(merged.map((line) => line.page)).size).toBe(2);
		expect(merged.length).toBeGreaterThanOrEqual(count);
	});

	it("p08: places the merge's rows on the first page and continues its text in the last one", async () => {
		// Word: v1-v5 all on page 1 beside M line 1-6; M line 7-20 on page 2, then s1-s3.
		const { model } = await loadDocx(
			new Uint8Array(readFileSync(new URL('p08-vmerge-long-content.docx', root))),
		);
		const text = new Map<string, string>();
		for (const block of model.blocks)
			if (block.type === 'table')
				for (const row of block.rows)
					for (const cell of row)
						for (const paragraph of cell.paragraphs)
							text.set(
								paragraph.id,
								paragraph.runs.map((run) => ('text' in run ? run.text : '')).join(''),
							);
		const result = await layout('p08-vmerge-long-content');
		const labels = (page: number) =>
			tableOn(result, page).rows.map((row) => text.get(row.cells[1]?.[0]?.blockId ?? '') ?? '');
		expect(labels(0).slice(-5)).toEqual(['v1 b', 'v2 b', 'v3 b', 'v4 b', 'v5 b']);
		expect(labels(1).slice(0, 2)).toEqual(['', 's1 b']);
	});

	it('p34: closes the merged cell at the break and reopens it on the next page', async () => {
		const result = await layout('p34-vmerge-shaded-middle');
		const lastOnFirst = tableOn(result, 0).rows.at(-1)!;
		expect(lastOnFirst.geometry![1]!.borders?.bottom).toBeDefined();
		const firstOnNext = tableOn(result, 1).rows[0]!;
		expect(firstOnNext.geometry![1]!.borders?.top).toBeDefined();
		expect(firstOnNext.cells[1]!.length).toBeGreaterThan(0);
	});
});
