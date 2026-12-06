import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { LayoutResult, LayoutTableBox } from './result';

// Fixtures from `__fixtures__/table-word-layout/generate.py`: Word 2010 documents (compatibility
// mode 14) with `w:doNotBreakWrappedTables` and a floating table anchored to body text, on Letter
// paper (1056 px) with 1in margins (96 px). Word 16's PDFs keep each table whole on one page.
const root = new URL('../__fixtures__/table-word-layout/', import.meta.url);

async function layout(name: string): Promise<LayoutResult> {
	const { model } = await loadDocx(new Uint8Array(readFileSync(new URL(`${name}.docx`, root))));
	return layoutDocumentModel(model, { widthOf: (text) => text.length * 7, lineHeightOf: () => 18 });
}

const tablesOn = (result: LayoutResult, page: number) =>
	result.pages[page]!.columns[0]!.blocks.filter(
		(block): block is LayoutTableBox => block.kind === 'table',
	);

describe('a floating table kept whole (doNotBreakWrappedTables, mode 14)', () => {
	it('p27: moves up to end at the bottom edge of the paper', async () => {
		const result = await layout('p27-floating-short-donotbreak-mode14');
		expect(result.pages).toHaveLength(1);
		const [table] = tablesOn(result, 0);
		expect(table!.rows).toHaveLength(40);
		expect(96 + table!.yPx + table!.heightPx).toBeCloseTo(1056, 0);
	});

	it('p28: one taller than the paper moves to the next page and starts at its top edge', async () => {
		const result = await layout('p28-floating-donotbreak-mode14');
		expect(tablesOn(result, 0)).toHaveLength(0);
		const [table] = tablesOn(result, 1);
		expect(table!.rows).toHaveLength(70);
		expect(96 + table!.yPx).toBeCloseTo(0, 0);
	});
});
