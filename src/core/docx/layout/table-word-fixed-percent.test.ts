import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { LayoutTableBox } from './result';

// Fixed tables whose cells have percentage widths, against Word 16's PDFs
// (`__fixtures__/table-word-layout/generate.py`).
const root = new URL('../__fixtures__/table-word-layout/', import.meta.url);

async function middleWidthTwips(name: string): Promise<number> {
	const { model } = await loadDocx(new Uint8Array(readFileSync(new URL(`${name}.docx`, root))));
	const result = layoutDocumentModel(model, {
		widthOf: (text) => text.length * 7,
		lineHeightOf: () => 18,
	});
	const table = result.pages[0]!.columns[0]!.blocks.find(
		(block): block is LayoutTableBox => block.kind === 'table',
	)!;
	return table.rows[0]!.geometry![1]!.widthPx * 15;
}

describe('fixed tables with percentage cell widths', () => {
	it('w03: 20% cells of a table without a width are 394 twips wide', async () => {
		expect(await middleWidthTwips('w03-tcw-pct')).toBeCloseTo(394, -1);
	});

	it('w28: a 100% table on A4 shares its own text column (9106 twips)', async () => {
		expect(await middleWidthTwips('w28-pct-tblw-pct-a4')).toBeCloseTo(3033, -1);
	});
});
