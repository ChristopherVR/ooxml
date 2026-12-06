import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { LayoutParagraphBox, LayoutTableBox } from './result';

// A floating table nested in a one-column table's cell, with a long paragraph after it
// (`__fixtures__/table-word-layout/generate.py`, n01-n08). Word 16's PDFs run the cell's text
// beside the nested table when the cell has room, on both sides when it has room on both.
const root = new URL('../__fixtures__/table-word-layout/', import.meta.url);

async function cell(name: string) {
	const { model } = await loadDocx(new Uint8Array(readFileSync(new URL(`${name}.docx`, root))));
	const result = layoutDocumentModel(model, {
		widthOf: (text) => text.length * 6,
		lineHeightOf: () => 18,
	});
	const outer = result.pages[0]!.columns[0]!.blocks.find(
		(block): block is LayoutTableBox => block.kind === 'table',
	)!;
	const row = outer.rows[0]!;
	const nested = row.cellTables![0]![0]!;
	const text = row.cells[0]!.filter((box: LayoutParagraphBox) => !box.nested);
	// Each text line's top and left edge in the cell.
	const lines = text.flatMap((box) =>
		box.lines.map((line) => ({
			top: box.yPx + line.yPx,
			left: (box.xPx ?? 0) + (line.fragments[0]?.xPx ?? 0),
			right: (box.xPx ?? 0) + Math.max(0, ...line.fragments.map((fragment) => fragment.xPx ?? 0)),
		})),
	);
	return { nested, lines };
}

describe('a floating table nested in a cell', () => {
	it('n01: runs the text after it beside it, then below it', async () => {
		const { nested, lines } = await cell('n01-nested-float-beside');
		const right = (nested.xPx ?? 0) + (nested.widthPx ?? 0);
		const beside = lines.filter((line) => line.top < nested.yPx + nested.heightPx);
		expect(beside.length).toBeGreaterThan(2);
		for (const line of beside.slice(1)) expect(line.left).toBeGreaterThan(right);
		expect(lines.at(-1)!.left).toBeLessThanOrEqual((nested.xPx ?? 0) + 1);
	});

	it('n04: a margin anchor puts it at the top of the cell, beside the text before it', async () => {
		const { nested, lines } = await cell('n04-nested-float-margin-bottom');
		expect(nested.yPx).toBeLessThan(1);
		expect(lines[0]!.left).toBeGreaterThan((nested.xPx ?? 0) + (nested.widthPx ?? 0));
	});

	it('n07: runs the text on both sides of an offset table', async () => {
		const { nested, lines } = await cell('n07-nested-float-x-offset');
		const right = (nested.xPx ?? 0) + (nested.widthPx ?? 0);
		const bothSides = lines.filter(
			(line) =>
				line.top < nested.yPx + nested.heightPx &&
				line.left < (nested.xPx ?? 0) &&
				line.right > right,
		);
		expect(bothSides.length).toBeGreaterThan(2);
		expect(nested.xPx).toBeCloseTo(2000 / 15, 0);
	});

	it('n06: keeps the text below it when the cell has no room beside it', async () => {
		const { nested, lines } = await cell('n06-nested-float-narrow');
		for (const line of lines.slice(1))
			expect(line.top).toBeGreaterThanOrEqual(nested.yPx + nested.heightPx - 1);
	});
});
