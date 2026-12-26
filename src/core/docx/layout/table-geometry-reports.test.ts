import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { LayoutResult, LayoutTableBox } from './result';

/** Fixtures from generate-table-geometry.mjs, following the parameters of the reports. */
async function layout(name: string): Promise<LayoutResult> {
	const bytes = await readFile(
		new URL(`./fixtures/word-layout-reports/${name}.docx`, import.meta.url),
	);
	const loaded = await loadDocx(new Uint8Array(bytes));
	return layoutDocumentModel(loaded.model, {
		widthOf: (text) => text.length * 5,
		lineHeightOf: () => 16,
	});
}
const tables = (result: LayoutResult, page = 0): LayoutTableBox[] =>
	result.pages[page]!.columns[0]!.blocks.filter(
		(block): block is LayoutTableBox => block.kind === 'table',
	);
const pt = (px: number) => px * 0.75;

// Text area: A4 with 1417 twip margins is 9072 twips (453.6 pt) wide.
it('#387: a centred or right-aligned table wider than the text area overhangs the margins', async () => {
	const [centred, centredMore, right] = tables(await layout('wide-tables-centered-right'));
	// Word 16.0.20625: edge 10.6 pt left of the margin, then 35.7 pt, then 20.6 pt (the text of the
	// last cell ends on the margin, so its 0.5 pt cell margin is outside).
	expect(pt(centred!.xPx!)).toBeCloseTo(-10.575, 1);
	expect(pt(centredMore!.xPx!)).toBeCloseTo(-35.7, 1);
	expect(pt(right!.xPx!)).toBeCloseTo(-20.65, 1);
});

it('#387 control: tables narrower than the text area keep their positions', async () => {
	const [centred, right] = tables(await layout('narrow-tables-control'));
	expect(pt(centred!.xPx!)).toBeCloseTo(1.8, 1);
	// 54.07 pt in Word.
	expect(pt(right!.xPx!)).toBeCloseTo(54.1, 1);
});

it.each([
	['row-height-at-least-with-borders-sz6', 50.78],
	['row-height-at-least-with-borders-sz24', 53.04],
	['row-height-at-least-no-borders', 50],
])('#405: %s steps %s pt per row', async (name, pitch) => {
	const [table] = tables(await layout(name));
	for (let index = 1; index < table!.rows.length; index++)
		expect(
			pt(table!.rows[index]!.yPx - table!.rows[index - 1]!.yPx),
			name + ' row ' + index,
		).toBeCloseTo(pitch, 0);
});

it.each(['table-borders-no-insidev', 'cell-borders-top-bottom', 'table-borders-with-insidev'])(
	'#413: %s makes room for the horizontal borders like the insideV control',
	async (name) => {
		const [table] = tables(await layout(name));
		// 3 pt borders: each row holds its top border, the table also holds the bottom one.
		expect(table!.rows.map((row) => row.heightPx)).toEqual([20, 24]);
		expect(table!.heightPx).toBe(44);
	},
);

it('#413: thin borders in a table without insideV take their width too', async () => {
	const [table] = tables(await layout('table-borders-no-insidev-thin'));
	expect(table!.heightPx).toBeCloseTo(32 + 1 + 1, 6);
});

it('#407: a row moved whole to a new page keeps the space before its first paragraph', async () => {
	const withSpace = await layout('row-at-page-top-space-before');
	const control = await layout('row-at-page-top-no-space-before');
	const first = (result: LayoutResult) => tables(result, 1)[0]!.rows[0]!.cells[0]![0]!.yPx;
	// 100 twips = 5 pt of space before, kept at the top of page two as on page one.
	expect(pt(first(withSpace) - first(control))).toBeCloseTo(5, 3);
	expect(first(withSpace)).toBe(tables(withSpace)[0]!.rows[0]!.cells[0]![0]!.yPx);
	// The row keeps its minimum height (4600 twips = 230 pt plus the border) on the new page.
	expect(pt(tables(withSpace, 1)[0]!.rows[0]!.heightPx)).toBeGreaterThanOrEqual(230);
});
