import { describe, expect, it } from 'vitest';
import { loadDocx, saveDocx } from '../index';
import { packProbe } from '../word-spacing-docs';
import { layoutDocumentModel } from './layout';
import type { TextMeasurer } from './measure';
import { resolveTableAutofit } from './table-autofit';

// Grids saved by Word 16.0.20625 (Documents.Open, Repaginate, SaveAs2, then read
// w:tblGrid/w:gridCol). A deliberately stale grid of three 1000-twip columns, Courier
// New 11 pt, 108-twip cell margins, Letter with 1-inch margins, compatibility mode 15.
const courier: TextMeasurer = {
	widthOf: (text, font) => text.length * font.sizePx * (1229 / 2048),
	lineHeightOf: (font) => font.sizePx * 1.1328,
};

const cell = (width?: number) =>
	`<w:tc><w:tcPr>${width ? `<w:tcW w:w="${width}" w:type="dxa"/>` : ''}</w:tcPr><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>`;
const full = (left?: number, middle?: number, right?: number) =>
	`<w:tr>${cell(left)}${cell(middle)}${cell(right)}</w:tr>`;
function short(before: number, after: number, left: number, right: number, width: number) {
	const property = (name: string, count: number) =>
		count ? `<w:grid${name} w:val="${count}"/>` : '';
	const gap = (name: string, size: number) =>
		size ? `<w:w${name} w:w="${size}" w:type="dxa"/>` : '';
	return `<w:tr><w:trPr>${property('Before', before)}${property('After', after)}${gap('Before', left)}${gap('After', right)}</w:trPr>${cell(width)}</w:tr>`;
}
/** A row that starts after one column, whose width is a share of the table in 1/50 percent. */
const afterShare = (fiftieths: number, width: number) =>
	`<w:tr><w:trPr><w:gridBefore w:val="1"/><w:gridAfter w:val="1"/><w:wBefore w:w="${fiftieths}" w:type="pct"/></w:trPr>${cell(width)}</w:tr>`;
const centered = (left: number, right: number) => short(1, 1, left, right, 3000);
const preferred = full(1500, 3000, 1500);
const auto = '<w:tblW w:w="0" w:type="auto"/>';

async function checkGrid(rows: string, grid: number[], props = auto) {
	const body = `<w:tbl><w:tblPr>${props}<w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${'<w:gridCol w:w="1000"/>'.repeat(3)}</w:tblGrid>${rows}</w:tbl>`;
	const { model } = await loadDocx(await packProbe(body, undefined, 15, false));
	for (const document of [model, (await loadDocx(await saveDocx(model))).model]) {
		const table = document.blocks[0];
		const box = layoutDocumentModel(document, courier).pages[0]!.columns[0]!.blocks[0];
		if (table?.type !== 'table' || box?.kind !== 'table') throw new Error('Expected the table');
		for (const [r, row] of box.rows.entries()) {
			const start = table.rowProperties?.[r]?.gridBefore ?? 0;
			let x = grid.slice(0, start).reduce((sum, width) => sum + width, 0);
			expect(row.geometry).toHaveLength(table.rows[r]!.length);
			for (const [c, geometry] of row.geometry!.entries()) {
				const width = grid[start + c]!;
				expect(Math.round(geometry.xPx * 15)).toBe(x);
				expect(Math.round(geometry.widthPx * 15)).toBe(width);
				x += width;
			}
		}
	}
}

describe('Word AutoFit row gaps', () => {
	it('keeps automatic columns sized to their content', async () => {
		await checkGrid(full() + centered(2000, 2000), [349, 3000, 349]);
	});
	it('takes the wider of a gap and a preferred cell on either side', async () => {
		await checkGrid(preferred + centered(1000, 2000), [1500, 3000, 2000]);
		await checkGrid(centered(2000, 2000) + full(1500), [2000, 3000, 349]);
	});
	it('uses the last explicit width for each repeated gap', async () => {
		await checkGrid(preferred + centered(2500, 1000) + centered(1000, 2500), [1500, 3000, 2500]);
	});
	it('drops columns left empty by every row, including when the table grows', async () => {
		await checkGrid(centered(1500, 1500), [0, 3000, 0]);
		await checkGrid(centered(1500, 1500), [0, 6000, 0], '<w:tblW w:w="6000" w:type="dxa"/>');
	});
	it('puts a multi-column gap shortfall on its final column', async () => {
		await checkGrid(preferred + short(2, 0, 5000, 0, 1500), [1500, 3500, 1500]);
		await checkGrid(preferred + short(0, 2, 0, 5000, 1500), [1500, 3000, 2000]);
		await checkGrid(full(1500, undefined, 1500) + short(2, 0, 4500, 0, 1500), [1500, 3000, 1500]);
	});
	it('makes a percentage gap the share of the table that its column takes (Word 16)', async () => {
		// The row leaves a third column without a width of its own: it keeps the grid's 1000 twips.
		// 20% must hold the cell's 1500 twips, so the table is 7500 wide; 10% fills the page.
		await checkGrid(preferred + afterShare(1000, 3000), [1500, 4000, 2000]);
		await checkGrid(preferred + afterShare(500, 3000), [936, 5616, 2808]);
	});
	it('keeps the grid width of a gap that has none, and ignores one of zero or auto', async () => {
		const row = (gap: string) =>
			`<w:tr><w:trPr><w:gridBefore w:val="1"/><w:gridAfter w:val="1"/>${gap}</w:trPr>${cell(500)}</w:tr>`;
		const cells = full(500, 500, 500);
		await checkGrid(cells + row(''), [1000, 500, 1000]);
		await checkGrid(cells + row('<w:wBefore w:w="0" w:type="nil"/>'), [1000, 500, 1000]);
		for (const [w, type] of [
			[0, 'dxa'],
			[0, 'auto'],
			[700, 'auto'],
		] as const) {
			const gap = (name: string) => `<w:${name} w:w="${w}" w:type="${type}"/>`;
			await checkGrid(cells + row(gap('wBefore') + gap('wAfter')), [500, 500, 500]);
		}
	});
	it('ignores a share that is no width, however the model came by it', async () => {
		await checkGrid(preferred + afterShare(1e300, 3000), [1500, 3000, 1500]);
		const cells = (count: number) =>
			Array.from({ length: count }, () => ({
				paragraphs: [],
				padding: { top: 0, right: 0, bottom: 0, left: 0 },
				preferredWidthPx: 100,
			}));
		for (const share of [Number.NaN, Number.POSITIVE_INFINITY, -1]) {
			const { rows } = resolveTableAutofit(
				{
					kind: 'table',
					id: 't',
					autofit: { columns: 2 },
					rows: [
						{ cells: cells(2) },
						{ cells: cells(1), gridBefore: 1, widthBeforeFraction: share },
						{ cells: cells(1), gridBefore: 1, widthBeforePx: share },
					],
				},
				600,
				courier,
			);
			const widths = rows.map((row) => row.cells.map((cell) => Math.round(cell.widthPx!)));
			expect(widths).toEqual([[100, 100], [100], [100]]);
		}
	});
	it('gives a negative indent to an automatic table but keeps percentage widths relative to the column', async () => {
		const rows = full(4000, 4000, 4000);
		const indent = '<w:tblInd w:w="-1440" w:type="dxa"/>';
		await checkGrid(rows, [3600, 3600, 3600], auto + indent);
		await checkGrid(rows, [3120, 3120, 3120], '<w:tblW w:w="5000" w:type="pct"/>' + indent);
	});
});
