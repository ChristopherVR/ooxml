import { describe, expect, it } from 'vitest';
import { docx, p } from './test-support/compare-docs';
import { loadDocx } from './parse';
import { layoutDocumentModel } from './layout/layout';
import { MAX_GRID_SPAN, tableGrid } from './table-grid';
import { adaptDocumentModel } from './layout/adapter';
import type { LayoutTable } from './layout/input';
import type { Table } from './model';

const measurer = { widthOf: (text: string) => text.length * 6, lineHeightOf: () => 14 };

const tableWithSpan = (span: number): string =>
	`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr>` +
	`<w:tc><w:tcPr><w:gridSpan w:val="${span}"/></w:tcPr>${p('x')}</w:tc></w:tr></w:tbl>`;

describe('w:gridSpan on read', () => {
	it('keeps a span a real table can have', async () => {
		const { model } = await loadDocx(await docx(tableWithSpan(63)));
		expect((model.blocks[0] as Table).rows[0]![0]!.gridSpan).toBe(63);
	});

	it('limits a span far past any table so layout stays proportional to the document', async () => {
		const { model } = await loadDocx(await docx(tableWithSpan(2_000_000_000)));
		expect((model.blocks[0] as Table).rows[0]![0]!.gridSpan).toBe(MAX_GRID_SPAN);
		expect(layoutDocumentModel(model, measurer).pages.length).toBe(1);
	});
});

describe('wide grids', () => {
	const wide = (cells: number, span: number, rows: number): string =>
		`<w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="20"/>'.repeat(cells * span)}</w:tblGrid>` +
		`<w:tr>${`<w:tc><w:tcPr><w:gridSpan w:val="${span}"/></w:tcPr>${p('x')}</w:tc>`.repeat(cells)}</w:tr>`.repeat(
			rows,
		) +
		`</w:tbl>`;

	it('finds the cell at a grid position without a per-column cover table', async () => {
		const { model } = await loadDocx(await docx(wide(3, 400, 2)));
		const grid = tableGrid(model.blocks[0] as Table)!;
		expect(grid.columns).toBe(1_200);
		expect([0, 399, 400, 799, 800, 1_199].map((col) => grid.cellAt(1, col)?.index)).toEqual([
			0, 0, 1, 1, 2, 2,
		]);
		expect([grid.cellAt(0, -1), grid.cellAt(0, 1_200), grid.cellAt(2, 0)]).toEqual([
			undefined,
			undefined,
			undefined,
		]);
	});

	it('places wide merged cells by running column sums', async () => {
		const { model } = await loadDocx(await docx(wide(3, 400, 2)));
		const adapted = adaptDocumentModel(model).sections[0]!.blocks[0] as LayoutTable;
		const cells = adapted.rows[0]!.cells as { xPx?: number; widthPx?: number }[];
		const unit = (20 * 96) / 1_440;
		expect(cells.map((cell) => [cell.xPx, cell.widthPx])).toEqual(
			[0, 1, 2].map((i) => [expect.closeTo(i * 400 * unit, 6), expect.closeTo(400 * unit, 6)]),
		);
	});
});

describe('repeated spanning cells', () => {
	const rowXml = (texts: string[], spanAt: number): string => {
		const cells: string[] = [];
		for (let c = 0; c < texts.length; c++) {
			if (c === spanAt)
				cells.push(`<w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>${p(texts[c]!)}</w:tc>`);
			else cells.push(`<w:tc>${p(texts[c]!)}</w:tc>`);
		}
		return `<w:tr>${cells.join('')}</w:tr>`;
	};

	it('keeps the autofit widths of a short merged cell repeated on several rows', async () => {
		const spanText = 'w'.repeat(61);
		const row = rowXml(['a', 'bb', spanText, 'cccc', 'd', 'eeeeeee'], 2);
		const xml =
			`<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>` +
			`${'<w:gridCol w:w="1500"/>'.repeat(7)}</w:tblGrid>${row.repeat(5)}</w:tbl>`;
		const { model } = await loadDocx(await docx(xml));
		const table = adaptDocumentModel(model).sections[0]!.blocks[0] as LayoutTable;
		const first = table.rows[0]!.cells as { xPx?: number; widthPx?: number }[];
		const last = table.rows[4]!.cells as { xPx?: number; widthPx?: number }[];
		// Identical rows lay out identically; the repeat must not shift columns.
		expect(last.map((c) => [c.xPx, c.widthPx])).toEqual(first.map((c) => [c.xPx, c.widthPx]));
		expect(first.map((c) => Math.round((c.widthPx ?? 0) * 100) / 100)).toMatchSnapshot();
	});
});

describe('zero-span cells', () => {
	it('looks up a vertical merge below the first of two cells that share a start', async () => {
		const xml =
			`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>` +
			`<w:tr><w:tc><w:tcPr><w:gridSpan w:val="0"/><w:vMerge w:val="restart"/></w:tcPr>${p('a')}</w:tc>` +
			`<w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr>${p('b')}</w:tc><w:tc>${p('c')}</w:tc></w:tr>` +
			`<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr>${p('')}</w:tc><w:tc>${p('d')}</w:tc><w:tc>${p('e')}</w:tc></w:tr></w:tbl>`;
		const { model } = await loadDocx(await docx(xml));
		expect(layoutDocumentModel(model, measurer).pages.length).toBe(1);
	});
});

describe('TableGrid.cover', () => {
	it('stays available as a lazily built view of cellAt', async () => {
		const { model } = await loadDocx(await docx(wideCover));
		const grid = tableGrid(model.blocks[0] as Table)!;
		expect(grid.cover[1]![250]).toBe(grid.cellAt(1, 250));
		expect(grid.cover.length).toBe(2);
	});
});

const wideCover =
	`<w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="20"/>'.repeat(400)}</w:tblGrid>` +
	`<w:tr>${`<w:tc><w:tcPr><w:gridSpan w:val="200"/></w:tcPr>${p('x')}</w:tc>`.repeat(2)}</w:tr>`.repeat(
		2,
	) +
	`</w:tbl>`;
