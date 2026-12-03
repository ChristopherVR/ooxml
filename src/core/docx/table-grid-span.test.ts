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
