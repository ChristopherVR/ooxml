import { describe, expect, it } from 'vitest';
import { docx, p } from './test-support/compare-docs';
import { loadDocx } from './parse';
import { layoutDocumentModel } from './layout/layout';
import { MAX_GRID_SPAN } from './table-grid';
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
