import { loadDocx } from '../../../docx/parse';
import { layoutDocumentModel } from '../../../docx/layout/layout';
import { docx, p } from '../../../docx/test-support/compare-docs';
import type { SecurityCase } from '../case';

// A cell that claims two billion grid columns: layout allocated and walked that many positions
// for the row, so a 1 KiB part held a reader for minutes.
export const cases: readonly SecurityCase[] = [
	{
		name: 'a cell that spans billions of grid columns is limited before layout walks them',
		limits: { ms: 5_000, heapMb: 256 },
		async run() {
			const bytes = await docx(
				`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr>` +
					`<w:tc><w:tcPr><w:gridSpan w:val="2000000000"/></w:tcPr>${p('x')}</w:tc></w:tr></w:tbl>`,
			);
			const { model } = await loadDocx(bytes);
			const layout = layoutDocumentModel(model, {
				widthOf: (text: string) => text.length * 6,
				lineHeightOf: () => 14,
			});
			return { pages: layout.pages.length };
		},
		expected: { pages: 1 },
	},
];
