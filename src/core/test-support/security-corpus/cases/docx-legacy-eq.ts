import { loadDocx } from '../../../docx/parse';
import { layoutDocumentModel } from '../../../docx/layout/layout';
import { docx } from '../../../docx/test-support/compare-docs';
import type { SecurityCase } from '../case';

// An EQ \o field whose \s\up switch is followed by blanks and no parenthesis: two adjacent blank
// runs in the switch pattern let the matcher split the blanks every way, so a 100 KB instruction
// held layout for seconds (over the 1 s limit before the fix, 24 ms after).
export const cases: readonly SecurityCase[] = [
	{
		name: 'an EQ overstrike instruction costs layout in proportion to its length',
		limits: { ms: 1_000, heapMb: 256 },
		async run() {
			const blanks = '\t'.repeat(100_000);
			const bytes = await docx(
				'<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
					`<w:r><w:instrText xml:space="preserve">EQ \\o(\\s\\up${blanks}x</w:instrText></w:r>` +
					'<w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t>y</w:t></w:r></w:p>',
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
	{
		// Every switch nested to the depth limit, and an array of thousands of empty cells.
		name: 'nested and wide EQ switches lay out within a second',
		limits: { ms: 1_000, heapMb: 256 },
		async run() {
			const eq = (code: string) =>
				'<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
				`<w:r><w:instrText xml:space="preserve">EQ ${code}</w:instrText></w:r>` +
				'<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';
			const nested = '\\o(\\i(\\s\\up9(\\b('.repeat(5) + 'x' + ')),1,1))'.repeat(5);
			const bytes = await docx(eq(nested) + eq(`\\a\\co999(${','.repeat(8_000)}x)`));
			const { model } = await loadDocx(bytes);
			const layout = layoutDocumentModel(model, {
				widthOf: (text: string) => text.length * 6,
				lineHeightOf: () => 14,
			});
			return { pages: layout.pages.length > 0 };
		},
		expected: { pages: true },
	},
];
