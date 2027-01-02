import { layoutDocumentModel } from '../../../docx/layout/layout';
import { loadDocx } from '../../../docx/parse';
import { withHeaderPicture } from '../../../docx/test-support/header-picture-fixture';
import { packProbe } from '../../../docx/word-spacing-docs';
import type { SecurityCase } from '../case';

const lines = (count: number, spacing = '') =>
	`<w:p><w:pPr>${spacing}</w:pPr><w:r><w:t>x</w:t></w:r></w:p>`.repeat(count);
const cell = (body: string, merge = '') =>
	`<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${merge}</w:tcPr>${body}</w:tc>`;
const table = (...rows: string[][]) =>
	`<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(rows[0]!.length)}</w:tblGrid>${rows.map((cells) => `<w:tr>${cells.join('')}</w:tr>`).join('')}</w:tbl>`;
const START = '<w:vMerge w:val="restart"/>';
const ON = '<w:vMerge/>';

async function ends(body: string): Promise<{ ends: boolean }> {
	const bytes = await withHeaderPicture(await packProbe(body, undefined, 15, false), 300);
	const { pages } = layoutDocumentModel((await loadDocx(bytes)).model, {
		widthOf: (text: string) => text.length * 6,
		lineHeightOf: () => 16,
	});
	return { ends: pages.length < 10 };
}

// A picture at the top of every page kept the table from ever being at the top of one, which is
// where a row that does not fit stays: each pass added a page and moved the row on, without end.
export const cases: readonly SecurityCase[] = [
	{
		name: 'merged cells longer than a page end below a picture in the header',
		limits: { ms: 5_000, heapMb: 256 },
		run: () =>
			ends(
				table(
					[cell(lines(130), START), cell(lines(130), START), cell(lines(1))],
					[cell(lines(1), ON), cell(lines(1), ON), cell(lines(1))],
					[cell(lines(1), ON), cell(lines(1)), cell(lines(1))],
				),
			),
		expected: { ends: true },
	},
	{
		name: 'a table row that fits on no page below a picture in the header is placed',
		limits: { ms: 5_000, heapMb: 256 },
		run: () => ends(table([cell(lines(1, '<w:spacing w:line="12000" w:lineRule="exact"/>'))])),
		expected: { ends: true },
	},
];
