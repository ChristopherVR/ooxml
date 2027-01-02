import { layoutDocumentModel } from '../../../docx/layout/layout';
import { loadDocx } from '../../../docx/parse';
import { noteReference, withFootnotes } from '../../../docx/test-support/footnotes-fixture';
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

const text = (value: string, more = '', spacing = '') =>
	`<w:p><w:pPr>${spacing}</w:pPr>${value && `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`}${more}</w:p>`;

const ends = async (body: string) =>
	fewPages(await withHeaderPicture(await packProbe(body, undefined, 15, false), 300));
const endsWithNote = async (body: string) =>
	fewPages(await withFootnotes(await packProbe(body, undefined, 15, false)));

async function fewPages(bytes: Uint8Array): Promise<{ ends: boolean }> {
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
	// A footnote splits a row above the line that refers to it. A part without any text was taken
	// for progress, so the same row came back on the next page, without end.
	{
		name: 'a line taller than a page ends below a footnote and beside a merged cell',
		limits: { ms: 5_000, heapMb: 256 },
		run: () =>
			endsWithNote(
				table(
					[cell(text('x', noteReference())), cell(text('q'))],
					[
						cell(text('m'), START),
						cell(text('big', '', '<w:spacing w:line="14000" w:lineRule="exact"/>')),
					],
					[cell(text(''), ON), cell(text('d'))],
				),
			),
		expected: { ends: true },
	},
	{
		name: 'a merged cell longer than a page ends beside a nested table with a footnote',
		limits: { ms: 5_000, heapMb: 256 },
		run: () => {
			const words = 'aaaaa '.repeat(4);
			const note = `<w:p><w:r><w:t xml:space="preserve">${words}</w:t></w:r>${noteReference()}<w:r><w:t xml:space="preserve">${words}</w:t></w:r></w:p>`;
			const spaced = text('aaaaa', '', '<w:spacing w:before="400" w:after="400"/>');
			const inner = `<w:tc>${note}${spaced}${text('aaaaa').repeat(8)}</w:tc>`;
			const turned = `<w:tc><w:tcPr><w:textDirection w:val="btLr"/></w:tcPr><w:p/></w:tc>`;
			const nested = `<w:tbl><w:tblPr><w:tblCellMar><w:left w:w="150" w:type="dxa"/><w:right w:w="150" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="500"/><w:gridCol w:w="500"/></w:tblGrid><w:tr>${inner}${turned}</w:tr></w:tbl>`;
			return endsWithNote(
				table(
					[cell(text('') + nested + text('')), cell(lines(110), START)],
					[cell(text('')), cell(text(''), ON)],
				),
			);
		},
		expected: { ends: true },
	},
	{
		name: 'a merged cell with a footnote ends below header rows that fill the page',
		limits: { ms: 5_000, heapMb: 256 },
		run: async () => {
			const header = (height: string, ...cells: string[]) =>
				`<w:tr><w:trPr><w:trHeight ${height}/><w:tblHeader/></w:trPr>${cells.join('')}</w:tr>`;
			const empty = cell(text(''));
			const spaced = text('', '', '<w:spacing w:before="270" w:after="368"/>');
			const merged = cell(text('m').repeat(3) + spaced + text('r', noteReference()), START);
			const rows = table([empty, cell(text(''), ON)]).replace(
				'</w:tblGrid>',
				`</w:tblGrid>${header('w:val="2232" w:hRule="exact"', empty, empty)}${header('w:val="1043"', empty, merged)}`,
			);
			const section =
				'<w:sectPr><w:pgSz w:w="12240" w:h="8000"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
			const bytes = await withFootnotes(await packProbe(rows, section, 15, false));
			return fewPages(await withHeaderPicture(bytes, 90));
		},
		expected: { ends: true },
	},
];
