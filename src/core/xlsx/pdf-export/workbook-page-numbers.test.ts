// Excel numbers the pages of a workbook export on from one sheet to the next, and `&N` counts the
// pages of the whole export. Expected footers are those of Excel 16's PDF export of the same
// packages (`Workbook.ExportAsFixedFormat`).
import { openPdf } from '../../pdf';
import { loadXlsx } from '../read';
import { miniPackage, ws } from '../write/mini-package-fixtures';
import { exportXlsxPdf } from './index';

/** One sheet per entry: its page count, each page one row ended by a manual break. */
async function footers(sheets: { pages: number; firstPageNumber?: number }[]) {
	const workbook = await loadXlsx(
		await miniPackage({
			sheets: sheets.map(({ pages, firstPageNumber }, i) => {
				const rows = Array.from(
					{ length: pages },
					(_, r) =>
						`<row r="${r + 1}"><c r="A${r + 1}" t="inlineStr"><is><t>S${i + 1}R${r + 1}</t></is></c></row>`,
				).join('');
				const breaks = Array.from(
					{ length: pages - 1 },
					(_, r) => `<brk id="${r + 1}" max="16383" man="1"/>`,
				).join('');
				const first =
					firstPageNumber === undefined
						? ''
						: ` firstPageNumber="${firstPageNumber}" useFirstPageNumber="1"`;
				return {
					name: `S${i + 1}`,
					xml: ws(
						rows,
						'',
						'<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' +
							`<pageSetup paperSize="9" orientation="portrait"${first}/>` +
							`<headerFooter><oddFooter>&amp;CS${i + 1} &amp;P/&amp;N</oddFooter></headerFooter>` +
							(pages > 1 ? `<rowBreaks count="${pages - 1}">${breaks}</rowBreaks>` : ''),
					),
				};
			}),
		}),
	);
	const pdf = await openPdf((await exportXlsxPdf(workbook)).bytes);
	const texts: string[] = [];
	for (let index = 0; index < pdf.pageCount; index++)
		texts.push(
			(await pdf.page(index)).spans
				.map((span) => span.text)
				.filter((text) => !/^S\dR/.test(text))
				.join(' '),
		);
	return texts;
}

describe('page numbers of a workbook export', () => {
	it('numbers on across sheets and counts every page', async () => {
		expect(await footers([{ pages: 2 }, { pages: 1 }, { pages: 2 }])).toEqual([
			'S1 1/5',
			'S1 2/5',
			'S2 3/5',
			'S3 4/5',
			'S3 5/5',
		]);
	});

	it('restarts at a first page number and numbers the next sheets on from it', async () => {
		expect(await footers([{ pages: 2 }, { pages: 2, firstPageNumber: 10 }, { pages: 1 }])).toEqual([
			'S1 1/5',
			'S1 2/5',
			'S2 10/5',
			'S2 11/5',
			'S3 12/5',
		]);
	});

	it('gives no number to a sheet that prints no page', async () => {
		expect(await footers([{ pages: 1 }, { pages: 0 }, { pages: 1 }])).toEqual(['S1 1/2', 'S3 2/2']);
	});
});
