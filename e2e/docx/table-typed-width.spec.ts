import { expect, test, type Page } from '@playwright/test';
import JSZip from 'jszip';
import { clickInEditor, reopenDocument } from './helpers';
import { savedDocument } from './saved-document';

const sectPr = (columns: string, width = 12240, height = 15840) =>
	`<w:sectPr><w:pgSz w:w="${width}" w:h="${height}"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>${columns}</w:sectPr>`;
const ONE = sectPr('');
const TWO = sectPr('<w:cols w:num="2" w:space="360"/>');
const THREE = sectPr('<w:cols w:num="3" w:space="360"/>');
const LANDSCAPE = sectPr('', 15840, 12240);
const ends = (section: string) => `<w:p><w:pPr>${section}</w:pPr></w:p>`;
const grid = (widths: number[], percent: number) => {
	const row = (name: string) =>
		`<w:tr>${widths.map((width, index) => `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${name}${index}</w:t></w:r></w:p></w:tc>`).join('')}</w:tr>`;
	return `<w:tbl><w:tblPr><w:tblW w:w="${percent * 50}" w:type="pct"/></w:tblPr><w:tblGrid>${widths.map((width) => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>${row('a')}${row('b')}</w:tbl>`;
};

async function packed(body: string) {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
	);
	zip.file(
		'_rels/.rels',
		'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
	);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}</w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

/** The first table's grid and cell widths in the saved file. */
async function savedWidths(page: Page) {
	const { xml } = await savedDocument(page, 'typed-width.docx');
	const all = (pattern: RegExp) => [...xml.matchAll(pattern)].map((match) => Number(match[1]));
	return { grid: all(/<w:gridCol w:w="(\d+)"/g), cells: all(/<w:tcW [^>]*w:w="(\d+)"/g) };
}

const CASES: [name: string, body: string, others: [number, number]][] = [
	['two columns', grid([1500, 1500, 1500], 100) + '<w:p/>' + TWO, [1500, 1500]],
	[
		'two columns before one',
		grid([1500, 1500, 1500], 100) + ends(TWO) + '<w:p/>' + ONE,
		[1500, 1500],
	],
	[
		'three columns before one',
		grid([960, 960, 960], 100) + ends(THREE) + '<w:p/>' + ONE,
		[960, 960],
	],
	[
		'landscape before portrait',
		grid([4320, 4320, 4320], 100) + ends(LANDSCAPE) + '<w:p/>' + ONE,
		[4320, 4320],
	],
	['half of the text', grid([1560, 1560, 1560], 50) + '<w:p/>' + ONE, [1560, 1560]],
];

for (const view of ['Draft', 'Print Layout'])
	for (const [name, body, expected] of CASES)
		test(`${view}: a typed column width keeps the other columns: ${name}`, async ({ page }) => {
			await page.setViewportSize({ width: 1700, height: 960 });
			await page.goto('/?framework=vanilla');
			await reopenDocument(page, 'typed.docx', await packed(body));
			const editor = page.locator('docx-editor');
			await editor.getByRole('tab', { name: 'View', exact: true }).click();
			await editor.getByRole('button', { name: view, exact: true }).click();
			const cells = editor.locator(
				view === 'Draft' ? '.ProseMirror td' : '.dve-print-pages .dve-print-cell',
			);
			await expect(cells).toHaveCount(6);
			await clickInEditor(cells.nth(1));
			await editor.getByRole('tab', { name: 'Table Layout', exact: true }).click();
			const width = editor.getByRole('spinbutton', { name: 'Column Width (inches)' });
			// Typed again and again, the others stay as they are.
			for (const hundredths of [75, 90, 80, 70]) {
				await width.fill(String(hundredths / 100));
				await width.press('Enter');
				const grid = [expected[0], Math.round(hundredths * 14.4), expected[1]];
				await expect.poll(() => savedWidths(page)).toEqual({ grid, cells: [...grid, ...grid] });
			}
		});
