import { expect, test } from '@playwright/test';
import JSZip from 'jszip';
import { fileInput } from './helpers';
import { WORD_NS } from './field-fixtures';

const text = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const p = (runs: string) => `<w:p>${runs}</w:p>`;
const table = (rows: string[][]) =>
	`<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid>${rows[0]!
		.map(() => '<w:gridCol w:w="2000"/>')
		.join('')}</w:tblGrid>${rows
		.map(
			(row) =>
				`<w:tr>${row.map((cell) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${p(text(cell))}</w:tc>`).join('')}</w:tr>`,
		)
		.join('')}</w:tbl>`;
const control = (id: string, tag: string, content: string) =>
	`<w:sdt><w:sdtPr><w:id w:val="${id}"/><w:tag w:val="${tag}"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const marker = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`;

/**
 * Two block controls around a table: Status between a Start and an End paragraph, and Quote whose
 * first paragraph holds only the start of a field whose result is the table.
 */
async function controlsDocx(): Promise<Buffer> {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
	);
	zip.file(
		'_rels/.rels',
		'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
	);
	const status = control(
		'5',
		'Status',
		`${p(text('Start'))}${table([
			['A1', 'B1'],
			['A2', 'B2'],
		])}${p(text('End'))}`,
	);
	const quote = control(
		'6',
		'Quote',
		`${p(`${marker('begin')}<w:r><w:instrText xml:space="preserve"> QUOTE </w:instrText></w:r>${marker('separate')}`)}${table([['C1', 'D1']])}${p(`${marker('end')}${text('Tail')}`)}`,
	);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${WORD_NS}"><w:body>${p(text('Before'))}${status}${p(text('Between'))}${quote}${p(text('After'))}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'nodebuffer' });
}

test('a block control around a table is revealed and decorated whole', async ({ page }) => {
	await page.setViewportSize({ width: 1280, height: 900 });
	await page.goto('/?framework=vanilla');
	await (
		await fileInput(page)
	).setInputFiles({
		name: 'controls.docx',
		mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
		buffer: await controlsDocx(),
	});
	const editor = page.locator('docx-editor');
	await expect(editor.locator('.ProseMirror')).toContainText('Tail');
	await editor.getByRole('tab', { name: 'View', exact: true }).click();
	await editor.getByRole('combobox', { name: 'Layout view', exact: true }).selectOption('print');
	await expect(editor.locator('.dve-canvas')).toHaveAttribute('data-document-view', 'print');
	await expect(editor.locator('.dve-print-line').first()).toBeVisible();
	/** The lines under the boxes of `selector`, once each: the boxes let the pointer through. */
	const linesUnder = (selector: string) =>
		editor.evaluate((element, css) => {
			const root = element.shadowRoot!;
			const lines = [...root.querySelectorAll<HTMLElement>(css)].map((box) => {
				const rect = box.getBoundingClientRect();
				const hit = root.elementFromPoint(rect.left + rect.width / 2, rect.top + rect.height / 2);
				return hit?.closest('.dve-print-line')?.textContent ?? '';
			});
			return [...new Set(lines)].sort();
		}, selector);

	await editor.evaluate((element) => {
		(element as unknown as { decorations: unknown }).decorations = [
			{ target: { contentControlId: '5' }, className: 'status' },
			{ target: { contentControlTag: 'Quote' }, className: 'quote' },
		];
	});
	await expect
		.poll(() => linesUnder('.dve-print-decoration.status'))
		.toEqual(['A1', 'A2', 'B1', 'B2', 'End', 'Start']);
	await expect.poll(() => linesUnder('.dve-print-decoration.quote')).toEqual(['C1', 'D1', 'Tail']);

	// reveal() highlights the cells and the paragraph after the table too.
	expect(
		await editor.evaluate((element) =>
			(element as unknown as { reveal(target: unknown): boolean }).reveal({
				contentControlTag: 'Status',
			}),
		),
	).toBe(true);
	await expect
		.poll(() => editor.locator('.dve-print-reveal-layer .dve-print-reveal').count())
		.toBeGreaterThanOrEqual(6);
});
