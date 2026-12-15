import { test, expect } from '@playwright/test';
import JSZip from 'jszip';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';
import { reopenDocument } from './helpers';

/** Wide enough that the Review tab keeps its Changes group (Accept, Reject) unfolded, beside Compare. */
test.use({ viewport: { width: 2100, height: 950 } });

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
/** A 3x2 table, R1C1 to R3C2. */
async function tableDocument(): Promise<Buffer> {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
	);
	zip.file(
		'_rels/.rels',
		'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
	);
	const cell = (text: string) =>
		`<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
	const row = (r: number) => `<w:tr>${cell(`R${r}C1`)}${cell(`R${r}C2`)}</w:tr>`;
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body><w:p><w:r><w:t>Rows</w:t></w:r></w:p>` +
			'<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
			`${row(1)}${row(2)}${row(3)}</w:tbl><w:p/><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'nodebuffer' });
}

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid'])
	test(`${framework}: inserted and deleted table rows are tracked as in Word`, async ({ page }) => {
		await page.goto(`/?framework=${framework}`);
		await reopenDocument(page, 'tracked-rows.docx', await tableDocument());
		const editor = page.locator('docx-editor');
		const table = editor.locator('.dve-paper > .ProseMirror table');
		await expect(table.locator('tr')).toHaveCount(3);
		await editor.getByRole('tab', { name: 'Review', exact: true }).click();
		await editor.getByRole('button', { name: 'Track changes', exact: true }).click();

		// Delete the middle row: it stays, marked deleted, until the deletion is accepted.
		await table.locator('td', { hasText: 'R2C2' }).click();
		await editor.getByRole('tab', { name: 'Table Layout', exact: true }).click();
		await editor.getByRole('button', { name: 'Delete row', exact: true }).click();
		await expect(table.locator('tr')).toHaveCount(3);
		await expect(
			table.locator('tr').nth(1).locator('del, .dve-revision-delete').first(),
		).toBeVisible();
		// Insert a row below the first: one tracked insertion.
		await table.locator('td', { hasText: 'R1C1' }).click();
		await editor.getByRole('button', { name: 'Insert row below', exact: true }).click();
		await expect(table.locator('tr')).toHaveCount(4);

		await editor.getByRole('tab', { name: 'Review', exact: true }).click();
		const mode = editor.getByRole('combobox', { name: 'Display for review', exact: true });
		// No Markup hides the deleted row, Original the inserted one.
		await mode.selectOption('final', { force: true });
		await expect(table.locator('tr:not(.dve-revision-hidden)')).toHaveCount(3);
		await expect(table.locator('tr.dve-revision-hidden')).toContainText('R2C1');
		await mode.selectOption('original', { force: true });
		await expect(table.locator('tr.dve-revision-hidden')).toHaveCount(1);
		await expect(table.locator('tr.dve-revision-hidden')).not.toContainText('R');
		await mode.selectOption('all', { force: true });

		const bytes = async () => {
			const data = await editor.evaluate(async (element) =>
				Array.from(await (element as DocxEditorElement).saveBytes()),
			);
			return (await JSZip.loadAsync(new Uint8Array(data)))
				.file('word/document.xml')!
				.async('string');
		};
		const xml = await bytes();
		expect(xml.match(/<w:trPr>\s*<w:ins /g)).toHaveLength(1);
		expect(xml.match(/<w:trPr>\s*<w:del /g)).toHaveLength(1);

		await editor.getByRole('button', { name: 'Accept all', exact: true }).click();
		await expect(table.locator('tr')).toHaveCount(3);
		await expect(table).not.toContainText('R2C1');
		const accepted = await bytes();
		expect(accepted).not.toMatch(/<w:(?:ins|del)\b/);
	});
