import { expect, test, type Page } from '@playwright/test';
import JSZip from 'jszip';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';
import { fileInput } from './helpers';
import { WORD_NS as w } from './field-fixtures';

const field = (instr: string, result: string) =>
	`<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>${result}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const text = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;

/** A year field saved as 1999, a body PAGE field saved as 7, and a field hyperlink. */
async function fieldsDocx(extra = ''): Promise<Buffer> {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
	);
	zip.file(
		'_rels/.rels',
		'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
	);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${w}"><w:body><w:p>${text('Year ')}${field('DATE \\@ "yyyy"', '1999')}${text(' page ')}${field('PAGE', '7')}${text(' see ')}${field('HYPERLINK "https://example.com/"', 'the site')}${extra}</w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'nodebuffer' });
}

async function open(page: Page, framework: string, extra = '') {
	await page.goto(`/?framework=${framework}`);
	await (
		await fileInput(page)
	).setInputFiles({
		name: 'fields.docx',
		mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
		buffer: await fieldsDocx(extra),
	});
	const editor = page.locator('docx-editor');
	await expect(editor.locator('.ProseMirror')).toContainText('Year 1999 page 7 see the site');
	return editor;
}

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid'])
	test(`${framework}: F9, Alt+F9, Ctrl+Shift+F9 and field links work as in Word`, async ({
		page,
	}) => {
		const errors: string[] = [];
		page.on('pageerror', (error) => errors.push(error.message));
		const editor = await open(page, framework);
		const body = editor.locator('.ProseMirror');
		// F9 on the field updates it; the other fields keep their saved results.
		await body.getByText('1999').click();
		await page.keyboard.press('F9');
		const year = String(new Date().getFullYear());
		await expect(body).toContainText(`Year ${year} page 7`);
		// Alt+F9 shows every field's code, and again shows the results.
		await page.keyboard.press('Alt+F9');
		await expect(body.locator('.dve-field-code-open')).toHaveCount(3);
		await expect(body.locator('.dve-field-code-hidden').first()).toBeHidden();
		await page.keyboard.press('Alt+F9');
		await expect(body.locator('.dve-field-code-open')).toHaveCount(0);
		// Ctrl+Shift+F9 turns the year field into plain text.
		await body.getByText(year).click();
		await page.keyboard.press('Control+Shift+F9');
		await expect(body).toContainText(`Year ${year} page 7`);
		await expect(body.locator('[data-field^="DATE"]')).toHaveCount(0);
		// Ctrl+click on a field hyperlink opens its address.
		const popup = page.waitForEvent('popup');
		await body.getByText('the site').click({ modifiers: ['Control'] });
		expect((await popup).url()).toBe('https://example.com/');
		// The body PAGE field follows the pagination in Print Layout.
		await editor.getByRole('tab', { name: 'View', exact: true }).click();
		await editor.getByRole('button', { name: 'Print Layout', exact: true }).click();
		await expect(editor.locator('.dve-print-page').first()).toContainText(`page 1 see`);
		expect(errors).toEqual([]);
	});

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid'])
	test(`${framework}: Update fields before printing updates them before PDF export`, async ({
		page,
	}) => {
		const editor = await open(page, framework);
		const body = editor.locator('.ProseMirror');
		await editor.locator('.dve-ribbon .file').click();
		await editor.locator('.dve-backstage .item', { hasText: 'Options' }).click();
		const dialog = editor.locator('office-ui-options-dialog');
		await dialog.getByRole('tab', { name: 'Display' }).click();
		await dialog.getByRole('checkbox', { name: 'Update fields before printing' }).check();
		await dialog.getByRole('button', { name: 'OK' }).click();
		await expect(dialog.getByRole('dialog')).toBeHidden();
		await editor.evaluate((element) =>
			(element as unknown as { exportPdf(): Promise<unknown> }).exportPdf(),
		);
		await expect(body).toContainText(`Year ${new Date().getFullYear()} page 1`);
	});

test.describe('host clock formats', () => {
	test.use({ timezoneId: 'UTC' });
	for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid'])
		test(
			framework + ': Print Layout and F9 use the same host picture for a bare TIME',
			async ({ page }) => {
				await page.clock.setFixedTime(new Date('2026-02-03T16:05:00Z'));
				const editor = await open(page, framework, text(' Time ') + field('TIME', 'saved'));
				await editor.evaluate((element) => {
					(element as DocxEditorElement).clockDefaults = { date: 'dd/MM/yyyy', time: 'HH.mm' };
				});
				const body = editor.locator('.ProseMirror');
				await expect(body).toContainText('Time saved');
				await body.getByText('saved').click();
				await page.keyboard.press('F9');
				await expect(body).toContainText('Time 16.05');
				await expect(body).toContainText('Year 1999');
				await editor.getByRole('tab', { name: 'View', exact: true }).click();
				await editor.getByRole('button', { name: 'Print Layout', exact: true }).click();
				const sheet = editor.locator('.dve-print-page').first();
				await expect(sheet).toContainText('Year 2026');
				await expect(sheet).toContainText('Time 16.05');
				await editor.evaluate((element) => {
					(element as DocxEditorElement).clockDefaults = undefined;
				});
				await expect(sheet).toContainText('Time 4:05 PM');
				await expect(body).toContainText('Time 16.05');
			},
		);
});
