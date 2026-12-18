import { expect, test } from '@playwright/test';
import JSZip from 'jszip';
import { fileInput } from './helpers';

test('Print Layout shows the referenced page in each repeating header', async ({ page }) => {
	const zip = new JSZip();
	const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
	const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${w}" xmlns:r="${r}"><w:body>` +
			'<w:p><w:r><w:t>Opening</w:t></w:r></w:p>' +
			'<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:bookmarkStart w:id="1" w:name="SecondPage"/>' +
			'<w:r><w:t>Target</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>' +
			'<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr></w:body></w:document>',
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
			`<Relationship Id="rId1" Type="${r}/header" Target="header1.xml"/></Relationships>`,
	);
	zip.file(
		'word/header1.xml',
		`<w:hdr xmlns:w="${w}"><w:p><w:r><w:t xml:space="preserve">Target is on page </w:t></w:r>` +
			'<w:fldSimple w:instr="PAGEREF SecondPage"><w:r><w:t>9</w:t></w:r></w:fldSimple></w:p></w:hdr>',
	);
	await page.goto('/?framework=vanilla');
	await (
		await fileInput(page)
	).setInputFiles({
		name: 'header-page-reference.docx',
		mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
		buffer: await zip.generateAsync({ type: 'nodebuffer' }),
	});
	const editor = page.locator('docx-editor');
	await editor.getByRole('tab', { name: 'View', exact: true }).click();
	await editor.getByRole('combobox', { name: 'Layout view', exact: true }).selectOption('print');
	const rendered = editor.locator('.dve-print-page');
	await expect(rendered).toHaveCount(2);
	await expect(rendered.locator('.dve-print-header')).toHaveText([
		'Target is on page 2',
		'Target is on page 2',
	]);
});
