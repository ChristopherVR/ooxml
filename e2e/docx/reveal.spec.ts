import { expect, test } from '@playwright/test';
import JSZip from 'jszip';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';
import { fileInput } from './helpers';
import { WORD_NS } from './field-fixtures';

/** Sixty plain paragraphs, then a merge field and a content control tagged `City`, pages down. */
async function longDocx(): Promise<Buffer> {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
	);
	zip.file(
		'_rels/.rels',
		'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
	);
	const lines = Array.from(
		{ length: 60 },
		(_, index) => `<w:p><w:r><w:t>Line ${index + 1}</w:t></w:r></w:p>`,
	).join('');
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${WORD_NS}"><w:body>${lines}<w:p><w:r><w:t xml:space="preserve">Name: </w:t></w:r><w:fldSimple w:instr=" MERGEFIELD FirstName "><w:r><w:t>Ann</w:t></w:r></w:fldSimple></w:p><w:p><w:r><w:t xml:space="preserve">Lives in </w:t></w:r><w:sdt><w:sdtPr><w:id w:val="7"/><w:tag w:val="City"/></w:sdtPr><w:sdtContent><w:r><w:t>Springfield</w:t></w:r></w:sdtContent></w:sdt></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'nodebuffer' });
}

test('reveal scrolls Print Layout to a field or a content control and highlights it for a moment', async ({
	page,
}) => {
	await page.setViewportSize({ width: 1280, height: 800 });
	await page.goto('/?framework=vanilla');
	await (
		await fileInput(page)
	).setInputFiles({
		name: 'reveal.docx',
		mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
		buffer: await longDocx(),
	});
	const editor = page.locator('docx-editor');
	const canvas = editor.locator('.dve-canvas');
	await expect(editor.locator('.ProseMirror')).toContainText('Springfield');
	await editor.getByRole('tab', { name: 'View', exact: true }).click();
	await editor.getByRole('combobox', { name: 'Layout view', exact: true }).selectOption('print');
	await expect(canvas).toHaveAttribute('data-document-view', 'print');
	await expect(editor.locator('.dve-print-line').first()).toBeVisible();
	const state = () =>
		editor.evaluate((element) => {
			const host = element as DocxEditorElement;
			return { selection: host.getTextSelection(), dirty: host.dirty };
		});
	const before = await state();
	const highlight = editor.locator('.dve-print-reveal').first();

	expect(
		await editor.evaluate((element) =>
			(element as DocxEditorElement).reveal({ contentControlTag: 'City' }),
		),
	).toBe(true);
	await expect(highlight).toBeInViewport();
	await expect.poll(() => canvas.evaluate((element) => element.scrollTop)).toBeGreaterThan(0);
	expect(await state()).toEqual(before);
	await expect(editor.locator('.dve-print-reveal-layer')).toHaveCount(0, { timeout: 4000 });

	const id = await editor.evaluate(
		(element) =>
			(element as DocxEditorElement)
				.documentModel!.blocks.flatMap((block) => (block.type === 'paragraph' ? block.runs : []))
				.find((run) => run.field)!.fieldInstanceId!,
	);
	await canvas.evaluate((element) => element.scrollTo(0, 0));
	expect(
		await editor.evaluate(
			(element, fieldInstanceId) => (element as DocxEditorElement).reveal({ fieldInstanceId }),
			id,
		),
	).toBe(true);
	await expect(highlight).toBeInViewport();
	await expect.poll(() => canvas.evaluate((element) => element.scrollTop)).toBeGreaterThan(0);
	expect(
		await editor.evaluate((element) =>
			(element as DocxEditorElement).reveal({ contentControlTag: 'Country' }),
		),
	).toBe(false);
	expect(await state()).toEqual(before);
});
