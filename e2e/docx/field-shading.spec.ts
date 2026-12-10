import { expect, test } from '@playwright/test';
import JSZip from 'jszip';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';
import { editorSelectionText, fileInput } from './helpers';
import { WORD_NS } from './field-fixtures';

/** A complex AUTHOR field, a simple MERGEFIELD and a content control tagged City. */
async function fieldsDocx(): Promise<Buffer> {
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
		`<w:document xmlns:w="${WORD_NS}"><w:body><w:p><w:r><w:t xml:space="preserve">Author: </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> AUTHOR </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Ann Lee</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t xml:space="preserve"> wrote this.</w:t></w:r></w:p><w:p><w:r><w:t xml:space="preserve">Name: </w:t></w:r><w:fldSimple w:instr=" MERGEFIELD FirstName "><w:r><w:t>Bea</w:t></w:r></w:fldSimple></w:p><w:p><w:r><w:t xml:space="preserve">Lives in </w:t></w:r><w:sdt><w:sdtPr><w:id w:val="7"/><w:tag w:val="City"/></w:sdtPr><w:sdtContent><w:r><w:t>Springfield</w:t></w:r></w:sdtContent></w:sdt><w:r><w:t xml:space="preserve"> today.</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'nodebuffer' });
}

test('field shading and host decorations are drawn in Print Layout, for display only', async ({
	page,
}) => {
	await page.setViewportSize({ width: 1280, height: 900 });
	await page.goto('/?framework=vanilla');
	await (
		await fileInput(page)
	).setInputFiles({
		name: 'fields.docx',
		mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
		buffer: await fieldsDocx(),
	});
	const editor = page.locator('docx-editor');
	await expect(editor.locator('.ProseMirror')).toContainText('Springfield');
	await editor.getByRole('tab', { name: 'View', exact: true }).click();
	await editor.getByRole('combobox', { name: 'Layout view', exact: true }).selectOption('print');
	await expect(editor.locator('.dve-canvas')).toHaveAttribute('data-document-view', 'print');
	await expect(editor.locator('.dve-print-line').first()).toBeVisible();
	const fieldBoxes = editor.locator('.dve-print-field-shading');
	const set = (name: 'fieldShading' | 'decorations', value: unknown) =>
		editor.evaluate(
			(element, [key, next]) => {
				(element as unknown as Record<string, unknown>)[key as string] = next;
			},
			[name, value] as const,
		);
	/** The text under the middle of each box of `selector`: the boxes let the pointer through. */
	const textsUnder = (selector: string) =>
		editor.evaluate((element, css) => {
			const root = element.shadowRoot!;
			return [...root.querySelectorAll<HTMLElement>(css)].map((box) => {
				const rect = box.getBoundingClientRect();
				const hit = root.elementFromPoint(rect.left + rect.width / 2, rect.top + rect.height / 2);
				return hit?.closest('.dve-print-line')?.textContent ?? '';
			});
		}, selector);
	const before = await editor.evaluate((element) => (element as DocxEditorElement).dirty);
	await expect(fieldBoxes).toHaveCount(0);

	await set('fieldShading', 'always');
	await expect
		.poll(async () => [...new Set(await textsUnder('.dve-print-field-shading'))].sort())
		.toEqual(['Author: Ann Lee wrote this.', 'Name: Bea']);
	const grey = await fieldBoxes.first().evaluate((box) => getComputedStyle(box).backgroundColor);
	expect(grey).toBe('rgba(0, 0, 0, 0.15)');

	// A host decoration, styled from the page through its part, over the field shading.
	await page.addStyleTag({
		content: 'docx-editor::part(to-check) { background: rgba(255, 0, 0, 0.3); }',
	});
	await set('decorations', [
		{ target: { contentControlTag: 'City' }, className: 'to-check' },
		{ target: { contentControlTag: 'Country' }, className: 'to-check' },
	]);
	const decorated = editor.locator('.dve-print-decoration.to-check');
	await expect
		.poll(() => textsUnder('.dve-print-decoration'))
		.toEqual(['Lives in Springfield today.']);
	expect(await decorated.first().evaluate((box) => getComputedStyle(box).backgroundColor)).toBe(
		'rgba(255, 0, 0, 0.3)',
	);
	await page.screenshot({ path: process.env.E2E_SHOT ?? 'test-results/field-shading.png' });

	// Neither is printed.
	await page.emulateMedia({ media: 'print' });
	await expect(fieldBoxes.first()).toBeHidden();
	await expect(decorated.first()).toBeHidden();
	await page.emulateMedia({ media: 'screen' });

	// When selected: only the field the caret is in.
	await set('fieldShading', 'selected');
	await expect(fieldBoxes).toHaveCount(0);
	const point = await editor.locator('.dve-print-line', { hasText: 'Author:' }).evaluate((node) => {
		const walker = document.createTreeWalker(node, NodeFilter.SHOW_TEXT);
		for (let text = walker.nextNode(); text; text = walker.nextNode()) {
			const at = text.textContent!.indexOf('Ann');
			if (at < 0) continue;
			const range = document.createRange();
			range.setStart(text, at + 1);
			range.setEnd(text, at + 2);
			const rect = range.getBoundingClientRect();
			return { x: rect.left, y: rect.top + rect.height / 2 };
		}
		return undefined;
	});
	await page.mouse.click(point!.x, point!.y);
	await expect
		.poll(async () => [...new Set(await textsUnder('.dve-print-field-shading'))])
		.toEqual(['Author: Ann Lee wrote this.']);
	expect(await editorSelectionText(editor)).toBe('');

	// Display only: the document is unchanged, and a target the document loses is skipped.
	expect(await editor.evaluate((element) => (element as DocxEditorElement).dirty)).toBe(before);
	await set('decorations', [{ target: { contentControlTag: 'Country' }, className: 'to-check' }]);
	await expect(decorated).toHaveCount(0);
	await set('fieldShading', 'never');
	await expect(fieldBoxes).toHaveCount(0);
});
