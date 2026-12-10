import { expect, test } from '@playwright/test';
import JSZip from 'jszip';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';
import { fileInput } from './helpers';
import { WORD_NS } from './field-fixtures';

const control = (id: number, text: string, lock?: string) =>
	`<w:sdt><w:sdtPr><w:id w:val="${id}"/>${lock ? `<w:lock w:val="${lock}"/>` : ''}</w:sdtPr><w:sdtContent><w:r><w:t>${text}</w:t></w:r></w:sdtContent></w:sdt>`;
const line = (label: string, content: string) =>
	`<w:p><w:r><w:t xml:space="preserve">${label}: </w:t></w:r>${content}</w:p>`;

/** One open control, one locked against deletion only and one whose content is locked. */
async function templateDocx(): Promise<Buffer> {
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
		`<w:document xmlns:w="${WORD_NS}"><w:body>${line('Reference', control(1, 'A-100'))}${line('Code', control(2, 'X-42', 'sdtContentLocked'))}${line('Caption', control(3, 'Overview', 'sdtLocked'))}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'nodebuffer' });
}

test('Print Layout shades the content controls the reader can type in', async ({ page }) => {
	await page.goto('/?framework=vanilla');
	await (
		await fileInput(page)
	).setInputFiles({
		name: 'template.docx',
		mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
		buffer: await templateDocx(),
	});
	const editor = page.locator('docx-editor');
	await expect(editor.locator('.ProseMirror')).toContainText('Overview');
	await editor.getByRole('tab', { name: 'View', exact: true }).click();
	await editor.getByRole('combobox', { name: 'Layout view', exact: true }).selectOption('print');
	await expect(editor.locator('.dve-canvas')).toHaveAttribute('data-document-view', 'print');
	await expect(editor.locator('.dve-print-line').first()).toBeVisible();
	const shading = editor.locator('.dve-print-editable-control');
	await expect(shading).toHaveCount(0);

	const set = (name: 'highlightEditableControls' | 'readOnly', value: boolean) =>
		editor.evaluate((element, [key, on]) => ((element as DocxEditorElement)[key] = on), [
			name,
			value,
		] as const);
	await set('highlightEditableControls', true);
	await expect(shading.first()).toBeVisible();
	// The line under each box: the shading lets the pointer through, so the hit is the page text.
	const shadedLines = () =>
		editor.evaluate((element) => {
			const root = (element.shadowRoot ?? document) as Document | ShadowRoot;
			const boxes = [...root.querySelectorAll<HTMLElement>('.dve-print-editable-control')];
			return boxes.map((box) => {
				const rect = box.getBoundingClientRect();
				const hit = root.elementFromPoint(rect.left + rect.width / 2, rect.top + rect.height / 2);
				return hit?.closest('.dve-print-line')?.textContent ?? '';
			});
		});
	await expect
		.poll(async () => [...new Set(await shadedLines())].sort())
		.toEqual(['Caption: Overview', 'Reference: A-100']);

	// A fill that locks the caption's content takes its shading away.
	await editor.evaluate((element) => {
		const host = element as DocxEditorElement;
		const model = structuredClone(host.documentModel!);
		for (const block of model.blocks)
			if (block.type === 'paragraph')
				for (const run of block.runs)
					if (run.contentControl?.id === '3') run.contentControl.lock = 'sdtContentLocked';
		host.applyDocumentModel(model);
	});
	await expect.poll(async () => [...new Set(await shadedLines())]).toEqual(['Reference: A-100']);

	await set('readOnly', true);
	await expect(shading).toHaveCount(0);
	await set('readOnly', false);
	await expect(shading.first()).toBeVisible();
	await set('highlightEditableControls', false);
	await expect(shading).toHaveCount(0);
});
