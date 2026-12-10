import { expect, test } from '@playwright/test';
import JSZip from 'jszip';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';
import { editorSelectionText, fileInput } from './helpers';
import { WORD_NS } from './field-fixtures';

/**
 * A complex AUTHOR field, a simple MERGEFIELD, a content control tagged City over two words and
 * one tagged Note over two lines.
 */
const NOTE =
	'This note runs over two lines of the page, so that a block decoration has more than one line to cover from its first line to its last.';

/** A docx whose body is `body`. */
async function docx(body: string): Promise<Buffer> {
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
		`<w:document xmlns:w="${WORD_NS}"><w:body>${body}</w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'nodebuffer' });
}

const fieldsDocx = () =>
	docx(
		`<w:p><w:r><w:t xml:space="preserve">Author: </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> AUTHOR </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Ann Lee</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t xml:space="preserve"> wrote this.</w:t></w:r></w:p><w:p><w:r><w:t xml:space="preserve">Name: </w:t></w:r><w:fldSimple w:instr=" MERGEFIELD FirstName "><w:r><w:t>Bea</w:t></w:r></w:fldSimple></w:p><w:p><w:r><w:t xml:space="preserve">Lives in </w:t></w:r><w:sdt><w:sdtPr><w:id w:val="7"/><w:tag w:val="City"/></w:sdtPr><w:sdtContent><w:r><w:t>New Springfield</w:t></w:r></w:sdtContent></w:sdt><w:r><w:t xml:space="preserve"> today.</w:t></w:r></w:p><w:p><w:sdt><w:sdtPr><w:id w:val="8"/><w:tag w:val="Note"/></w:sdtPr><w:sdtContent><w:r><w:t>${NOTE}</w:t></w:r></w:sdtContent></w:sdt></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>`,
	);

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
	await expect(editor.locator('.ProseMirror')).toContainText('New Springfield');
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
	// One box per field: `Ann Lee` is two words on one line.
	await expect
		.poll(async () => (await textsUnder('.dve-print-field-shading')).sort())
		.toEqual(['Author: Ann Lee wrote this.', 'Name: Bea']);
	const grey = await fieldBoxes.first().evaluate((box) => getComputedStyle(box).backgroundColor);
	expect(grey).toBe('rgba(0, 0, 0, 0.15)');

	// A host decoration, styled from the page through its part, over the field shading.
	await page.addStyleTag({
		content: `docx-editor::part(to-check) { background: rgba(255, 0, 0, 0.3); }
			docx-editor::part(note) { background: transparent; box-shadow: -4px 0 rgb(43, 87, 154); }`,
	});
	await set('decorations', [
		{ target: { contentControlTag: 'City' }, className: 'to-check' },
		{ target: { contentControlTag: 'Country' }, className: 'to-check' },
		{ target: { contentControlTag: 'Note' }, className: 'note', box: 'block' },
	]);
	const decorated = editor.locator('.dve-print-decoration.to-check');
	// Two words on one line give one box.
	await expect
		.poll(() => textsUnder('.dve-print-decoration.to-check'))
		.toEqual(['Lives in New Springfield today.']);
	expect(await decorated.first().evaluate((box) => getComputedStyle(box).backgroundColor)).toBe(
		'rgba(255, 0, 0, 0.3)',
	);
	// A block target over two lines gives one box, from the top of its first line to the bottom
	// of its last, edge to edge of the text area.
	const block = editor.locator('.dve-print-decoration.note');
	await expect(block).toHaveCount(1);
	const gaps = await editor.evaluate((element, note) => {
		const root = element.shadowRoot!;
		const box = root.querySelector('.dve-print-decoration.note')!.getBoundingClientRect();
		const lines = [...root.querySelectorAll<HTMLElement>('.dve-print-line')]
			.filter((line) => line.textContent?.trim() && note.includes(line.textContent.trim()))
			.map((line) => line.getBoundingClientRect());
		return {
			lines: lines.length,
			edges: [
				box.top - lines[0]!.top,
				box.bottom - lines.at(-1)!.bottom,
				box.left - lines[0]!.left,
				box.right - lines[0]!.right,
			].map((gap) => Math.round(Math.abs(gap))),
		};
	}, NOTE);
	expect(gaps).toEqual({ lines: 2, edges: [0, 0, 0, 0] });
	expect(await block.evaluate((box) => getComputedStyle(box).boxShadow)).toBe(
		'rgb(43, 87, 154) -4px 0px 0px 0px',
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

const run = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const cell = (value: string) =>
	`<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p>${run(value)}</w:p></w:tc>`;

test('a block decoration over a table and the lines around it is one box', async ({ page }) => {
	await page.setViewportSize({ width: 1280, height: 900 });
	await page.goto('/?framework=vanilla');
	// A QUOTE field from Start to End whose result holds a 2x2 table.
	const table = `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell('A1')}${cell('B1')}</w:tr><w:tr>${cell('A2')}${cell('B2')}</w:tr></w:tbl>`;
	await (
		await fileInput(page)
	).setInputFiles({
		name: 'table.docx',
		mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
		buffer: await docx(
			`<w:p>${run('Before')}</w:p><w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> QUOTE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run('Start')}</w:p>${table}<w:p>${run('End')}<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p><w:p>${run('After')}</w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>`,
		),
	});
	const editor = page.locator('docx-editor');
	await expect(editor.locator('.ProseMirror')).toContainText('After');
	await editor.getByRole('tab', { name: 'View', exact: true }).click();
	await editor.getByRole('combobox', { name: 'Layout view', exact: true }).selectOption('print');
	await expect(editor.locator('.dve-canvas')).toHaveAttribute('data-document-view', 'print');
	await expect(editor.locator('.dve-print-line').first()).toBeVisible();
	await editor.evaluate((element) => {
		const host = element as DocxEditorElement;
		const id = host
			.documentModel!.blocks.flatMap((block) => (block.type === 'paragraph' ? block.runs : []))
			.find((item) => item.fieldChar === 'begin')?.fieldInstanceId;
		host.decorations = [{ target: { fieldInstanceId: id! }, className: 'span', box: 'block' }];
	});
	const block = editor.locator('.dve-print-decoration.span');
	await expect(block).toHaveCount(1);
	// The box runs from the top of Start to the bottom of End, and over the whole table.
	const gaps = await editor.evaluate((element) => {
		const root = element.shadowRoot!;
		const box = root.querySelector('.dve-print-decoration.span')!.getBoundingClientRect();
		const line = (text: string) =>
			[...root.querySelectorAll<HTMLElement>('.dve-print-line')]
				.find((item) => item.textContent?.trim() === text)!
				.getBoundingClientRect();
		const table = root.querySelector('.dve-print-table')!.getBoundingClientRect();
		return [
			box.top - line('Start').top,
			box.bottom - line('End').bottom,
			Math.min(0, table.left - box.left),
			Math.min(0, box.right - table.right),
		].map((gap) => Math.round(Math.abs(gap)));
	});
	expect(gaps).toEqual([0, 0, 0, 0]);
});
