import { test, expect } from '@playwright/test';
import JSZip from 'jszip';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';
import { fileInput } from './helpers';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const D = 'w:date="2026-12-06T10:00:00Z"';
/** Ann made "Bold" bold and inserted "more"; Ben inserted "added"; Ann shaded a table cell. */
async function reviewDocument(): Promise<Buffer> {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
	);
	zip.file(
		'_rels/.rels',
		'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
	);
	const cell = (text: string, props = '') =>
		`<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${props}</w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>` +
			`<w:p><w:r><w:rPr><w:b/><w:rPrChange w:id="1" w:author="Ann" ${D}><w:rPr/></w:rPrChange></w:rPr><w:t xml:space="preserve">Bold </w:t></w:r>` +
			`<w:ins w:id="2" w:author="Ben" ${D}><w:r><w:t xml:space="preserve">added </w:t></w:r></w:ins>` +
			`<w:ins w:id="3" w:author="Ann" ${D}><w:r><w:t>more</w:t></w:r></w:ins></w:p>` +
			'<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
			`<w:tr>${cell('A1', `<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/><w:tcPrChange w:id="4" w:author="Ann" ${D}><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr></w:tcPrChange>`)}${cell('B1')}</w:tr>` +
			'</w:tbl><w:p/><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>',
	);
	return zip.generateAsync({ type: 'nodebuffer' });
}

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid'])
	test(`${framework}: Show Markup, balloons and formatting-only Accept follow Word`, async ({
		page,
	}) => {
		await page.setViewportSize({ width: 2400, height: 1000 });
		await page.goto(`/?framework=${framework}`);
		await (
			await fileInput(page)
		).setInputFiles({
			name: 'review-markup.docx',
			mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
			buffer: await reviewDocument(),
		});
		const editor = page.locator('docx-editor');
		const body = editor.locator('.dve-paper > .ProseMirror');
		await expect(body).toContainText('Bold added more');
		const balloons = body.locator('.dve-format-balloon');
		await expect(balloons).toHaveText(['Formatted: Font: Bold', 'Formatted Table']);
		await expect(body.locator('table.dve-revision-table')).toHaveCount(1);
		await editor.getByRole('tab', { name: 'Review', exact: true }).click();
		const showMarkup = editor.locator('select[aria-label="Show markup"]');
		await expect(showMarkup.locator('option')).toHaveText([
			'Formatting',
			'All reviewers',
			'Ann',
			'Ben',
		]);

		// Show Markup > Formatting off hides the formatting marks; on again shows them.
		await showMarkup.selectOption('formatting');
		await expect(balloons).toHaveCount(0);
		await expect(body.locator('.dve-revision-format-markup')).toHaveCount(0);
		await showMarkup.selectOption('formatting');
		await expect(balloons).toHaveCount(2);

		// Specific People: Ben's insertion shows unmarked.
		await showMarkup.selectOption('author:Ben');
		await expect(body.locator('.dve-revision-unshown')).toHaveText('added ');
		await expect(showMarkup.locator('option[value="author:Ben"]')).toHaveAttribute(
			'data-checked',
			'false',
		);

		// Accept All Formatting resolves the bold and the table change, and leaves the insertions.
		await editor.locator('select[aria-label="Accept options"]').selectOption('acceptFormatting');
		await expect(balloons).toHaveCount(0);
		await expect(body.locator('table.dve-revision-table')).toHaveCount(0);
		const kinds = () =>
			editor.evaluate((el) => {
				const model = (el as DocxEditorElement).documentModel!;
				const paragraph = model.blocks[0] as { runs: { text: string; revision?: unknown }[] };
				return paragraph.runs.filter((run) => run.revision).map((run) => run.text);
			});
		expect(await kinds()).toEqual(['added ', 'more']);

		// Reject All Changes Shown leaves the hidden reviewer's insertion.
		await editor.locator('select[aria-label="Reject options"]').selectOption('rejectShown');
		await expect(body).toContainText('Bold added');
		await expect(body).not.toContainText('more');
		expect(await kinds()).toEqual(['added ']);

		const bytes = await editor.evaluate(async (el) =>
			Array.from(await (el as DocxEditorElement).saveBytes()),
		);
		const xml = await (
			await JSZip.loadAsync(new Uint8Array(bytes))
		)
			.file('word/document.xml')!
			.async('string');
		expect(xml).toMatch(/<w:ins [^>]*w:author="Ben"/);
		expect(xml).not.toMatch(/rPrChange|tcPrChange|w:author="Ann"/);
	});
