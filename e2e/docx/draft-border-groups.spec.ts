import { expect, test } from '@playwright/test';
import JSZip from 'jszip';
import { fileInput } from './helpers';
import { WORD_NS } from './field-fixtures';

// Three consecutive paragraphs with the same borders, shadow and shading, as in the report (#703).
const BOX =
	'<w:pBdr>' +
	['top', 'left', 'bottom', 'right']
		.map(
			(side) =>
				`<w:${side} w:val="single" w:sz="12" w:space="${side === 'top' || side === 'bottom' ? 1 : 4}" w:color="000000" w:shadow="1"/>`,
		)
		.join('') +
	'</w:pBdr><w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/><w:spacing w:after="0"/>';
const paragraph = (text: string, pPr = '') =>
	`<w:p><w:pPr>${pPr}</w:pPr>${text ? `<w:r><w:t>${text}</w:t></w:r>` : ''}</w:p>`;

async function boxedDocx(): Promise<Buffer> {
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
		`<w:document xmlns:w="${WORD_NS}"><w:body>${paragraph('Before')}${paragraph('', BOX)}${paragraph('BOXED HEADING', BOX)}${paragraph('', BOX)}${paragraph('After')}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'nodebuffer' });
}

test('Draft view draws paragraphs with the same borders as one shared box (#703)', async ({
	page,
}) => {
	page.on('dialog', (dialog) => void dialog.accept());
	await page.goto('/?framework=vanilla');
	await (
		await fileInput(page)
	).setInputFiles({
		name: 'draft-border-groups.docx',
		mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
		buffer: await boxedDocx(),
	});
	const editor = page.locator('docx-editor');
	await editor.getByRole('tab', { name: 'View', exact: true }).click();
	await editor.getByRole('combobox', { name: 'Layout view', exact: true }).selectOption('draft');
	await expect(editor.locator('.ProseMirror p')).toHaveCount(5);
	const boxes = await editor.locator('.ProseMirror p').evaluateAll((paragraphs) =>
		paragraphs.slice(1, 4).map((element) => {
			const style = getComputedStyle(element);
			const box = element.getBoundingClientRect();
			return {
				top: style.borderTopStyle,
				bottom: style.borderBottomStyle,
				left: style.borderLeftStyle,
				right: style.borderRightStyle,
				background: style.backgroundColor,
				shadow: style.boxShadow,
				y: box.top,
				height: box.height,
				x: box.left,
				width: box.width,
			};
		}),
	);
	expect(boxes.map(({ top, bottom }) => [top, bottom])).toEqual([
		['solid', 'none'],
		['none', 'none'],
		['none', 'solid'],
	]);
	for (const box of boxes) {
		expect([box.left, box.right]).toEqual(['solid', 'solid']);
		expect(box.background).toBe('rgb(217, 217, 217)');
		// The right shadow runs down the whole group.
		expect(box.shadow).toContain('2px 0px 0px 0px');
		expect(box.x).toBeCloseTo(boxes[0]!.x, 0);
		expect(box.width).toBeCloseTo(boxes[0]!.width, 0);
	}
	// The paragraphs touch, so the sides and shading form one box, and the bottom shadow is last.
	for (let index = 1; index < boxes.length; index++)
		expect(boxes[index]!.y).toBeCloseTo(boxes[index - 1]!.y + boxes[index - 1]!.height, 0);
	expect(boxes[2]!.shadow).toContain('2px 2px 0px 0px');
	expect(boxes[0]!.shadow).not.toContain('2px 2px');
});
