import { expect, test, type Locator, type Page } from '@playwright/test';
import JSZip from 'jszip';
import { fileInput } from './helpers';

test.use({ viewport: { width: 2000, height: 1300 } });

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="${R}"`;
const PNG =
	'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

/** A picture of 200 x 100 pixels. */
const picture = (id: number, xfrm = '') =>
	`<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="1905000" cy="952500"/><wp:docPr id="${id}" name="Picture ${id}"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name=""/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm ${xfrm}><a:off x="0" y="0"/><a:ext cx="1905000" cy="952500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const text = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const rel = (id: string, type: string, target: string) =>
	`<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"/>`;
const rels = (content: string) =>
	`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${content}</Relationships>`;

async function fixture(): Promise<Buffer> {
	const zip = new JSZip();
	const image = rel('rId1', 'image', 'media/image1.png');
	zip.file(
		'word/document.xml',
		`<w:document ${NS}><w:body><w:p>${text('Turned ')}${picture(1, 'rot="1800000" flipH="1"')}<w:r><w:footnoteReference w:id="2"/></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rIdH"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="2880" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		rels(
			image +
				rel('rIdH', 'header', 'header1.xml') +
				rel('rIdN', 'footnotes', 'footnotes.xml') +
				rel('rIdS', 'settings', 'settings.xml'),
		),
	);
	zip.file(
		'word/settings.xml',
		`<w:settings ${NS}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`,
	);
	zip.file('word/header1.xml', `<w:hdr ${NS}><w:p>${text('Head ')}${picture(2)}</w:p></w:hdr>`);
	zip.file(
		'word/footnotes.xml',
		`<w:footnotes ${NS}><w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r>${text(' Note ')}${picture(3)}</w:p></w:footnote></w:footnotes>`,
	);
	for (const part of ['header1', 'footnotes']) zip.file(`word/_rels/${part}.xml.rels`, rels(image));
	zip.file('word/media/image1.png', PNG, { base64: true });
	return zip.generateAsync({ type: 'nodebuffer' });
}

async function open(page: Page): Promise<Locator> {
	page.on('dialog', (dialog) => void dialog.accept());
	await page.goto('/?framework=vanilla');
	await (
		await fileInput(page)
	).setInputFiles({
		name: 'pictures.docx',
		mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
		buffer: await fixture(),
	});
	const editor = page.locator('docx-editor');
	await expect(editor.locator('.ProseMirror').first()).toContainText('Turned');
	await editor.getByRole('tab', { name: 'View', exact: true }).click();
	await editor.getByRole('button', { name: 'Print Layout', exact: true }).click();
	await expect(editor.locator('.dve-print-footnote').first()).toBeVisible();
	return editor;
}

const storyEditor = (editor: Locator) => editor.locator('.dve-header-footer-editor');

async function openHeader(page: Page, editor: Locator) {
	const box = (await editor.locator('.dve-print-header').first().boundingBox())!;
	await page.mouse.dblclick(box.x + 10, box.y + box.height - 6);
	await expect(storyEditor(editor)).toBeVisible();
}

/** Crop, a drag of `handle` by (dx, dy), and Enter. */
async function crop(page: Page, editor: Locator, handle: string, dx: number, dy: number) {
	await editor
		.locator('[data-ribbon-tab="picture-format"]')
		.getByRole('button', { name: 'Crop', exact: true })
		.click();
	const box = (await editor.locator(`.dve-crop-overlay ${handle}`).boundingBox())!;
	const [x, y] = [box.x + box.width / 2, box.y + box.height / 2];
	await page.mouse.move(x, y);
	await page.mouse.down();
	await page.mouse.move(x + dx, y + dy, { steps: 4 });
	await page.mouse.up();
	await page.keyboard.press('Enter');
	await expect(editor.locator('.dve-crop-overlay')).toHaveCount(0);
}

async function savedPart(editor: Locator, part: string): Promise<string> {
	const bytes = await editor.evaluate(async (node) =>
		Array.from(await (node as unknown as { saveBytes(): Promise<Uint8Array> }).saveBytes()),
	);
	return (await JSZip.loadAsync(Buffer.from(bytes))).file(part)!.async('string');
}

test('a header picture is cropped with the handles and wrapped on its page', async ({ page }) => {
	const editor = await open(page);
	await openHeader(page, editor);
	const picture = storyEditor(editor).locator('.dve-picture');
	await picture.click();
	await editor.getByRole('tab', { name: 'Picture Format', exact: true }).click();
	await crop(page, editor, '.dve-crop-r', -50, 0);
	// The header stays open for the next command.
	await expect(storyEditor(editor)).toBeVisible();
	await picture.click({ button: 'right' });
	await editor
		.locator('office-ui-context-menu')
		.getByRole('menuitemcheckbox', { name: 'Square', exact: true })
		.click();
	await expect(storyEditor(editor)).toBeVisible();
	await page.keyboard.press('Escape');
	await expect(storyEditor(editor)).toHaveCount(0);
	const drawn = editor.locator('.dve-print-float[data-story="header"]').first();
	await expect(drawn).toBeVisible();
	const xml = await savedPart(editor, 'word/header1.xml');
	expect(xml).toMatch(/<a:srcRect r="2[45]\d{3}"\/>/);
	expect(xml).toMatch(/<wp:anchor[\s\S]*<wp:wrapSquare/);
	// Edited again, the picture is drawn by the open editor only.
	await openHeader(page, editor);
	await expect(drawn).toBeHidden();
	await page.keyboard.press('Escape');
	await expect(drawn).toBeVisible();
});

test('a floating header picture is dragged, sized and nudged on its page', async ({ page }) => {
	const editor = await open(page);
	await openHeader(page, editor);
	const picture = storyEditor(editor).locator('.dve-picture');
	await picture.click({ button: 'right' });
	await editor
		.locator('office-ui-context-menu')
		.getByRole('menuitemcheckbox', { name: 'Square', exact: true })
		.click();
	const handles = editor.locator('.dve-print-page > .dve-print-float-frame [data-float-handle]');
	await expect(handles).toHaveCount(8);
	// Every change replaces the handles a frame later, so one can go between being found and measured.
	const box = async (target: Locator) => {
		let found = await target.boundingBox();
		await expect.poll(async () => (found ??= await target.boundingBox())).not.toBeNull();
		return found!;
	};
	const drag = async (from: { x: number; y: number }, dx: number, dy: number) => {
		await page.mouse.move(from.x, from.y);
		await page.mouse.down();
		await page.mouse.move(from.x + dx, from.y + dy, { steps: 4 });
		await page.mouse.up();
	};
	const start = await box(picture);
	await drag({ x: start.x + 80, y: start.y + 40 }, 60, 10);
	await expect.poll(async () => Math.round((await box(picture)).x - start.x)).toBe(60);
	await page.keyboard.press('ArrowRight');
	await expect.poll(async () => Math.round((await box(picture)).x - start.x)).toBe(66);
	const grip = editor.locator('[data-float-handle="e"]');
	// The handle has followed the picture to its new place.
	await expect
		.poll(async () => {
			const [handle, edge] = [await box(grip), await box(picture)];
			return Math.abs(handle.x + handle.width / 2 - edge.x - edge.width);
		})
		.toBeLessThan(2);
	const east = await box(grip);
	await drag({ x: east.x + east.width / 2, y: east.y + east.height / 2 }, 40, 0);
	await expect.poll(async () => Math.round((await box(picture)).width)).toBe(240);
	// Undo takes back the last of them and leaves the header open on its page.
	await page.keyboard.press('Control+z');
	await expect.poll(async () => Math.round((await box(picture)).width)).toBe(200);
	await expect(storyEditor(editor)).toBeVisible();
	await expect(handles).toHaveCount(8);
	await page.keyboard.press('Escape');
	expect(await savedPart(editor, 'word/header1.xml')).toMatch(
		/<wp:positionH[^>]*><wp:posOffset>(?!0<)\d+<\/wp:posOffset>/,
	);
});

test('a footnote picture is cropped and stays in line with the text', async ({ page }) => {
	const editor = await open(page);
	const note = editor.locator('.dve-print-footnote .dve-print-line span', { hasText: 'Note' });
	const box = (await note.first().boundingBox())!;
	await page.mouse.click(box.x + box.width - 2, box.y + box.height / 2);
	const picture = storyEditor(editor).locator('.dve-picture');
	await picture.click();
	await editor.getByRole('tab', { name: 'Picture Format', exact: true }).click();
	await crop(page, editor, '.dve-crop-l', 40, 0);
	await picture.click({ button: 'right' });
	const square = editor
		.locator('office-ui-context-menu')
		.getByRole('menuitemcheckbox', { name: 'Square', exact: true });
	await expect(square).toHaveAttribute('aria-disabled', 'true');
	await expect(square).toHaveAttribute('title', /footnotes and endnotes/);
	await page.keyboard.press('Escape');
	const xml = await savedPart(editor, 'word/footnotes.xml');
	expect(xml).toMatch(/<a:srcRect l="(19|20)\d{3}"\/>/);
	expect(xml).toContain('<wp:inline');
});

test('the crop handles turn with a rotated and flipped picture on the page', async ({ page }) => {
	const editor = await open(page);
	await editor.locator('.dve-print-column .dve-print-picture').first().click();
	await editor.getByRole('tab', { name: 'Picture Format', exact: true }).click();
	// Flipped, its right side is on the left of the screen, turned by 30 degrees.
	const angle = Math.PI / 6;
	await crop(page, editor, '.dve-crop-r', 50 * Math.cos(angle), 50 * Math.sin(angle));
	expect(await savedPart(editor, 'word/document.xml')).toMatch(/<a:srcRect r="2[45]\d{3}"\/>/);
});

test('the wrap points of a header picture are dragged, added and removed', async ({ page }) => {
	const editor = await open(page);
	await openHeader(page, editor);
	await storyEditor(editor).locator('.dve-picture').click({ button: 'right' });
	const menu = editor.locator('office-ui-context-menu');
	await menu.getByRole('menuitemcheckbox', { name: 'Square', exact: true }).click();
	await storyEditor(editor).locator('.dve-picture').click({ button: 'right' });
	await menu.getByRole('menuitem', { name: 'Edit Wrap Points', exact: true }).click();
	const point = (index: number, count: number) =>
		editor.getByRole('button', { name: `Wrap point ${index} of ${count}`, exact: true });
	await expect(point(1, 4)).toBeFocused();
	const box = (await point(1, 4).boundingBox())!;
	await page.mouse.move(box.x + 5, box.y + 5);
	await page.mouse.down();
	await page.mouse.move(box.x + 55, box.y + 5, { steps: 4 });
	await page.mouse.up();
	await page.keyboard.press('Insert');
	await expect(point(2, 5)).toBeFocused();
	await page.keyboard.press('Shift+Tab');
	await page.keyboard.press('Shift+Tab');
	await expect(point(5, 5)).toBeFocused();
	await page.keyboard.press('Delete');
	await expect(point(4, 4)).toBeFocused();
	// Escape ends the points and leaves the header open.
	await page.keyboard.press('Escape');
	await expect(editor.locator('.dve-wrap-point')).toHaveCount(0);
	await expect(storyEditor(editor)).toBeVisible();
	await page.keyboard.press('Escape');
	expect(await savedPart(editor, 'word/header1.xml')).toMatch(
		/<wp:wrapTight [^>]*><wp:wrapPolygon edited="1"><wp:start x="5\d{3}" y="0"\/><wp:lineTo x="2\d{3}" y="10800"\/><wp:lineTo x="0" y="21600"\/><wp:lineTo x="21600" y="21600"\/><wp:lineTo x="5\d{3}" y="0"\/><\/wp:wrapPolygon>/,
	);
});
