import { expect, test, type Locator, type Page } from '@playwright/test';
import JSZip from 'jszip';
import { newDocument } from './helpers';

/** A PNG of `width` x `height` drawn by the browser, as base64. */
async function pngBase64(page: Page, width: number, height: number): Promise<string> {
	return page.evaluate(
		([w, h]) => {
			const canvas = document.createElement('canvas');
			canvas.width = w!;
			canvas.height = h!;
			canvas.getContext('2d')!.fillRect(0, 0, w!, h!);
			return canvas.toDataURL('image/png').split(',')[1]!;
		},
		[width, height],
	);
}

async function savedZip(editor: Locator): Promise<JSZip> {
	return JSZip.loadAsync(
		Buffer.from(
			await editor.evaluate(async (node) =>
				Array.from(await (node as unknown as { saveBytes(): Promise<Uint8Array> }).saveBytes()),
			),
		),
	);
}

async function insertPicture(editor: Locator, data: string, name: string) {
	await editor
		.locator('.dve-picture-input')
		.setInputFiles({ name, mimeType: 'image/png', buffer: Buffer.from(data, 'base64') });
}

test('Change Picture swaps the image, keeps alt text and size, undoes in one step and saves', async ({
	page,
}) => {
	const errors: string[] = [];
	page.on('pageerror', (error) => errors.push(error.message));
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	const editor = page.locator('docx-editor');
	const surface = editor.locator('.ProseMirror');
	await surface.click();
	await insertPicture(editor, await pngBase64(page, 40, 20), 'first.png');
	const picture = surface.locator('img[data-docx-image]');
	await expect(picture).toHaveCount(1);
	const before = await picture.getAttribute('src');
	await picture.click();
	await expect(editor.locator('[data-ribbon-tab="picture-format"]')).toBeVisible();
	const menu = editor.locator('select[aria-label="Change Picture"]');
	await expect(menu).toBeEnabled();
	await editor.locator('.dve-picture-change-input').setInputFiles({
		name: 'second.png',
		mimeType: 'image/png',
		buffer: Buffer.from(await pngBase64(page, 80, 40), 'base64'),
	});
	await expect(picture).not.toHaveAttribute('src', before!);
	await expect(picture).toHaveAttribute('alt', 'first');
	const box = (await picture.boundingBox())!;
	expect(box.width / box.height).toBeCloseTo(2, 0);
	const zip = await savedZip(editor);
	const media = Object.keys(zip.files).filter((name) => /^word\/media\/.+\.png$/.test(name));
	expect(media).toHaveLength(1);
	expect(await zip.file('word/document.xml')!.async('string')).toContain('descr="first"');
	const rels = await zip.file('word/_rels/document.xml.rels')!.async('string');
	expect(rels.match(/relationships\/image"/g)).toHaveLength(1);
	expect(await zip.file('[Content_Types].xml')!.async('string')).toContain('Extension="png"');
	await page.keyboard.press('Control+z');
	await expect(picture).toHaveAttribute('src', before!);
	expect(errors).toEqual([]);
});
