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

test('Compress Pictures downsamples in the browser, keeps PNG and says how many it skipped', async ({
	page,
}) => {
	const errors: string[] = [];
	page.on('pageerror', (error) => errors.push(error.message));
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	const editor = page.locator('docx-editor');
	const surface = editor.locator('.ProseMirror');
	await surface.click();
	const noise = await page.evaluate(() => {
		const canvas = document.createElement('canvas');
		canvas.width = 1600;
		canvas.height = 800;
		const context = canvas.getContext('2d')!;
		const data = context.createImageData(1600, 800);
		for (let i = 0; i < data.data.length; i += 4) {
			data.data[i] = Math.random() * 255;
			data.data[i + 1] = Math.random() * 255;
			data.data[i + 2] = Math.random() * 255;
			data.data[i + 3] = 255;
		}
		context.putImageData(data, 0, 0);
		return canvas.toDataURL('image/png').split(',')[1]!;
	});
	await insertPicture(editor, noise, 'noise.png');
	const picture = surface.locator('img[data-docx-image]');
	await expect(picture).toHaveCount(1);
	await picture.click();
	await editor.getByRole('button', { name: 'Compress Pictures' }).click();
	const dialog = editor.locator('.dve-picture-compress-dialog');
	await expect(dialog).toBeVisible();
	await expect(dialog).toContainText('Pictures that will be compressed: 1');
	await dialog.getByLabel('E-mail (96 ppi)').check();
	await dialog.getByRole('button', { name: 'OK' }).click();
	await expect(dialog).toContainText('Pictures compressed: 1. Skipped: 0.');
	await dialog.getByRole('button', { name: 'OK' }).click();
	await expect(dialog).toBeHidden();
	const zip = await savedZip(editor);
	const media = Object.keys(zip.files).filter((name) => /^word\/media\/.+\.png$/.test(name));
	expect(media).toHaveLength(1);
	const png = await zip.file(media[0]!)!.async('uint8array');
	const width = new DataView(png.buffer, png.byteOffset).getUint32(16);
	expect(width).toBeLessThanOrEqual(700);
	expect(width).toBeGreaterThan(300);
	await page.keyboard.press('Control+z');
	await expect(picture).toBeVisible();
	expect(errors).toEqual([]);
});
