import { expect, test, type Page } from '@playwright/test';
import JSZip from 'jszip';
import { newDocument } from './helpers';

/** A document with one picture: a dark disc on a plain light ground. */
async function documentWithPicture(page: Page) {
	const errors: string[] = [];
	page.on('pageerror', (error) => errors.push(error.message));
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	const editor = page.locator('docx-editor');
	const surface = editor.locator('.ProseMirror');
	await surface.click();
	const data = await page.evaluate(() => {
		const canvas = document.createElement('canvas');
		canvas.width = 200;
		canvas.height = 100;
		const context = canvas.getContext('2d')!;
		context.fillStyle = '#e8f0ff';
		context.fillRect(0, 0, 200, 100);
		context.fillStyle = '#803010';
		context.arc(100, 50, 30, 0, 7);
		context.fill();
		return canvas.toDataURL('image/png').split(',')[1]!;
	});
	await editor.locator('.dve-picture-input').setInputFiles({
		name: 'disc.png',
		mimeType: 'image/png',
		buffer: Buffer.from(data, 'base64'),
	});
	const picture = surface.locator('img[data-docx-image]');
	await expect(picture).toHaveCount(1);
	await picture.click();
	const saved = async () =>
		JSZip.loadAsync(
			Buffer.from(
				await editor.evaluate(async (node) =>
					Array.from(await (node as unknown as { saveBytes(): Promise<Uint8Array> }).saveBytes()),
				),
			),
		);
	return { editor, picture, saved, errors };
}
const mediaOf = (zip: JSZip) =>
	Object.keys(zip.files).filter((name) => /^word\/media\/.+\.png$/.test(name));

test('Remove Background keeps the subject, saves the original beside it and resets', async ({
	page,
}) => {
	const { editor, picture, saved, errors } = await documentWithPicture(page);
	const before = await picture.getAttribute('src');
	await editor.getByRole('button', { name: 'Remove Background' }).click();
	const dialog = editor.locator('.dve-picture-removal-dialog');
	const keep = dialog.getByRole('button', { name: 'Keep Changes' });
	await expect(keep).toBeEnabled();
	await keep.click();
	await expect(dialog).toBeHidden();
	await expect(picture).not.toHaveAttribute('src', before!);
	const alpha = await picture.evaluate(async (node) => {
		const image = node as HTMLImageElement;
		await image.decode();
		const canvas = document.createElement('canvas');
		canvas.width = image.naturalWidth;
		canvas.height = image.naturalHeight;
		const context = canvas.getContext('2d')!;
		context.drawImage(image, 0, 0);
		const at = (x: number, y: number) => context.getImageData(x, y, 1, 1).data[3]!;
		return [at(2, 2), at(100, 50)];
	});
	expect(alpha[0]).toBeLessThan(20);
	expect(alpha[1]).toBeGreaterThan(235);
	const zip = await saved();
	expect(mediaOf(zip)).toHaveLength(2);
	expect(await zip.file('word/document.xml')!.async('string')).toContain('backgroundRemoval');
	await picture.click();
	await editor.getByRole('button', { name: 'Reset Picture', exact: true }).click();
	expect(mediaOf(await saved())).toHaveLength(1);
	expect(errors).toEqual([]);
});

test('Picture Look draws saturation and an artistic effect as one undo step', async ({ page }) => {
	const { editor, picture, saved, errors } = await documentWithPicture(page);
	const before = await picture.getAttribute('src');
	await editor.getByRole('button', { name: 'Picture Look' }).click();
	const dialog = editor.locator('.dve-picture-look-dialog');
	await dialog.locator('[data-picture-look="saturation"]').selectOption('0');
	await dialog.locator('[data-picture-look="artistic"]').selectOption('artisticBlur');
	await dialog.locator('[data-picture-look="softEdge"]').selectOption({ index: 1 });
	await dialog.getByRole('button', { name: 'OK' }).click();
	await expect(dialog).toBeHidden();
	const xml = await (await saved()).file('word/document.xml')!.async('string');
	expect(xml).toContain('artisticBlur');
	expect(xml).toContain('softEdge');
	await editor.locator('.ProseMirror').press('Control+z');
	await expect(picture).toHaveAttribute('src', before!);
	expect(errors).toEqual([]);
});

test('galleries and Picture Look show an entry on the picture without changing the document', async ({
	page,
}) => {
	const { editor, picture, saved, errors } = await documentWithPicture(page);
	const before = await picture.getAttribute('src');
	const view = editor.locator('.ProseMirror .dve-picture');
	const xml = async () => (await saved()).file('word/document.xml')!.async('string');
	const source = await xml();
	const hoverGrayscale = async () => {
		await editor.getByRole('combobox', { name: 'Color', exact: true }).press('Enter');
		await editor.getByRole('menuitemradio', { name: 'Grayscale' }).hover();
		await expect(view.locator('svg')).toHaveCount(1);
	};
	await hoverGrayscale();
	await page.keyboard.press('Escape');
	await expect(view.locator('svg')).toHaveCount(0);
	// A new document opens in Draft, which has no pages.
	await editor.getByRole('button', { name: 'Print Layout', exact: true }).click();
	await expect(editor.locator('.dve-print-picture')).toBeVisible();
	await hoverGrayscale();
	// The page on screen in Print Layout, which the view of the text is hidden behind.
	const onPage = editor.locator('.dve-print-picture-preview');
	await expect(onPage).toBeVisible();
	// Nothing of it is printed.
	await page.evaluate(() => window.dispatchEvent(new Event('beforeprint')));
	await expect(onPage).toHaveCount(0);
	await page.evaluate(() => window.dispatchEvent(new Event('afterprint')));
	await page.keyboard.press('Escape');
	await expect(view.locator('svg')).toHaveCount(0);
	await editor.getByRole('button', { name: 'Picture Look' }).click();
	const dialog = editor.locator('.dve-picture-look-dialog');
	await dialog.locator('[data-picture-look="artistic"]').selectOption('artisticBlur');
	await expect(picture).not.toHaveAttribute('src', before!);
	await dialog.getByRole('button', { name: 'Cancel' }).click();
	await expect(picture).toHaveAttribute('src', before!);
	expect(await xml()).toBe(source);
	expect(mediaOf(await saved())).toHaveLength(1);
	expect(errors).toEqual([]);
});
