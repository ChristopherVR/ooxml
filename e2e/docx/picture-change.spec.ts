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

/** The marker segments of a JPEG before its first scan. */
function jpegSegments(jpeg: Uint8Array): { marker: number; data: Buffer }[] {
	const bytes = Buffer.from(jpeg);
	const found = [];
	for (let at = 2; bytes[at + 1] !== 0xda && at < bytes.length;) {
		const size = bytes.readUInt16BE(at + 2);
		found.push({ marker: bytes[at + 1]!, data: bytes.subarray(at + 4, at + 2 + size) });
		at += 2 + size;
	}
	return found;
}

test('Compress Pictures keeps a photo’s orientation and colour profile, and clean edges', async ({
	page,
}) => {
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	const editor = page.locator('docx-editor');
	const surface = editor.locator('.ProseMirror');
	const noise = (type: string) =>
		page.evaluate((format) => {
			const canvas = document.createElement('canvas');
			canvas.width = 1600;
			canvas.height = 800;
			const context = canvas.getContext('2d')!;
			const image = context.createImageData(1600, 800);
			// For PNG: red columns between fully transparent ones, which every smaller pixel mixes.
			for (let i = 0; i < image.data.length; i += 4) {
				const png = format === 'image/png';
				image.data[i] = png ? 255 : Math.random() * 255;
				image.data[i + 1] = png ? 0 : Math.random() * 255;
				image.data[i + 2] = Math.random() * (png ? 40 : 255);
				image.data[i + 3] = png && (i / 4) % 2 ? 0 : 255;
			}
			context.putImageData(image, 0, 0);
			return canvas.toDataURL(format, 0.95).split(',')[1]!;
		}, type);
	const segment = (marker: number, ...data: Buffer[]) => {
		const body = Buffer.concat(data);
		const head = Buffer.from([0xff, marker, 0, 0]);
		head.writeUInt16BE(body.length + 2, 2);
		return Buffer.concat([head, body]);
	};
	const profile = Buffer.alloc(200);
	profile.writeUInt32BE(200, 0);
	profile.write('RGB ', 16, 'latin1');
	profile.write('acsp', 36, 'latin1');
	const turned = Buffer.from('49492a0008000000010012010300010000000600000000000000', 'hex');
	const jpeg = Buffer.from(await noise('image/jpeg'), 'base64');
	// The browser writes a profile of its own into what it encodes: this photo has another.
	let own = 2;
	while (jpeg[own + 1]! >= 0xe0 && jpeg[own + 1]! <= 0xef) own += 2 + jpeg.readUInt16BE(own + 2);
	const photo = Buffer.concat([
		jpeg.subarray(0, 2),
		segment(0xe1, Buffer.from('Exif\0\0', 'latin1'), turned),
		segment(0xe2, Buffer.from('ICC_PROFILE\0\x01\x01', 'latin1'), profile),
		jpeg.subarray(own),
	]);
	const input = editor.locator('.dve-picture-input');
	await surface.click();
	await input.setInputFiles({ name: 'photo.jpg', mimeType: 'image/jpeg', buffer: photo });
	await expect(surface.locator('img[data-docx-image]')).toHaveCount(1);
	await page.keyboard.press('Control+End');
	await page.keyboard.press('Enter');
	await input.setInputFiles({
		name: 'edges.png',
		mimeType: 'image/png',
		buffer: Buffer.from(await noise('image/png'), 'base64'),
	});
	const pictures = surface.locator('img[data-docx-image]');
	await expect(pictures).toHaveCount(2);
	await pictures.first().click();
	await editor.getByRole('button', { name: 'Compress Pictures' }).click();
	const dialog = editor.locator('.dve-picture-compress-dialog');
	await dialog.getByLabel('Apply only to this picture').uncheck();
	await dialog.getByLabel('E-mail (96 ppi)').check();
	await dialog.getByRole('button', { name: 'OK' }).click();
	await expect(dialog).toContainText('Pictures compressed: 2. Skipped: 0.');
	const zip = await savedZip(editor);
	const media = Object.keys(zip.files).filter((name) => /^word\/media\/.+\.\w+$/.test(name));
	expect(media).toHaveLength(2);
	const photoBytes = await zip
		.file(media.find((name) => /jpe?g$/.test(name))!)!
		.async('uint8array');
	expect(photoBytes.length).toBeLessThan(photo.length);
	const found = jpegSegments(photoBytes);
	const exif = found.find(({ marker }) => marker === 0xe1)!.data.subarray(6);
	const little = exif.toString('latin1', 0, 2) === 'II';
	expect(little ? exif.readUInt16LE(18) : exif.readUInt16BE(18)).toBe(6);
	expect(found.find(({ marker }) => marker === 0xe2)!.data.subarray(14)).toEqual(profile);
	const darkest = await page.evaluate(
		async (data) => {
			const image = new Image();
			image.src = `data:image/png;base64,${data}`;
			await image.decode();
			const canvas = document.createElement('canvas');
			canvas.width = image.naturalWidth;
			canvas.height = image.naturalHeight;
			const context = canvas.getContext('2d')!;
			context.drawImage(image, 0, 0);
			const pixels = context.getImageData(0, 0, canvas.width, canvas.height).data;
			let least = 255;
			for (let i = 0; i < pixels.length; i += 4)
				if (pixels[i + 3]! > 20) least = Math.min(least, pixels[i]!);
			return { least, width: canvas.width };
		},
		await zip.file(media.find((name) => name.endsWith('.png'))!)!.async('base64'),
	);
	expect(darkest.width).toBeLessThan(1600);
	expect(darkest.least).toBeGreaterThan(240);
});
