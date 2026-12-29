/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { elementsOfType, fixture, loadDeck, selectElement } from './support/deck';
import { revealRibbonControl } from './support/ribbon-fold';

test.use({ viewport: { width: 2048, height: 1080 } });

const control = (page: Page, id: string) =>
	page.locator(`[data-ribbon-control="pictureFormat.${id}"]`).getByRole('button');
const dialog = (page: Page) => page.locator('office-ui-dialog[data-picture-dialog]');

async function pictureFormat(page: Page) {
	await loadDeck(page, fixture('merge-crop.pptx'));
	const picture = elementsOfType(page, 'image').first();
	await selectElement(page, picture);
	await page.locator('[data-ribbon-contextual-tab="pictureFormat"]').first().click();
	return picture;
}

async function changePicture(page: Page, name: string, mimeType: string, buffer: Buffer) {
	await control(page, 'adjust.changePicture').click();
	await dialog(page).locator('input[type="file"]').setInputFiles({ name, mimeType, buffer });
	await dialog(page).getByRole('button', { name: 'Apply' }).click();
	await expect(dialog(page)).toHaveCount(0);
}

test('Change Picture takes an SVG, and Compress a still GIF', async ({ page }) => {
	const picture = await pictureFormat(page);
	const svg =
		'<svg xmlns="http://www.w3.org/2000/svg" width="240" height="120">' +
		'<rect width="240" height="120" fill="teal"/></svg>';
	await changePicture(page, 'shape.svg', 'image/svg+xml', Buffer.from(svg));
	await expect(picture.locator('img').first()).toHaveAttribute('src', /^data:image\/svg\+xml/);
	await expect(control(page, 'adjust.compress')).toBeDisabled();
	await control(page, 'adjust.resetSize').click();
	await expect(dialog(page)).toHaveCount(0);
	await expect
		.poll(async () => {
			const box = await picture.boundingBox();
			return box ? box.width / box.height : 0;
		})
		.toBeCloseTo(2, 1);

	const still = 'R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7';
	await changePicture(page, 'still.gif', 'image/gif', Buffer.from(still, 'base64'));
	await expect(picture.locator('img').first()).toHaveAttribute('src', /^data:image\/gif/);
	await expect(control(page, 'adjust.removeBackground')).toBeEnabled();
	await control(page, 'adjust.compress').click();
	await dialog(page).getByRole('button', { name: 'Apply' }).click();
	await expect(dialog(page).getByRole('status')).toContainText(/Pictures skipped 0/);
	await dialog(page).getByRole('button', { name: 'OK' }).click();
});

/** A baseline little-endian TIFF of one grey channel at 150 pixels per inch. */
function tiff(width: number, height: number): Buffer {
	const pixels = width * height;
	const bytes = Buffer.alloc(8 + 2 + 11 * 12 + 4 + 8 + pixels);
	bytes.write('II*\0', 'binary');
	bytes.writeUInt32LE(8, 4);
	bytes.writeUInt16LE(11, 8);
	const rational = 8 + 2 + 11 * 12 + 4;
	const strip = rational + 8;
	const entries = [
		[256, 3, width],
		[257, 3, height],
		[258, 3, 8],
		[259, 3, 1],
		[262, 3, 1],
		[273, 4, strip],
		[278, 3, height],
		[279, 4, pixels],
		[282, 5, rational],
		[283, 5, rational],
		[296, 3, 2],
	] as const;
	entries.forEach(([tag, type, value], index) => {
		const at = 10 + index * 12;
		bytes.writeUInt16LE(tag, at);
		bytes.writeUInt16LE(type, at + 2);
		bytes.writeUInt32LE(1, at + 4);
		if (type === 3) bytes.writeUInt16LE(value, at + 8);
		else bytes.writeUInt32LE(value, at + 8);
	});
	bytes.writeUInt32LE(150, rational);
	bytes.writeUInt32LE(1, rational + 4);
	bytes.fill(128, strip);
	return bytes;
}

/** A placeable WMF of one rectangle, 3 by 1.5 inches. */
function wmf(): Buffer {
	const words = [0xcdd7, 0x9ac6, 0, 0, 0, 1440, 720, 480, 0, 0, 0];
	words[10] = words.slice(0, 10).reduce((sum, word) => sum ^ word, 0);
	const records = [[0x020b, 0, 0], [0x020c, 720, 1440], [0x041b, 600, 1200, 120, 240], [0]];
	const size = 9 + records.reduce((sum, record) => sum + record.length + 2, 0);
	words.push(1, 9, 0x300, size, 0, 0, 7, 0, 0);
	for (const [type, ...values] of records) words.push(values.length + 3, 0, type!, ...values);
	const bytes = Buffer.alloc(words.length * 2);
	words.forEach((word, index) => bytes.writeUInt16LE(word, index * 2));
	return bytes;
}

test('Change Picture takes a TIFF and a WMF, sized and offered as PowerPoint does', async ({
	page,
}) => {
	const picture = await pictureFormat(page);
	const ratio = async () => {
		const box = await picture.boundingBox();
		return box ? box.width / box.height : 0;
	};
	await changePicture(page, 'grey.tiff', 'image/tiff', tiff(300, 100));
	await expect(picture.locator('img').first()).toHaveAttribute('src', /^data:image\/png/);
	await expect(control(page, 'adjust.removeBackground')).toBeEnabled();
	await control(page, 'adjust.resetSize').click();
	await expect(dialog(page)).toHaveCount(0);
	await expect.poll(ratio).toBeCloseTo(3, 1);

	await changePicture(page, 'box.wmf', 'image/x-wmf', wmf());
	await expect(picture.locator('img').first()).toHaveAttribute('src', /^data:image\/png/);
	await expect(control(page, 'adjust.removeBackground')).toBeDisabled();
	await expect(control(page, 'adjust.compress')).toBeEnabled();
	await control(page, 'adjust.resetSize').click();
	await expect(dialog(page)).toHaveCount(0);
	await expect.poll(ratio).toBeCloseTo(2, 1);
});

test('picture commands replace the source, compress it and edit the outline', async ({ page }) => {
	const picture = await pictureFormat(page);
	await expect(control(page, 'pictureStyles.layout')).toBeEnabled();
	await control(page, 'adjust.changePicture').click();
	const bytes = await page.evaluate(() => {
		const canvas = document.createElement('canvas');
		canvas.width = 1200;
		canvas.height = 800;
		const ctx = canvas.getContext('2d')!;
		ctx.fillStyle = 'white';
		ctx.fillRect(0, 0, 1200, 800);
		ctx.fillStyle = 'orange';
		ctx.fillRect(300, 200, 600, 400);
		return canvas.toDataURL().split(',')[1]!;
	});
	await dialog(page)
		.locator('input[type="file"]')
		.setInputFiles({
			name: 'replacement.png',
			mimeType: 'image/png',
			buffer: Buffer.from(bytes, 'base64'),
		});
	await dialog(page).getByRole('button', { name: 'Apply' }).click();
	await expect(dialog(page)).toHaveCount(0);

	await page
		.locator('[data-ribbon-group="pictureFormat.size"] [data-pptx-ribbon-control="crop-menu"]')
		.click();
	await page.locator('[data-pptx-crop-aspect="1:1"]:visible').first().click();
	await expect
		.poll(async () => {
			const box = await picture.boundingBox();
			return box ? Math.abs(box.width - box.height) : Infinity;
		})
		.toBeLessThan(3);

	await control(page, 'adjust.compress').click();
	const allPictures = dialog(page).getByRole('checkbox', {
		name: 'All pictures in this presentation',
	});
	await allPictures.press('Space');
	await expect(allPictures).toBeChecked();
	await dialog(page).getByRole('combobox', { name: 'Resolution (pixels per inch)' }).click();
	await dialog(page).getByRole('option', { name: '96', exact: true }).click();
	const deleteCrop = dialog(page).getByRole('checkbox', {
		name: 'Delete cropped areas of pictures',
	});
	await deleteCrop.press('Space');
	await expect(deleteCrop).toBeChecked();
	await dialog(page).getByRole('button', { name: 'Apply' }).click();
	await expect(dialog(page).getByRole('status')).toContainText(/Picture bytes saved [1-9]/);
	await dialog(page).getByRole('button', { name: 'OK' }).click();

	await control(page, 'pictureStyles.border').click();
	await dialog(page).getByLabel('Weight (pt)').fill('3');
	await dialog(page).getByRole('combobox', { name: 'Stroke Dash' }).click();
	await dialog(page).getByRole('option', { name: 'Dash', exact: true }).click();
	await dialog(page).getByRole('button', { name: 'Apply' }).click();
	await expect(dialog(page)).toHaveCount(0);
	await control(page, 'adjust.resetPicture').click();
	await control(page, 'adjust.resetSize').click();
	await expect(dialog(page)).toHaveCount(0);
});

test('background removal supports marking, discard and commit, and picture tools reach the panes', async ({
	page,
}) => {
	await pictureFormat(page);
	await control(page, 'adjust.removeBackground').click();
	const preview = dialog(page).getByRole('button', { name: 'Picture preview' });
	const keep = dialog(page).getByRole('button', { name: 'Keep Changes' });
	await expect(keep).toBeEnabled();
	await expect(preview.locator('[data-pptx-removal-marquee]')).toBeVisible();
	await dialog(page).getByRole('button', { name: 'Mark Areas to Remove' }).click();
	await preview.focus();
	await preview.press('ArrowLeft');
	await preview.press('Space');
	await expect(keep).toBeEnabled();
	await dialog(page).getByRole('button', { name: 'Discard' }).click();
	await expect(dialog(page)).toHaveCount(0);

	await control(page, 'adjust.removeBackground').click();
	await expect(keep).toBeEnabled();
	await preview.focus();
	await preview.press('Space');
	await expect(keep).toBeEnabled();
	await keep.click();
	await expect(dialog(page)).toHaveCount(0);
	await control(page, 'accessibility.altText').click();
	await expect(page.getByTestId('element-alt-text').first()).toBeVisible();
	// Arrange is the first Picture Format group to fold when the row runs out of room.
	await revealRibbonControl(
		page.locator('[data-ribbon-control="pictureFormat.arrange.rotateRight"]'),
	);
	await control(page, 'arrange.rotateRight').click();
	await revealRibbonControl(
		page.locator('[data-ribbon-control="pictureFormat.arrange.selectionPane"]'),
	);
	await control(page, 'arrange.selectionPane').click();
});

test('Picture Layout turns the selected picture into a picture SmartArt', async ({ page }) => {
	await pictureFormat(page);
	const pictures = await elementsOfType(page, 'image').count();
	await control(page, 'pictureStyles.layout').click();
	const layouts = dialog(page).getByRole('listbox');
	await layouts.getByRole('option', { name: 'Picture Grid', exact: true }).click();
	await dialog(page).getByRole('button', { name: 'OK' }).click();
	await expect(dialog(page)).toHaveCount(0);
	await expect(elementsOfType(page, 'image')).toHaveCount(pictures - 1);
});
