/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
import { deflateSync, crc32 } from 'node:zlib';

import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { elementsOfType, fixture, loadDeck, selectElement } from './support/deck';

test.use({ viewport: { width: 2048, height: 1080 } });

/** A grey PNG whose `pHYs` chunk states `perMetre` pixels to the metre. */
function png(width: number, height: number, perMetre: number): Buffer {
	const chunk = (type: string, data: Buffer) => {
		const body = Buffer.concat([Buffer.from(type), data]);
		const frame = Buffer.alloc(body.length + 8);
		frame.writeUInt32BE(data.length, 0);
		body.copy(frame, 4);
		frame.writeUInt32BE(crc32(body), body.length + 4);
		return frame;
	};
	const header = Buffer.from([0, 0, 0, 0, 0, 0, 0, 0, 8, 0, 0, 0, 0]);
	header.writeUInt32BE(width, 0);
	header.writeUInt32BE(height, 4);
	const density = Buffer.alloc(9, 1);
	density.writeUInt32BE(perMetre, 0);
	density.writeUInt32BE(perMetre, 4);
	const rows = Buffer.alloc((width + 1) * height, 128);
	for (let row = 0; row < height; row++) rows[row * (width + 1)] = 0;
	return Buffer.concat([
		Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]),
		chunk('IHDR', header),
		chunk('pHYs', density),
		chunk('IDAT', deflateSync(rows)),
		chunk('IEND', Buffer.alloc(0)),
	]);
}

const control = (page: Page, id: string) =>
	page.locator(`[data-ribbon-control="pictureFormat.${id}"]`).getByRole('button');
const dialog = (page: Page) => page.locator('office-ui-dialog[data-picture-dialog]');

test('Change Picture and Reset Picture & Size use the resolution of a PNG', async ({ page }) => {
	await loadDeck(page, fixture('merge-crop.pptx'));
	const picture = elementsOfType(page, 'image').first();
	await selectElement(page, picture);
	await page.locator('[data-ribbon-contextual-tab="pictureFormat"]').first().click();
	const size = () =>
		picture.evaluate((node) => {
			const box = node as HTMLElement;
			return [Math.round(box.offsetWidth), Math.round(box.offsetHeight)];
		});
	const before = await size();

	// 600 by 200 pixels at 300 per inch across: the new picture is 3:1 and 192 by 64 pixels.
	await control(page, 'adjust.changePicture').click();
	await dialog(page)
		.locator('input[type="file"]')
		.setInputFiles({ name: 'fine.png', mimeType: 'image/png', buffer: png(600, 200, 11811) });
	await dialog(page).getByRole('button', { name: 'Apply' }).click();
	await expect(dialog(page)).toHaveCount(0);
	await expect.poll(async () => (await size())[0]! / (await size())[1]!).toBeCloseTo(3, 1);
	const changed = await size();
	expect(Math.max(changed[0]! / before[0]!, changed[1]! / before[1]!)).toBeCloseTo(1, 1);

	await control(page, 'adjust.resetSize').click();
	await expect(dialog(page)).toHaveCount(0);
	await expect.poll(size).toEqual([192, 64]);
});

test('Insert Picture sizes a PNG by its resolution', async ({ page }) => {
	await loadDeck(page, fixture('merge-crop.pptx'));
	const pictures = elementsOfType(page, 'image');
	const count = await pictures.count();
	await page.getByRole('tab', { name: 'Insert', exact: true }).first().click();
	const chooser = page.waitForEvent('filechooser');
	await page.getByRole('button', { name: 'Pictures', exact: true }).first().click();
	await page.getByRole('menuitem', { name: 'This Device...', exact: true }).click();
	await (
		await chooser
	).setFiles({
		name: 'fine.png',
		mimeType: 'image/png',
		buffer: png(600, 300, 5906),
	});
	await expect(pictures).toHaveCount(count + 1);
	await expect
		.poll(() =>
			pictures.last().evaluate((node) => {
				const box = node as HTMLElement;
				return [Math.round(box.offsetWidth), Math.round(box.offsetHeight)];
			}),
		)
		.toEqual([384, 192]);
});
