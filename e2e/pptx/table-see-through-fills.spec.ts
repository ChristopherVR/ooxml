/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
import { expect, test } from '@playwright/test';

import { fixture, loadDeck } from './support/deck';

test.use({ viewport: { width: 2048, height: 1080 } });

/**
 * A 3 by 3 table over a green background picture, saved by PowerPoint 16. The colours are the
 * ones PowerPoint's own slide export shows for those cells.
 */
const CELLS = [
	{ name: 'solid at 50%', row: 0, column: 0, colour: [128, 100, 0] },
	{ name: 'no fill', row: 1, column: 1, colour: [0, 200, 0] },
	{ name: 'picture at 50%', row: 2, column: 1, colour: [0, 100, 0] },
	{ name: 'gradient at 50%', row: 2, column: 2, colour: [128, 100, 0] },
];

test('see-through cell fills show the table background picture', async ({ page }) => {
	await loadDeck(page, fixture('see-through-table-fills.pptx'));
	const table = page.locator('[aria-roledescription="slide"] table').first();
	await expect(table).toBeVisible();
	await expect
		.poll(async () => {
			const shot = (await table.screenshot()).toString('base64');
			return page.evaluate(
				async ({ data, cells }) => {
					const image = new Image();
					image.src = `data:image/png;base64,${data}`;
					await image.decode();
					const canvas = new OffscreenCanvas(image.width, image.height);
					const context = canvas.getContext('2d')!;
					context.drawImage(image, 0, 0);
					return cells.filter(({ row, column, colour }) => {
						const x = Math.round(((column + 0.7) / 3) * image.width);
						const y = Math.round(((row + 0.7) / 3) * image.height);
						const pixel = context.getImageData(x, y, 1, 1).data;
						return colour.some((channel, i) => Math.abs(pixel[i]! - channel) > 6);
					});
				},
				{ data: shot, cells: CELLS },
			);
		})
		.toEqual([]);
});
