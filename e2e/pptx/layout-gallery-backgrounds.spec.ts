/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec, `test`/`expect` come from @playwright/test */
/** Layout gallery tiles paint each layout's own background: picture, gradient, pattern or colour. */
import { expect, test } from '@playwright/test';
import type { Locator, Page } from '@playwright/test';

import {
	buildLayoutBackgroundsDeck,
	GRADIENT_END_RGB,
	GRADIENT_START_RGB,
	LAYOUT_BACKGROUNDS,
	LAYOUT_PICTURE_RGB,
	MASTER_PICTURE_RGB,
	PATTERN_BACKGROUND_RGB,
	SOLID_RGB,
} from '../../src/core/pptx/__tests__/fixtures/layout-backgrounds';
import { clearAutosaveSnapshots, openRibbonTab, resetTabSession } from './support/deck';

test.use({ viewport: { width: 1440, height: 900 } });

const MENU_TIMEOUT_MS = 15_000;
/** Per-channel slack for the placeholder outlines' tint and a scaled-down pattern's blending. */
const CHANNEL_TOLERANCE = 64;

function layoutTile(page: Page, name: string): Locator {
	return page
		.locator('[data-testid="layout-gallery-menu"]:visible button')
		.filter({ hasText: name });
}

async function openLayoutMenu(page: Page): Promise<void> {
	await openRibbonTab(page, 'Home');
	const trigger = page.getByRole('button', { name: /^layout$/iu }).first();
	await trigger.hover();
	await trigger.click().catch(() => {
		// A hover-open menu can cover its trigger before the click lands.
	});
	await expect(layoutTile(page, LAYOUT_BACKGROUNDS.solid.name)).toBeVisible({
		timeout: MENU_TIMEOUT_MS,
	});
}

/** Share of the tile's painted pixels close to each colour, read from a real screenshot. */
async function colourShares(
	page: Page,
	tile: Locator,
	colours: readonly (readonly number[])[],
): Promise<number[]> {
	// The gallery re-renders its tiles as previews arrive; a replaced tile reads as unpainted.
	const shot = await tile.screenshot().catch(() => undefined);
	if (!shot) {
		return colours.map(() => 0);
	}
	const png = shot.toString('base64');
	return page.evaluate(
		async ({ png, colours, tolerance }) => {
			const blob = await (await fetch(`data:image/png;base64,${png}`)).blob();
			const bitmap = await createImageBitmap(blob);
			const canvas = new OffscreenCanvas(bitmap.width, bitmap.height);
			const context = canvas.getContext('2d')!;
			context.drawImage(bitmap, 0, 0);
			const { data } = context.getImageData(0, 0, bitmap.width, bitmap.height);
			const counts = colours.map(() => 0);
			for (let offset = 0; offset < data.length; offset += 4) {
				colours.forEach((rgb, index) => {
					if (rgb.every((channel, c) => Math.abs(data[offset + c] - channel) <= tolerance)) {
						counts[index] += 1;
					}
				});
			}
			return counts.map((count) => count / (data.length / 4));
		},
		{ png, colours, tolerance: CHANNEL_TOLERANCE },
	);
}

test('layout gallery tiles paint the layout background', async ({ page }) => {
	await resetTabSession(page);
	await page.goto('/');
	await clearAutosaveSnapshots(page);
	await page.locator('#file-input').setInputFiles({
		name: 'layout-backgrounds.pptx',
		mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
		buffer: Buffer.from(await buildLayoutBackgroundsDeck()),
	});
	await expect(page.getByRole('button', { name: /^Go to slide \d+$/u })).toHaveCount(1);
	await openLayoutMenu(page);

	// The thumbnail fills most of its tile, the name label the rest.
	const dominant = 0.3;
	const cases: Array<[string, readonly number[]]> = [
		[LAYOUT_BACKGROUNDS.ownPicture.name, LAYOUT_PICTURE_RGB],
		[LAYOUT_BACKGROUNDS.inheritedPicture.name, MASTER_PICTURE_RGB],
		[LAYOUT_BACKGROUNDS.solid.name, SOLID_RGB],
		[LAYOUT_BACKGROUNDS.pattern.name, PATTERN_BACKGROUND_RGB],
	];
	for (const [name, rgb] of cases) {
		const tile = layoutTile(page, name);
		await expect
			.poll(async () => (await colourShares(page, tile, [rgb]))[0], { message: name })
			.toBeGreaterThan(dominant);
	}

	// A horizontal gradient shows both of its ends.
	const gradient = layoutTile(page, LAYOUT_BACKGROUNDS.gradient.name);
	await expect
		.poll(async () =>
			Math.min(...(await colourShares(page, gradient, [GRADIENT_START_RGB, GRADIENT_END_RGB]))),
		)
		.toBeGreaterThan(0.02);

	await page.keyboard.press('Escape');
});
