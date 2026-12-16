/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec, `test`/`expect` come from @playwright/test */
/**
 * The Fill section's gradient galleries, per-stop brightness and picture
 * tiling fields are shared descriptors every binding draws: a Direction pick
 * repaints the shape's gradient, a stop's Brightness slider changes its
 * colour, and a tiled picture fill offers its offset, scale, alignment and
 * mirror fields (`shape-fill-gradient-fields.ts`, `shape-fill-picture-fields.ts`).
 *
 * Run: bunx playwright test format-fill-galleries
 */
import { expect, test } from '@playwright/test';
import type { Locator, Page } from '@playwright/test';

import { stageElements } from './support/context-menu';
import { inspector, loadDeck, selectElement } from './support/deck';
import { openFormatSection } from './support/format-pane';
import { chooseSelectValue, expectSelectValue } from './support/select-control';

test.use({ viewport: { width: 1440, height: 900 } });

function canvasShape(page: Page, needle: string): Locator {
	return stageElements(page).filter({ hasText: needle }).first();
}

/** The gradient a node of `shape` paints, if any (computed `background-image`). */
function paintedGradient(shape: Locator): Promise<string | null> {
	return shape.evaluate((root) => {
		for (const node of [root, ...root.querySelectorAll('*')]) {
			const image = getComputedStyle(node).backgroundImage;
			if (image.includes('gradient(')) {
				return image;
			}
		}
		return null;
	});
}

test('a Direction pick and a stop Brightness repaint the gradient fill', async ({ page }) => {
	await loadDeck(page);
	const shape = canvasShape(page, 'Product Overview');
	await selectElement(page, shape);
	await expect(inspector(page)).toBeVisible();
	const fill = await openFormatSection(page, 'fill');
	const kind = fill.locator('[data-testid="fill-mode"]').first();
	await chooseSelectValue(page, kind, 'gradient');
	await expectSelectValue(kind, 'gradient');

	const directions = fill.locator('[data-testid="fill-gradient-direction"] button');
	await expect(directions).toHaveCount(8);
	// A new gradient runs down (90 degrees); the computed style drops CSS's default `180deg`.
	await expect.poll(() => paintedGradient(shape)).toMatch(/^linear-gradient\(rgb/u);
	// The fourth direction is Linear Right: a 0 degree DrawingML angle, CSS 90deg.
	await directions.nth(3).click();
	await expect.poll(() => paintedGradient(shape)).toContain('linear-gradient(90deg');

	const stops = fill.locator('[data-testid="fill-gradient-stop"]');
	const sliders = fill.locator('[data-testid="fill-gradient-stop-brightness"]');
	await expect(sliders).toHaveCount(await stops.count());
	const before = await paintedGradient(shape);
	await sliders.first().fill('-50');
	await expect.poll(() => paintedGradient(shape)).not.toBe(before);
});

test('a tiled picture fill offers offset, scale, alignment and mirror fields', async ({ page }) => {
	await loadDeck(page);
	const shape = canvasShape(page, 'Product Overview');
	await selectElement(page, shape);
	const fill = await openFormatSection(page, 'fill');
	const kind = fill.locator('[data-testid="fill-mode"]').first();
	await chooseSelectValue(page, kind, 'image');
	await expectSelectValue(kind, 'image');

	const mode = fill.locator('[data-testid="fill-image-mode"]').first();
	await expect(fill.locator('[data-testid="fill-stretch-left"]').first()).toBeVisible();
	await chooseSelectValue(page, mode, 'tile');
	await expectSelectValue(mode, 'tile');
	await expect(fill.locator('[data-testid="fill-stretch-left"]')).toHaveCount(0);
	for (const id of ['fill-tile-offset-x', 'fill-tile-offset-y', 'fill-tile-scale-x']) {
		await expect(fill.locator(`[data-testid="${id}"]`).first()).toBeVisible();
	}
	const mirror = fill.locator('[data-testid="fill-tile-mirror"]').first();
	await chooseSelectValue(page, mirror, 'xy');
	await expectSelectValue(mirror, 'xy');
	const alignment = fill.locator('[data-testid="fill-tile-alignment"]').first();
	await chooseSelectValue(page, alignment, 'ctr');
	await expectSelectValue(alignment, 'ctr');
});
