/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec, `test`/`expect` come from @playwright/test */
/**
 * The shape menu follows the viewer's theme, also when the system prefers the other scheme: its
 * text once took the system's colour and was dark on dark.
 *
 * Run: bunx playwright test context-menu-theme
 */
import { expect, test } from '@playwright/test';

import { elementWithText, fixture, loadDeck } from './support/deck';

const luminance = (color: string) => {
	const [red = 0, green = 0, blue = 0] = (color.match(/[\d.]+/gu) ?? []).map(Number);
	return 0.3 * red + 0.6 * green + 0.1 * blue;
};

for (const [theme, colorScheme] of [
	['vermilionDark', 'light'],
	['light', 'dark'],
] as const) {
	test(`reads in the ${theme} theme while the system is ${colorScheme}`, async ({ page }) => {
		await page.emulateMedia({ colorScheme });
		await page.addInitScript((key) => localStorage.setItem('pptx-demo-theme', key), theme);
		await loadDeck(page, fixture('format-painter.pptx'));
		await elementWithText(page, 'SOURCE').click({ button: 'right' });
		const menu = page.locator('pptx-ui-context-menu').getByRole('menu');
		await expect(menu).toBeVisible();
		const [text, surface] = await menu.evaluate((element) => {
			const { color, backgroundColor } = getComputedStyle(element);
			return [color, backgroundColor];
		});
		expect(Math.abs(luminance(text!) - luminance(surface!))).toBeGreaterThan(150);
	});
}
