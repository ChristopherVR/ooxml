/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
/**
 * Review > Hide Ink's menu: Delete All Ink on This Slide and in This Presentation, in every
 * framework demo. The deck is PowerPoint's own ink (`p:contentPart` parts on both slides).
 */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { fixture, loadDeck, openRibbonTab, ribbon, thumbnail } from './support/deck';

test.use({ viewport: { width: 1440, height: 900 } });

const ink = (page: Page) => page.locator('[data-pptx-viewport] [data-element-id*="contentPart"]');
const openMenu = (page: Page) =>
	ribbon(page).getByRole('button', { name: 'Delete ink', exact: true }).first();
const row = (page: Page, name: string) => page.getByRole('menuitem', { name, exact: true });

test('deletes the ink of the slide or of the presentation, one undo each', async ({ page }) => {
	await loadDeck(page, fixture('ink-contentpart.pptx'));
	await openRibbonTab(page, 'Review');
	const before = await ink(page).count();
	expect(before).toBeGreaterThan(0);

	await openMenu(page).click();
	await row(page, 'Delete All Ink on This Slide').click();
	await expect(ink(page)).toHaveCount(0);
	const undo = page.getByRole('button', { name: /^undo/iu }).first();
	await undo.click();
	await expect(ink(page)).toHaveCount(before);
	await expect(undo).toBeDisabled();

	// From the keyboard, for every slide.
	await openMenu(page).focus();
	await page.keyboard.press('Enter');
	await expect(row(page, 'Delete All Ink on This Slide')).toBeFocused();
	await page.keyboard.press('ArrowDown');
	await page.keyboard.press('Enter');
	await expect(ink(page)).toHaveCount(0);
	await thumbnail(page, 2).click();
	await expect(ink(page)).toHaveCount(0);
	await openMenu(page).click();
	await expect(row(page, 'Delete All Ink in This Presentation')).toBeDisabled();
	await page.keyboard.press('Escape');
	await undo.click();
	await expect(undo).toBeDisabled();
	await thumbnail(page, 1).click();
	await expect(ink(page)).toHaveCount(before);
});

test('deleting selected ink leaves nothing selected that Delete could act on', async ({ page }) => {
	await loadDeck(page, fixture('ink-contentpart.pptx'));
	await ink(page).first().click();
	await openRibbonTab(page, 'Review');
	const before = await ink(page).count();
	await openMenu(page).click();
	await row(page, 'Delete All Ink on This Slide').click();
	await expect(ink(page)).toHaveCount(0);
	await page.keyboard.press('Delete');
	const undo = page.getByRole('button', { name: /^undo/iu }).first();
	await undo.click();
	await expect(ink(page)).toHaveCount(before);
	await expect(undo).toBeDisabled();
});

test('the menu opens over the flyout of a collapsed group', async ({ page }) => {
	await page.setViewportSize({ width: 800, height: 700 });
	await loadDeck(page, fixture('ink-contentpart.pptx'));
	await openRibbonTab(page, 'Review');
	await ribbon(page).getByRole('button', { name: 'Ink', exact: true }).first().focus();
	await page.keyboard.press('Enter');
	const arrow = page.getByRole('button', { name: 'Delete ink', exact: true }).first();
	await arrow.focus();
	await page.keyboard.press('Enter');
	await expect(row(page, 'Delete All Ink on This Slide')).toBeFocused();
	await page.keyboard.press('Escape');
	await expect(arrow).toBeFocused();
	await arrow.click();
	await row(page, 'Delete All Ink on This Slide').click();
	await expect(ink(page)).toHaveCount(0);
});

test('the open menu arrow stays visible under the pointer in a contrast theme', async ({
	page,
}) => {
	await page.emulateMedia({ forcedColors: 'active', colorScheme: 'dark' });
	await loadDeck(page, fixture('ink-contentpart.pptx'));
	await openRibbonTab(page, 'Review');
	const arrow = openMenu(page);
	await arrow.click();
	await arrow.hover();
	await expect(arrow).toHaveAttribute('aria-expanded', 'true');
	const paint = () =>
		arrow.evaluate((button) => {
			const probe = document.createElement('i');
			probe.style.cssText =
				'forced-color-adjust:none;color:HighlightText;background-color:Highlight;';
			document.body.append(probe);
			const wanted = getComputedStyle(probe);
			const icon = getComputedStyle(button.querySelector('svg')!);
			const same = [
				getComputedStyle(button).backgroundColor === wanted.backgroundColor,
				icon.color === wanted.color,
			];
			probe.remove();
			return same;
		});
	await expect.poll(paint).toStrictEqual([true, true]);
});
