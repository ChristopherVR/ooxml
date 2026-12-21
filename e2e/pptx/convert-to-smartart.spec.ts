/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright owns test and expect */
/**
 * Home > Convert to SmartArt, run identically against every framework demo: the unit tests pin the
 * conversion, this pins each binding's wiring (picker, replacement, one undo step, save, reopen).
 */
import { writeFile } from 'node:fs/promises';

import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { savePptxViaBackstage } from './save-pptx';
import { elementWithText, fixture, loadDeck, ribbon, selectElement } from './support/deck';
import { downloadBytes } from './support/exports';
import { selectRibbonTab } from './support/render-ready';

test.use({ viewport: { width: 1440, height: 900 } });

const convert = (page: Page) =>
	ribbon(page).locator('[data-ribbon-control="home.paragraph.convertToSmartArt"]');
const picker = (page: Page) => page.getByRole('dialog', { name: 'Convert to SmartArt' });
const diagram = (page: Page) =>
	page.locator('[data-pptx-viewport] [data-testid^="smartart-"]').first();

test('a text box becomes a chosen SmartArt layout, undoes in one step and reopens', async ({
	page,
}, info) => {
	await loadDeck(page, fixture('sample-deck.pptx'));
	await selectRibbonTab(page, 'Home');
	const text = page.locator('[data-pptx-viewport] [data-pptx-element="true"]').filter({
		hasText: /\w/u,
	});
	const words = ((await text.first().innerText()).match(/\w+/u) ?? [''])[0];
	await selectElement(page, elementWithText(page, words).first());
	await expect(convert(page)).toBeEnabled();
	await convert(page).click();
	await expect(picker(page)).toBeVisible();
	const dialog = page.locator('office-ui-smartart-picker');
	await dialog.getByRole('option', { name: 'Vertical Bullet List', exact: true }).click();
	await page.locator('office-ui-dialog-footer').getByRole('button', { name: 'OK' }).click();
	await expect(picker(page)).toHaveCount(0);
	await expect(diagram(page)).toBeVisible();
	await expect(diagram(page)).toContainText(words);

	await page.getByRole('button', { name: 'Undo', exact: true }).first().click();
	await expect(diagram(page)).toHaveCount(0);
	await expect(elementWithText(page, words).first()).toBeVisible();
	await page.getByRole('button', { name: 'Redo', exact: true }).first().click();
	await expect(diagram(page)).toBeVisible();

	const saved = info.outputPath('converted.pptx');
	await writeFile(saved, await downloadBytes(await savePptxViaBackstage(page)));
	await loadDeck(page, saved);
	await expect(diagram(page)).toBeVisible();
	await expect(diagram(page)).toContainText(words);
});
