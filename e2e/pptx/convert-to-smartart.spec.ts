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

test('the shapes of a converted diagram can be made larger', async ({ page }) => {
	await loadDeck(page, fixture('sample-deck.pptx'));
	await selectRibbonTab(page, 'Home');
	const text = page.locator('[data-pptx-viewport] [data-pptx-element="true"]').filter({
		hasText: /\w/u,
	});
	const words = ((await text.first().innerText()).match(/\w+/u) ?? [''])[0];
	await selectElement(page, elementWithText(page, words).first());
	await convert(page).click();
	await page
		.locator('office-ui-smartart-picker')
		.getByRole('option', { name: 'Vertical Bullet List', exact: true })
		.click();
	await page.locator('office-ui-dialog-footer').getByRole('button', { name: 'OK' }).click();
	const node = page.locator('[data-pptx-viewport] [data-smartart-node-id]').first();
	await expect(node).toBeAttached();
	const box = (await node.boundingBox())!;
	await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2);
	await page.locator('[data-ribbon-contextual-tab="smartArtFormat"]').first().click();
	const larger = page
		.locator('[data-ribbon-control="smartArtFormat.shapes.larger"]')
		.getByRole('button');
	await expect(larger).toBeEnabled();
	// The canvas fits the drawing to its shapes, so read the size from the ribbon.
	const width = page.locator('[data-ribbon-control="smartArtFormat.size.width"] input').first();
	const before = Number(await width.inputValue());
	await larger.click();
	await expect.poll(async () => Number(await width.inputValue())).toBeGreaterThan(before);
});

test('a text box becomes Vertical Action List with its words once, inside the diagram', async ({
	page,
}) => {
	await loadDeck(page, fixture('sample-deck.pptx'));
	await selectRibbonTab(page, 'Home');
	const text = page.locator('[data-pptx-viewport] [data-pptx-element="true"]').filter({
		hasText: /\w/u,
	});
	const original = await text.first().innerText();
	const words = (original.match(/\w+/u) ?? [''])[0];
	const times = original.split(words).length - 1;
	await selectElement(page, elementWithText(page, words).first());
	await convert(page).click();
	await page
		.locator('office-ui-smartart-picker')
		.getByRole('option', { name: 'Vertical Action List', exact: true })
		.click();
	await page.locator('office-ui-dialog-footer').getByRole('button', { name: 'OK' }).click();
	await expect(diagram(page)).toBeVisible();
	const frame = (await diagram(page).boundingBox())!;
	const nodes = diagram(page).locator('[data-smartart-node-id]');
	await expect(nodes.first()).toBeAttached();
	for (const node of await nodes.all()) {
		const box = (await node.boundingBox())!;
		expect(box.x).toBeGreaterThanOrEqual(frame.x - 4);
		expect(box.y).toBeGreaterThanOrEqual(frame.y - 4);
		expect(box.x + box.width).toBeLessThanOrEqual(frame.x + frame.width + 4);
		expect(box.y + box.height).toBeLessThanOrEqual(frame.y + frame.height + 4);
	}
	// The shapes' titles name the words again for screen readers; these are the drawn ones.
	const shown = await diagram(page).evaluate((element) => {
		const drawn = element.cloneNode(true) as Element;
		for (const title of drawn.querySelectorAll('title')) title.remove();
		return drawn.textContent ?? '';
	});
	expect(shown.split(words).length - 1).toBe(times);
});
