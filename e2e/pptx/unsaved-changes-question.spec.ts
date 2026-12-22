/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright browser test */
import { resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { makePptxOpeningDeck, PPTX_OPEN_LARGE } from '../../scripts/perf/perf-budget-pptx.mjs';

const fixture = (name: string) =>
	resolve(fileURLToPath(new URL(`./fixtures/${name}`, import.meta.url)));
const backstage = (page: Page) => page.getByRole('dialog', { name: 'File' });
const question = (page: Page) => page.getByRole('alertdialog', { name: 'Unsaved changes' });

test.use({ viewport: { width: 1920, height: 1080 } });
test.describe.configure({ timeout: 120_000 });

async function openFileTab(page: Page): Promise<void> {
	await page
		.getByRole('toolbar', { name: 'Presentation toolbar' })
		.getByRole('tab', { name: 'File', exact: true })
		.click();
}

async function browse(page: Page): Promise<void> {
	await openFileTab(page);
	await backstage(page)
		.getByRole('button', { name: /^open$/iu })
		.first()
		.click();
	await backstage(page)
		.getByRole('button', { name: /browse this device/iu })
		.first()
		.click();
}

async function newBlank(page: Page): Promise<void> {
	await openFileTab(page);
	await backstage(page)
		.getByRole('button', { name: /Blank Presentation/u })
		.first()
		.click();
}

/** Trust Center > Open presentations in Protected View. */
async function openInProtectedView(page: Page): Promise<void> {
	await page.addInitScript(() => {
		localStorage.setItem(
			'pptx-viewer-prefs',
			JSON.stringify({ options: { trust: { openInProtectedView: true } } }),
		);
	});
}

test('File > Open asks once about unsaved changes, before the file picker', async ({ page }) => {
	await page.goto('./');
	await page.locator('#file-input').setInputFiles(fixture('sample-deck.pptx'));
	await expect(page.getByText(/\b1 of 7\b/u).first()).toBeVisible({ timeout: 90_000 });
	await page.getByRole('button', { name: 'New Slide', exact: true }).first().click();
	await expect(page.getByText(/\bof 8\b/u).first()).toBeVisible();

	let choosers = 0;
	page.on('filechooser', () => (choosers += 1));
	await browse(page);
	await expect(question(page)).toHaveCount(1);
	await question(page).getByRole('button', { name: 'Cancel' }).click();
	await expect(question(page)).toHaveCount(0);
	expect(choosers).toBe(0);
	await expect(page.getByText(/\bof 8\b/u).first()).toBeVisible();

	await browse(page);
	const [chooser] = await Promise.all([
		page.waitForEvent('filechooser'),
		question(page).getByRole('button', { name: 'Discard' }).click(),
	]);
	await chooser.setFiles(fixture('master-views.pptx'));
	await expect(page.getByText(/\b1 of 1\b/u).first()).toBeVisible({ timeout: 60_000 });
	await expect(question(page)).toHaveCount(0);

	// A host that hands over a file is never asked.
	await page.getByRole('button', { name: 'New Slide', exact: true }).first().click();
	await expect(page.getByText(/\bof 2\b/u).first()).toBeVisible();
	await page.locator('#file-input').setInputFiles(fixture('sample-deck.pptx'));
	await expect(page.getByText(/\b1 of 7\b/u).first()).toBeVisible({ timeout: 60_000 });
	await expect(question(page)).toHaveCount(0);
});

test('File > New asks before it leaves an edited file', async ({ page }) => {
	await page.goto('./');
	await page.locator('#file-input').setInputFiles(fixture('sample-deck.pptx'));
	await expect(page.getByText(/\b1 of 7\b/u).first()).toBeVisible({ timeout: 90_000 });
	await page.getByRole('button', { name: 'New Slide', exact: true }).first().click();
	await expect(page.getByText(/\bof 8\b/u).first()).toBeVisible();
	await newBlank(page);
	await question(page).getByRole('button', { name: 'Cancel' }).click();
	await expect(page.getByText(/\bof 8\b/u).first()).toBeVisible();
	await newBlank(page);
	await question(page).getByRole('button', { name: 'Discard' }).click();
	await expect(page.getByText(/\b1 of 1\b/u).first()).toBeVisible({ timeout: 60_000 });
});

test('a presentation created from Protected View can be edited', async ({ page }) => {
	await openInProtectedView(page);
	await page.goto('./');
	await page.locator('#file-input').setInputFiles(fixture('sample-deck.pptx'));
	await expect(page.getByText(/\b1 of 7\b/u).first()).toBeVisible({ timeout: 90_000 });
	await newBlank(page);
	await expect(page.getByText(/\b1 of 1\b/u).first()).toBeVisible({ timeout: 60_000 });
	await expect(question(page)).toHaveCount(0);
	await page.getByRole('button', { name: 'New Slide', exact: true }).first().click();
	await expect(page.getByText(/\bof 2\b/u).first()).toBeVisible();
});

test('a presentation created while another loads is not in Protected View', async ({ page }) => {
	await openInProtectedView(page);
	await page.goto('./');
	await page.locator('#file-input').setInputFiles({
		name: 'long.pptx',
		mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
		buffer: Buffer.from(await makePptxOpeningDeck(PPTX_OPEN_LARGE)),
	});
	await expect(page.locator('[data-pptx-loading-slides]')).toBeVisible({ timeout: 45_000 });
	await newBlank(page);
	await expect(page.getByText(/\b1 of 1\b/u).first()).toBeVisible({ timeout: 60_000 });
	await expect(question(page)).toHaveCount(0);
	await page.getByRole('button', { name: 'New Slide', exact: true }).first().click();
	await expect(page.getByText(/\bof 2\b/u).first()).toBeVisible();
});
