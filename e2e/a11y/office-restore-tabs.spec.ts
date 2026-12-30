/** The tabs of the last visit come back when the app starts. */
import type { Page } from '@playwright/test';
import { expect, openHome, test } from './support/suite';

const tabNames = (page: Page) => page.locator('.file-tab .tab-name');
const shown = (page: Page) => page.locator('.document-host:not([hidden])');
const BOTH = ['Document 1.docx', 'Workbook 1.xlsx'];

async function create(page: Page, kind: 'docx' | 'xlsx') {
	await page.locator(`#quick-create [data-create="${kind}"]`).click();
	await expect(shown(page).locator(`${kind}-editor`)).toBeVisible({ timeout: 60_000 });
	await expect(page.locator('#status')).toHaveText('Ready', { timeout: 60_000 });
}
/** Closes a window. Its renderer can take a moment to let go of the tabs after that. */
async function closed(page: Page) {
	const next = await page.context().newPage();
	await next.goto('/sw.js');
	await page.close();
	await next.waitForFunction(async () => !(await navigator.locks.query()).held?.length);
	return next;
}
/** Two documents with the workbook in front, in a window that then closes. */
async function lastVisit(page: Page) {
	await openHome(page);
	await create(page, 'docx');
	await page.locator('#tabs [data-home]').click();
	await create(page, 'xlsx');
	await expect(tabNames(page)).toHaveText(BOTH);
	return closed(page);
}

test('a new window reopens the tabs and loads only the document that was in front', async ({
	page,
}) => {
	const next = await lastVisit(page);
	await openHome(next);
	await expect(shown(next).locator('xlsx-editor')).toBeVisible({ timeout: 60_000 });
	await expect(tabNames(next)).toHaveText(BOTH);
	await expect(next.locator('docx-editor')).toHaveCount(0);
	await next.getByRole('tab', { name: /Document 1\.docx/u }).click();
	await expect(shown(next).locator('docx-editor')).toBeVisible({ timeout: 60_000 });
	await expect(tabNames(next)).toHaveText(BOTH);

	// A second window starts empty and leaves the first window's tabs alone.
	const second = await next.context().newPage();
	await openHome(second);
	await expect(second.locator('#files tr')).toHaveCount(2);
	await expect(second.locator('.file-tab')).toHaveCount(0);
	await second.close();

	// A closed tab stays closed after a reload.
	await next.getByRole('button', { name: 'Close Workbook 1.xlsx' }).click();
	await expect(tabNames(next)).toHaveText(['Document 1.docx']);
	await next.reload();
	await expect(shown(next).locator('docx-editor')).toBeVisible({ timeout: 60_000 });
	await expect(tabNames(next)).toHaveText(['Document 1.docx']);
});

test('a link to a document goes first and the tabs join it', async ({ page }) => {
	await openHome(page);
	await create(page, 'docx');
	const id = await page.locator('.file-tab').getAttribute('data-tab');
	await page.locator('#tabs [data-home]').click();
	await create(page, 'xlsx');
	const next = await closed(page);
	await openHome(next, `#/file/${id}`);
	await expect(shown(next).locator('docx-editor')).toBeVisible({ timeout: 60_000 });
	await expect(tabNames(next)).toHaveText(BOTH);
	await expect(next.locator('xlsx-editor')).toHaveCount(0);
});

test('a start that did not finish is followed by one on Home', async ({ page }) => {
	const next = await lastVisit(page);
	await next.goto('/?suite#/settings');
	await next.evaluate(() => {
		const key = Object.keys(localStorage).find((name) => name.startsWith('ooxml-suite-tabs-'))!;
		const state = JSON.parse(localStorage.getItem(key)!);
		const text = JSON.stringify({ ...state, opening: state.ids[1] });
		addEventListener('pagehide', () => {
			localStorage.setItem(key, text);
			sessionStorage.removeItem(key);
		});
	});
	await next.goto('about:blank');
	await openHome(next);
	await expect(next.locator('#home')).toBeVisible();
	await expect(next.locator('#status')).toContainText(
		'Office started on Home because Workbook 1.xlsx did not finish opening last time',
	);
	await expect(tabNames(next)).toHaveText(BOTH);
	await expect(next.locator('xlsx-editor')).toHaveCount(0);
	await next.getByRole('tab', { name: /Workbook 1\.xlsx/u }).click();
	await expect(shown(next).locator('xlsx-editor')).toBeVisible({ timeout: 60_000 });
});

test('the setting turns it off and forgets the tabs', async ({ page }) => {
	await openHome(page);
	await create(page, 'docx');
	await page.locator('#tabs [data-home]').click();
	await page.locator('#theme-picker').click();
	const toggle = page.locator('#settings-dialog [data-key=restoreTabs] input');
	await expect(toggle).toBeChecked();
	await toggle.press('Space');
	await expect(toggle).not.toBeChecked();
	const keys = () =>
		page.evaluate(
			() => Object.keys(localStorage).filter((name) => name.startsWith('ooxml-suite-tabs-')).length,
		);
	expect(await keys()).toBe(0);
	const next = await closed(page);
	await openHome(next);
	await expect(next.locator('#files tr')).toHaveCount(1);
	await expect(next.locator('.file-tab')).toHaveCount(0);
});
