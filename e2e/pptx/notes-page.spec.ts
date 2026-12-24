/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright owns test and expect */
/**
 * View > Notes Page and the Notes and Handout Master views, run identically against every
 * framework demo. The sample deck has no notes or handout master, which is the common case: the
 * views open on PowerPoint's default placeholders, an edit saves a complete master part, and the
 * saved deck opens with it.
 */
import { writeFile } from 'node:fs/promises';

import { expect, test } from '@playwright/test';
import type { Locator, Page, TestInfo } from '@playwright/test';

import { savePptxViaBackstage } from './save-pptx';
import { fixture, loadDeck, ribbon } from './support/deck';
import { downloadBytes } from './support/exports';
import { selectRibbonTab } from './support/render-ready';

test.use({ viewport: { width: 1440, height: 900 } });

const command = (page: Page, id: string) =>
	ribbon(page).locator(`[data-ribbon-control="${id}"]`).getByRole('button');
const notesPage = (page: Page) => page.locator('pptx-ui-notes-page');
const editor = (page: Page) => notesPage(page).getByRole('textbox');
const masterTab = (page: Page, name: string) => page.getByRole('tab', { name, exact: true });

async function openView(page: Page, id: string): Promise<void> {
	await selectRibbonTab(page, 'View');
	await command(page, id).click();
}

async function reopen(page: Page, info: TestInfo): Promise<void> {
	const saved = info.outputPath('saved.pptx');
	await writeFile(saved, await downloadBytes(await savePptxViaBackstage(page)));
	await loadDeck(page, saved);
}

/** A master placeholder on the canvas: the largest copy, as some rails preview it too. */
async function placeholder(page: Page, prefix: string): Promise<Locator> {
	const all = page.locator(`[data-element-id^="${prefix}"]`);
	await expect(all.first()).toBeAttached();
	return all;
}

test('edits the notes of each slide under its picture and saves them', async ({ page }, info) => {
	await loadDeck(page, fixture('sample-deck.pptx'));
	await openView(page, 'view.presentationViews.notesPage');
	await expect(notesPage(page).locator('.slide')).toContainText(/\w{3}/u);
	const slide = (await notesPage(page).locator('.slide').boundingBox())!;
	const body = (await editor(page).boundingBox())!;
	expect(body.y).toBeGreaterThanOrEqual(slide.y + slide.height - 1);

	await editor(page).click();
	await page.keyboard.press('ControlOrMeta+A');
	await page.keyboard.type('First page notes');
	await notesPage(page).locator('[data-action="next"]').click();
	await expect(notesPage(page).locator('.count')).toHaveText(/^2 \//u);
	await expect(editor(page)).not.toContainText('First page notes');
	await editor(page).click();
	await page.keyboard.press('ControlOrMeta+A');
	await page.keyboard.type('Second page notes');
	await notesPage(page).locator('[data-action="previous"]').click();
	await expect(editor(page)).toHaveText('First page notes');
	await notesPage(page).locator('[data-action="close"]').click();
	await expect(notesPage(page)).toHaveCount(0);

	await reopen(page, info);
	await openView(page, 'view.presentationViews.notesPage');
	await expect(editor(page)).toHaveText('First page notes');
	await notesPage(page).locator('[data-action="next"]').click();
	await expect(editor(page)).toHaveText('Second page notes');
});

test('edits the notes and handout masters of a deck that has none', async ({ page }, info) => {
	await loadDeck(page, fixture('sample-deck.pptx'));
	await openView(page, 'view.masterViews.notesMaster');
	await expect(masterTab(page, 'Notes')).toHaveAttribute('aria-selected', 'true');
	const shapes = await placeholder(page, 'notes-master');
	expect(await shapes.count()).toBeGreaterThanOrEqual(6);

	const header = shapes.first();
	await header.dblclick();
	const inline = page.locator('[data-inline-editor]');
	await inline.waitFor();
	await inline.press('ControlOrMeta+A');
	await page.keyboard.type('Team header');
	await masterTab(page, 'Notes').click();
	await expect(inline).toHaveCount(0);
	await expect(shapes.filter({ hasText: 'Team header' }).first()).toBeVisible();

	await masterTab(page, 'Handout').click();
	const handout = await placeholder(page, 'handout-master');
	expect(await handout.count()).toBeGreaterThanOrEqual(4);
	await page.getByLabel('Master background color').fill('#dbeafe');
	await masterTab(page, 'Handout')
		.locator('xpath=ancestor::*[@role="tablist"]/..')
		.getByRole('button')
		.first()
		.click();
	await expect(masterTab(page, 'Handout')).toHaveCount(0);

	await reopen(page, info);
	await openView(page, 'view.masterViews.notesMaster');
	await expect(shapes.filter({ hasText: 'Team header' }).first()).toBeVisible();
	await masterTab(page, 'Handout').click();
	await expect(page.getByLabel('Master background color')).toHaveValue('#dbeafe');
});

test('zooms the notes page and changes the text of a box that came with the file', async ({
	page,
}, info) => {
	await loadDeck(page, fixture('sample-deck.pptx'));
	await openView(page, 'view.presentationViews.notesPage');
	const view = notesPage(page);
	await view.locator('[data-action="add-text-box"]').click();
	// Angular takes the new box over in its next change detection.
	await expect(view.locator('textarea')).toBeFocused();
	await page.keyboard.type('From the file');
	await page.keyboard.press('Escape');
	await view.locator('[data-action="close"]').click();
	await reopen(page, info);

	await openView(page, 'view.presentationViews.notesPage');
	const box = view.getByRole('group', { name: 'From the file' });
	const before = (await box.boundingBox())!;
	const [x, y] = [before.x + before.width / 2, before.y + before.height / 2];
	await page.mouse.move(x, y);
	await page.keyboard.down('Control');
	for (let turn = 0; turn < 4; turn++) await page.mouse.wheel(0, -100);
	await page.keyboard.up('Control');
	await expect
		.poll(async () => (await box.boundingBox())!.width / before.width)
		.toBeGreaterThan(2.3);
	// The point under the pointer stays under it.
	const large = (await box.boundingBox())!;
	expect(Math.abs(large.x + large.width / 2 - x)).toBeLessThan(3);
	expect(Math.abs(large.y + large.height / 2 - y)).toBeLessThan(3);

	await box.dblclick();
	await expect(view.locator('textarea')).toHaveValue('From the file');
	await page.keyboard.press('ControlOrMeta+A');
	await page.keyboard.type('Changed here');
	await page.keyboard.press('Escape');
	const changed = view.getByRole('group', { name: 'Changed here' });
	await expect(changed).toBeVisible();
	await view.locator('[data-action="zoom-fit"]').click();
	await expect
		.poll(async () => Math.abs((await changed.boundingBox())!.width - before.width))
		.toBeLessThan(1);
	await view.locator('[data-action="close"]').click();
	await reopen(page, info);
	await openView(page, 'view.presentationViews.notesPage');
	await expect(changed).toBeVisible();
});
