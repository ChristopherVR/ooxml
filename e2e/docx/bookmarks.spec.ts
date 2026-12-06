import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { expect, test } from '@playwright/test';
import { newDocument, reveal, saveButton } from './helpers';

// Bookmarks behave as Word's: Insert > Bookmark bookmarks the selection, text typed inside it
// joins it and text typed at its end does not, Show bookmarks draws its brackets, and the saved
// file has the markers around exactly the bookmarked characters.
test('a bookmark made from a selection follows its text and saves around it', async ({ page }) => {
	const errors: string[] = [];
	page.on('pageerror', (error) => errors.push(error.message));
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	const editor = page.locator('docx-editor');
	const surface = editor.locator('.ProseMirror').first();
	await surface.click();
	await page.keyboard.type('Hello world here');
	await page.keyboard.press('Home');
	for (let i = 0; i < 6; i++) await page.keyboard.press('ArrowRight');
	for (let i = 0; i < 5; i++) await page.keyboard.press('Shift+ArrowRight');

	await editor.locator('[role="tab"][data-tab="insert"]').click();
	const bookmark = editor.getByRole('button', { name: 'Bookmark', exact: true });
	await reveal(editor, bookmark);
	await bookmark.click();
	const dialog = editor.locator('.dve-bookmark-dialog');
	await dialog.getByLabel('Bookmark name', { exact: true }).fill('Place');
	await dialog.getByRole('button', { name: 'Add', exact: true }).click();
	await expect(dialog).toBeHidden();

	// Typing inside the bookmark grows it; typing just after its end does not.
	await page.keyboard.press('ArrowLeft');
	await page.keyboard.press('ArrowRight');
	await page.keyboard.press('ArrowRight');
	await page.keyboard.type('Z');
	await page.keyboard.press('End');
	for (let i = 0; i < 5; i++) await page.keyboard.press('ArrowLeft');
	await page.keyboard.type('Y');
	await expect(surface.locator('p').first()).toHaveText('Hello woZrldY here');

	await editor.locator('.dve-ribbon .file').click();
	await editor.locator('.dve-backstage .item', { hasText: 'Options' }).click();
	const options = editor.locator('office-ui-options-dialog');
	await options.getByRole('tab', { name: 'Advanced' }).click();
	await options.getByRole('checkbox', { name: 'Show bookmarks', exact: true }).check();
	await options.locator('[data-action="ok"]').click();
	await expect(editor.locator('.dve-paper')).toHaveAttribute('data-show-bookmarks', '');
	await expect(surface.locator('.dve-bookmark-start[data-bookmark="Place"]')).toBeVisible();
	await expect(surface.locator('.dve-bookmark-end[data-bookmark="Place"]')).toBeVisible();

	// Go To selects the bookmarked text.
	await surface.click();
	await page.keyboard.press('Control+End');
	await editor.locator('[role="tab"][data-tab="insert"]').click();
	await reveal(editor, bookmark);
	await bookmark.click();
	await dialog.getByLabel('Bookmarks', { exact: true }).selectOption('Place');
	await dialog.getByRole('button', { name: 'Go to', exact: true }).click();
	await expect.poll(() => page.evaluate(() => document.getSelection()?.toString())).toBe('woZrld');
	await dialog.locator('button:not(.close)', { hasText: /^Close$/ }).click();

	const pending = page.waitForEvent('download');
	await saveButton(page).click();
	const zip = await JSZip.loadAsync(await readFile((await (await pending).path())!));
	const xml = await zip.file('word/document.xml')!.async('string');
	const text = xml
		.replace(/<w:bookmarkStart w:id="\d+" w:name="Place"\/>/g, '[')
		.replace(/<w:bookmarkEnd w:id="\d+"\/>/g, ']')
		.replace(/<(?!\/?w:t\b)[^>]+>/g, '')
		.replace(/<[^>]+>/g, '');
	expect(text).toContain('Hello [woZrld]Y here');
	expect(errors).toEqual([]);
});
