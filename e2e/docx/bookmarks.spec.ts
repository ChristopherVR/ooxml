import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { expect, test, type Locator, type Page } from '@playwright/test';
import type { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { newDocument, reveal, saveButton } from './helpers';

/** Bookmarks the selection as `name` with Insert > Bookmark. */
async function bookmarkSelection(editor: Locator, name: string) {
	await editor.locator('[role="tab"][data-tab="insert"]').click();
	const bookmark = editor.getByRole('button', { name: 'Bookmark', exact: true });
	await reveal(editor, bookmark);
	await bookmark.click();
	const dialog = editor.locator('.dve-bookmark-dialog');
	await dialog.getByLabel('Bookmark name', { exact: true }).fill(name);
	await dialog.getByRole('button', { name: 'Add', exact: true }).click();
	await expect(dialog).toBeHidden();
	return { bookmark, dialog };
}

/** The saved document's text with `[` and `]` at the markers of the bookmark `name`. */
async function savedText(page: Page, name: string) {
	const pending = page.waitForEvent('download');
	await saveButton(page).click();
	const zip = await JSZip.loadAsync(await readFile((await (await pending).path())!));
	const xml = await zip.file('word/document.xml')!.async('string');
	let shaped = xml
		.replace(new RegExp(`<w:bookmarkStart w:id="\\d+" w:name="${name}"/>`, 'g'), '[')
		.replace(/<w:bookmarkEnd w:id="\d+"\/>/g, ']');
	// Drop the other tags, again until nothing changes, so no pass leaves a tag behind.
	for (let previous = ''; previous !== shaped;) {
		previous = shaped;
		shaped = shaped.replace(/<[^>]+>/g, '');
	}
	return shaped;
}

/** Selects `length` characters from `offset` in the paragraph the caret is in. */
async function selectInParagraph(page: Page, offset: number, length: number) {
	await page.keyboard.press('Home');
	for (let i = 0; i < offset; i++) await page.keyboard.press('ArrowRight');
	for (let i = 0; i < length; i++) await page.keyboard.press('Shift+ArrowRight');
}

// Bookmarks behave as Word's: Insert > Bookmark bookmarks the selection, text typed inside it
// joins it and text typed at its end does not, Show bookmarks draws its brackets, the saved file
// has the markers around exactly the bookmarked characters, and cut text takes its bookmark along.
for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid']) {
	test(`${framework}: a bookmark made from a selection follows its text and saves around it`, async ({
		page,
	}) => {
		const errors: string[] = [];
		page.on('pageerror', (error) => errors.push(error.message));
		await page.goto(`/?framework=${framework}`);
		await newDocument(page);
		const editor = page.locator('docx-editor');
		const surface = editor.locator('.ProseMirror').first();
		await surface.click();
		await page.keyboard.type('Hello world here');
		await selectInParagraph(page, 6, 5);
		const { bookmark, dialog } = await bookmarkSelection(editor, 'Place');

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
		await expect
			.poll(() => page.evaluate(() => document.getSelection()?.toString()))
			.toBe('woZrld');
		await dialog.locator('button:not(.close)', { hasText: /^Close$/ }).click();

		expect(await savedText(page, 'Place')).toContain('Hello [woZrld]Y here');
		expect(errors).toEqual([]);
	});

	test(`${framework}: a bookmark cut with its text moves to where it is pasted`, async ({
		page,
		context,
	}) => {
		await context.grantPermissions(['clipboard-read', 'clipboard-write']);
		const errors: string[] = [];
		page.on('pageerror', (error) => errors.push(error.message));
		await page.goto(`/?framework=${framework}`);
		await newDocument(page);
		const editor = page.locator('docx-editor');
		const surface = editor.locator('.ProseMirror').first();
		await surface.click();
		await page.keyboard.type('Hello world here');
		await selectInParagraph(page, 6, 5);
		await bookmarkSelection(editor, 'Place');
		await surface.focus();
		await page.keyboard.press('End');
		await page.keyboard.press('Enter');
		await page.keyboard.type('Next');

		// The editor's own selection (a negative position counts from the end), so that a caret
		// move the editor is still reading cannot undo it.
		const select = (from: number, to: number = from) =>
			editor.evaluate(
				(element, range) => {
					const view = (element as unknown as { view: EditorView }).view;
					const { doc, selection } = view.state;
					const [start, end] = range.map((pos) => (pos < 0 ? doc.content.size + pos : pos));
					const Selection = selection.constructor as typeof TextSelection;
					view.dispatch(view.state.tr.setSelection(Selection.create(doc, start!, end)));
					view.focus();
				},
				[from, to],
			);
		await select(7, 12);
		await page.keyboard.press('Control+x');
		await expect(surface.locator('p').first()).toHaveText('Hello  here');
		await select(-1, -1);
		await page.keyboard.press('Control+v');
		await expect(surface.locator('p').nth(1)).toHaveText('Nextworld');

		expect(await savedText(page, 'Place')).toContain('Hello  hereNext[world]');
		expect(errors).toEqual([]);
	});
}
