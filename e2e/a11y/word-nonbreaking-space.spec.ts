import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import type { Page } from '@playwright/test';
import { expect, openHome, test } from './support/suite';

const unsaved = (page: Page) =>
	page.evaluate(() =>
		Boolean(
			document
				.querySelector('#tabs [role="tab"][aria-selected="true"]')
				?.textContent?.includes('\u2022'),
		),
	);

test('Word inserts a nonbreaking space with the keyboard and saves it in DOCX', async ({
	page,
}, testInfo) => {
	await openHome(page);
	await page.locator('#create-row [data-create="docx"]').click();
	// Keys pressed before the new document's session is ready are lost.
	await expect(page.getByRole('tab', { name: /Document 1\.docx/u })).toBeVisible();
	await expect(page.locator('#status')).toHaveText(/^(?:Ready|Local|Saved)/u);
	const paragraph = page.locator('docx-editor .ProseMirror p').first();
	await paragraph.click();

	await page.keyboard.press('Control+Shift+Space');
	await expect.poll(() => paragraph.textContent()).toBe('\u00a0');
	await page.keyboard.press('Control+z');
	await expect.poll(() => paragraph.textContent()).toBe('');

	await page.keyboard.press('Control+b');
	await page.keyboard.insertText('blue red');
	await page.keyboard.press('Home');
	for (let i = 0; i < 4; i++) await page.keyboard.press('ArrowRight');
	await page.keyboard.press('Shift+ArrowRight');
	await page.keyboard.press('Control+Shift+Space');
	await expect.poll(() => paragraph.textContent()).toBe('blue\u00a0red');

	await expect.poll(() => unsaved(page), 'the edit marks the document unsaved').toBe(true);
	await page.keyboard.press('Control+s');
	await expect(page.locator('#status')).toHaveText('Saved to this device');
	await expect.poll(() => unsaved(page), 'the tab shows the document saved').toBe(false);
	await page.locator('#actions-more').click();
	const [download] = await Promise.all([
		page.waitForEvent('download'),
		page.getByRole('menuitem', { name: 'Download', exact: true }).click(),
	]);
	const exported = await JSZip.loadAsync(await readFile(await download.path()));
	const document = exported.file('word/document.xml');
	expect(document).not.toBeNull();
	const xml = await document?.async('string');
	expect(xml).toMatch(/<w:b(?:\s|\/|>)/u);
	expect(xml).toContain('blue\u00a0red');
	await download.saveAs(testInfo.outputPath('keyboard-nonbreaking-space.docx'));
});
