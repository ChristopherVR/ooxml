import { expect, test } from '@playwright/test';
import { clickInEditor, editorSelectionText, newDocument } from './helpers';

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid']) {
	test(`${framework}: status word count opens the whole document and selected text counts`, async ({
		page,
	}) => {
		await page.setViewportSize({ width: 1440, height: 850 });
		await page.goto(`/?framework=${framework}`);
		await newDocument(page);
		const editor = page.locator('docx-editor');
		const surface = editor.locator('.ProseMirror');
		await surface.click();
		await page.keyboard.type('alpha beta gamma');

		const words = editor.locator('.dve-status button[data-item="words"]');
		await expect(words).toHaveText('3 words');
		await words.click();
		const dialog = editor.getByRole('dialog', { name: 'Word count', exact: true });
		await expect(dialog).toBeFocused();
		await expect(dialog.locator('strong').first()).toHaveText('3');
		expect((await dialog.boundingBox())!.y).toBeLessThan((await words.boundingBox())!.y);
		await dialog.getByRole('button', { name: 'Close', exact: true }).click();
		await expect(dialog).toBeHidden();
		await expect(words).toBeFocused();

		await clickInEditor(surface.locator('p').first());
		await page.keyboard.press('Home');
		await page.keyboard.press('Control+Shift+ArrowRight');
		await expect.poll(async () => (await editorSelectionText(editor)).trim()).toBe('alpha');
		await words.press('Enter');
		await expect(dialog.locator('strong').first()).toHaveText('1');
		await page.keyboard.press('Escape');
		await expect(dialog).toBeHidden();
		await expect(words).toBeFocused();
	});
}
