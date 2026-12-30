import { expect, openHome, test } from './support/suite';

test('a worksheet in a document is edited over it and stored in it', async ({ page }) => {
	await openHome(page);
	await page.locator('[data-create="docx"]').click();
	const word = page.locator('docx-editor');
	await word.locator('.ProseMirror').first().click({ timeout: 60_000 });
	await word.getByRole('tab', { name: 'Insert', exact: true }).click();
	await word.getByRole('button', { name: 'Object', exact: true }).click();
	const dialog = word.locator('office-ui-dialog[open]');
	const types = dialog.getByLabel('Object type');
	await expect(types.getByRole('option')).toHaveText([
		'Excel Worksheet',
		'PowerPoint Presentation',
		'Word Document',
		'Visio Drawing',
	]);
	// The dialog works without a pointer.
	await types.selectOption({ label: 'Excel Worksheet' });
	await types.press('Enter');

	const object = page.getByRole('region', { name: 'Excel Worksheet.xlsx in Document 1.docx' });
	await expect(object.locator('xlsx-editor')).toBeVisible({ timeout: 60_000 });
	await expect(page.locator('.object-editor .document-loading')).toHaveCount(0, {
		timeout: 60_000,
	});
	await page.keyboard.type('Hello');
	await page.keyboard.press('Enter');
	await object.getByRole('button', { name: 'Save and return to Document 1.docx' }).click();
	await expect(object).toHaveCount(0);
	await expect(word.locator('.ProseMirror').first()).not.toContainText('Hello');

	// Opened again, the object still has the text.
	const picture = word.locator('.ProseMirror img[alt="Excel Worksheet"]');
	await picture.dblclick();
	await expect(object.locator('xlsx-editor')).toBeVisible({ timeout: 60_000 });
	await expect(page.locator('.object-editor .document-loading')).toHaveCount(0, {
		timeout: 60_000,
	});
	await page.keyboard.press('Control+Home');
	await expect(object.locator('xlsx-editor [part="formula-bar"] textarea')).toHaveValue('Hello');
	await object.getByRole('button', { name: 'Close without saving' }).click();
	await expect(object).toHaveCount(0);
	await expect(page.getByRole('region', { name: 'Office errors' })).toBeHidden();
});
