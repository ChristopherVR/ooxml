import { expect, test } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import {
	insertTableOfSize,
	newDocument,
	reveal,
	saveButton,
	setReadOnly,
	dialogByHeading,
} from './helpers';

test('Table Properties edits, undoes, validates and exports Word row settings', async ({
	page,
}) => {
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	await insertTableOfSize(page);
	const editor = page.locator('docx-editor');
	const cell = editor.locator('.ProseMirror td').first();
	await cell.click();
	await editor.getByRole('tab', { name: 'Table Layout', exact: true }).click();
	const properties = editor.getByRole('button', { name: 'Table properties', exact: true });
	await properties.click();
	const dialog = dialogByHeading(editor, 'Table properties');
	await dialog.getByRole('checkbox', { name: 'Specify height', exact: true }).check();
	await dialog.getByRole('spinbutton', { name: 'Height (inches)', exact: true }).fill('0.4');
	await dialog.getByRole('combobox', { name: 'Row height is', exact: true }).selectOption('exact');
	await dialog
		.getByRole('checkbox', { name: 'Allow row to break across pages', exact: true })
		.uncheck();
	await dialog
		.getByRole('checkbox', { name: 'Repeat as header row at the top of each page', exact: true })
		.check();
	await dialog.getByRole('spinbutton', { name: 'Top', exact: true }).fill('-1');
	await expect(dialog.getByRole('button', { name: 'OK', exact: true })).toBeDisabled();
	await dialog.getByRole('spinbutton', { name: 'Top', exact: true }).fill('0.1');
	await page.screenshot({ path: 'test-results/table-properties.png' });
	await dialog.getByRole('button', { name: 'OK', exact: true }).click();
	await expect(dialog).toBeHidden();
	await expect(editor.locator('.ProseMirror')).toBeFocused();
	await expect(editor.locator('.ProseMirror tr').first()).toHaveAttribute(
		'style',
		/height:\s*38\.4px/,
	);
	await page.keyboard.press('Control+z');
	await expect(editor.locator('.ProseMirror tr').first()).not.toHaveAttribute('style');
	await page.keyboard.press('Control+y');
	await properties.click();
	await expect(
		dialog.getByRole('spinbutton', { name: 'Height (inches)', exact: true }),
	).toHaveValue('0.4');
	await dialog.getByRole('button', { name: 'Cancel', exact: true }).click();
	const downloadPromise = page.waitForEvent('download');
	await saveButton(page).click();
	const download = await downloadPromise;
	await download.saveAs('test-results/table-properties.docx');
	const zip = await JSZip.loadAsync(await readFile((await download.path())!));
	const xml = await zip.file('word/document.xml')!.async('string');
	expect(xml).toContain('<w:cantSplit');
	expect(xml).toContain('w:val="576" w:hRule="exact"');
	expect(xml).toContain('<w:tblHeader');
	expect(xml).toContain('<w:top w:w="144"');
	await setReadOnly(page, true);
	await expect(properties).toBeDisabled();
});

test('Table Properties exports a signed left indent without changing the table cells', async ({
	page,
}) => {
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	await insertTableOfSize(page);
	const editor = page.locator('docx-editor');
	const cell = editor.locator('.ProseMirror td').first();
	await cell.click();
	await page.keyboard.type('Indent remains separate from cell data.');
	await editor.getByRole('tab', { name: 'Table Layout', exact: true }).click();
	const properties = editor.getByRole('button', { name: 'Table properties', exact: true });
	await properties.click();
	const dialog = dialogByHeading(editor, 'Table properties');
	const indent = dialog.getByRole('spinbutton', { name: 'Indent from left (inches)', exact: true });
	const alignment = dialog.getByRole('combobox', { name: 'Table alignment', exact: true });
	await expect(indent).toHaveValue('0');
	await alignment.selectOption('right');
	await expect(indent).toBeDisabled();
	await alignment.selectOption('left');
	await indent.fill('-0.25');
	await dialog.getByRole('button', { name: 'OK', exact: true }).click();
	const table = editor.locator('.ProseMirror table').first();
	await expect(table).toHaveCSS('margin-left', '-24px');
	await page.keyboard.press('Control+z');
	await expect(table).not.toHaveCSS('margin-left', '-24px');
	await page.keyboard.press('Control+y');
	await expect(table).toHaveCSS('margin-left', '-24px');
	const downloadPromise = page.waitForEvent('download');
	await saveButton(page).click();
	const download = await downloadPromise;
	const zip = await JSZip.loadAsync(await readFile((await download.path())!));
	const xml = await zip.file('word/document.xml')!.async('string');
	expect(xml).toMatch(/<w:tblInd[^>]*w:w="-360"[^>]*\/>/);
	expect(xml).toContain('Indent remains separate from cell data.');
});

test('Table Properties stays usable on a narrow ribbon and localizes the dialog', async ({
	page,
}) => {
	await page.setViewportSize({ width: 720, height: 900 });
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	await insertTableOfSize(page);
	const editor = page.locator('docx-editor');
	await editor.locator('.ProseMirror td').first().click();
	await editor.getByRole('tab', { name: 'Table Layout', exact: true }).click();
	const properties = editor.getByRole('button', { name: 'Table properties', exact: true });
	await reveal(editor, properties);
	await properties.click();
	await expect(dialogByHeading(editor, 'Table properties')).toBeVisible();
	await page.keyboard.press('Escape');
	await editor.evaluate((element) => {
		element.setAttribute('locale', 'de');
	});
	const localized = editor.getByRole('button', { name: 'Eigenschaften der Tabelle', exact: true });
	await reveal(editor, localized);
	await localized.click();
	await expect(dialogByHeading(editor, 'Tabelleneigenschaften')).toBeVisible();
	await expect(editor.getByRole('checkbox', { name: 'Höhe angeben' })).toBeVisible();
});

test('Escape gives focus back to the Table Properties button', async ({ page }) => {
	await page.setViewportSize({ width: 1700, height: 960 });
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	await insertTableOfSize(page);
	const editor = page.locator('docx-editor');
	await editor.locator('.ProseMirror td').first().click();
	await editor.getByRole('tab', { name: 'Table Layout', exact: true }).click();
	const opener = editor.getByRole('button', { name: 'Table properties', exact: true });
	await opener.click();
	await expect(dialogByHeading(editor, 'Table properties')).toBeVisible();
	await page.keyboard.press('Escape');
	await expect(dialogByHeading(editor, 'Table properties')).toBeHidden();
	await expect(opener).toBeFocused();
});

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid']) {
	test(`${framework}: prompts for a row height as soon as Specify height is enabled`, async ({
		page,
	}) => {
		await page.goto(`/?framework=${framework}`);
		await newDocument(page);
		await insertTableOfSize(page);
		const editor = page.locator('docx-editor');
		const row = editor.locator('.ProseMirror tr').first();
		await row.locator('td').first().click();
		await editor.getByRole('tab', { name: 'Table Layout', exact: true }).click();
		await editor.getByRole('button', { name: 'Table properties', exact: true }).click();
		const dialog = dialogByHeading(editor, 'Table properties');
		const specified = dialog.getByRole('checkbox', { name: 'Specify height', exact: true });
		const height = dialog.getByRole('spinbutton', { name: 'Height (inches)', exact: true });
		const ok = dialog.getByRole('button', { name: 'OK', exact: true });
		await expect(height).toBeDisabled();
		await expect(height).not.toHaveAttribute('aria-invalid');
		await specified.check();
		await expect(height).toHaveValue('');
		await expect(ok).toBeDisabled();
		await expect(height).toHaveAttribute('aria-invalid', 'true');
		await expect(height).toHaveAccessibleDescription(
			'Enter a measurement within the displayed range.',
		);
		await expect(row).not.toHaveAttribute('style');
		await height.fill('0.4');
		await expect(height).not.toHaveAttribute('aria-invalid');
		await ok.click();
		await expect(dialog).toBeHidden();
		await expect(row).toHaveAttribute('style', /height:\s*38\.4px/);
	});
}
