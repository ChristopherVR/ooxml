import { expect, test } from '@playwright/test';
import { openSample } from './helpers';

test('File > Customize Ribbon hides and restores commands', async ({ page }) => {
	await page.setViewportSize({ width: 1700, height: 800 });
	await openSample(page);
	const editor = page.locator('docx-editor');
	const events = await editor.evaluate((element) => {
		(window as unknown as { seen: string[][] }).seen = [];
		element.addEventListener('ribbon-customize', (event) =>
			(window as unknown as { seen: string[][] }).seen.push([
				...(event as CustomEvent<string[]>).detail,
			]),
		);
		return true;
	});
	expect(events).toBe(true);
	const dialog = editor.locator('office-ui-options-dialog');
	const openCustomize = async () => {
		await editor.locator('.dve-ribbon .file').click();
		await editor.locator('.dve-backstage .item', { hasText: 'Options' }).click();
		await dialog.getByRole('tab', { name: 'Customize Ribbon' }).click();
	};
	await openCustomize();
	const customizer = editor.locator('office-ui-ribbon-customizer');
	const expand = (name: string) =>
		customizer.getByRole('button', { name, exact: true, expanded: false }).click();
	await expand('Home');
	await expand('Font');
	await customizer.getByRole('checkbox', { name: 'Bold', exact: true }).first().uncheck();
	await expand('Mailings');
	await expand('Start Mail Merge');
	await customizer
		.getByRole('checkbox', { name: 'Select Recipients', exact: true })
		.first()
		.uncheck();
	await dialog.locator('[data-action="ok"]').click();
	await expect(editor.getByRole('button', { name: 'Bold', exact: true })).toBeHidden();
	expect(
		await page.evaluate(() => (window as unknown as { seen: string[][] }).seen.at(-1)),
	).toEqual(['bold', 'select-recipients']);
	await openCustomize();
	await editor.getByRole('button', { name: 'Reset all customizations' }).click();
	await dialog.locator('[data-action="ok"]').click();
	await expect(editor.getByRole('button', { name: 'Bold', exact: true })).toBeVisible();
	await editor.getByRole('tab', { name: 'Mailings' }).click();
	await expect(editor.getByRole('button', { name: 'Select Recipients' })).toBeVisible();
});

test('File > Customize Ribbon reorders groups and keeps the layout in the next session', async ({
	page,
}) => {
	await page.setViewportSize({ width: 1700, height: 800 });
	await openSample(page);
	const editor = page.locator('docx-editor');
	const dialog = editor.locator('office-ui-options-dialog');
	const openCustomize = async () => {
		await editor.locator('.dve-ribbon .file').click();
		await editor.locator('.dve-backstage .item', { hasText: 'Options' }).click();
		await dialog.getByRole('tab', { name: 'Customize Ribbon' }).click();
	};
	const homeGroups = () =>
		editor
			.locator('#dve-panel-home > .ribbon-group')
			.evaluateAll((groups) =>
				groups.slice(0, 2).map((group) => (group as HTMLElement).dataset.label),
			);
	expect(await homeGroups()).toEqual(['Clipboard', 'Font']);
	await openCustomize();
	await editor
		.locator('office-ui-ribbon-customizer')
		.getByRole('button', { name: 'Home', exact: true })
		.click();
	await editor.getByRole('button', { name: 'Move Font up' }).click();
	await expect(editor.getByRole('button', { name: 'Move Font down' })).toBeFocused();
	await dialog.locator('[data-action="ok"]').click();
	expect(await homeGroups()).toEqual(['Font', 'Clipboard']);
	await openSample(page);
	expect(await homeGroups()).toEqual(['Font', 'Clipboard']);
	await openCustomize();
	await editor.getByRole('button', { name: 'Reset all customizations' }).click();
	await dialog.locator('[data-action="ok"]').click();
	expect(await homeGroups()).toEqual(['Clipboard', 'Font']);
});

test('Customize Ribbon makes a tab with a moved group, and exports and imports the layout', async ({
	page,
}) => {
	await page.setViewportSize({ width: 1700, height: 800 });
	await openSample(page);
	const editor = page.locator('docx-editor');
	const dialog = editor.locator('office-ui-options-dialog');
	const customizer = editor.locator('office-ui-ribbon-customizer');
	const openCustomize = async () => {
		await editor.locator('.dve-ribbon .file').click();
		await editor.locator('.dve-backstage .item', { hasText: 'Options' }).click();
		await dialog.getByRole('tab', { name: 'Customize Ribbon' }).click();
	};
	await openCustomize();
	await customizer.getByRole('button', { name: 'New Tab' }).click();
	await customizer.getByRole('textbox').fill('Mine');
	await customizer.getByRole('textbox').press('Enter');
	await customizer.getByRole('button', { name: 'Home', exact: true }).click();
	await customizer.getByRole('combobox', { name: 'Tab of Font' }).selectOption({ label: 'Mine' });
	const download = page.waitForEvent('download');
	await customizer.getByRole('button', { name: 'Export layout' }).click();
	const file = await (await download).path();
	await customizer.getByRole('button', { name: 'Reset all customizations' }).click();
	await expect(editor.getByRole('tab', { name: 'Mine' })).toHaveCount(0);
	await customizer.locator('input[type="file"]').setInputFiles(file);
	await dialog.locator('[data-action="ok"]').click();
	await editor.getByRole('tab', { name: 'Mine' }).click();
	await expect(editor.getByRole('button', { name: 'Bold', exact: true })).toBeVisible();
});

test('Tell me opens a Mailings command directly from Home', async ({ page }) => {
	await page.setViewportSize({ width: 1700, height: 800 });
	await openSample(page);
	const editor = page.locator('docx-editor');
	await expect(editor.getByRole('tab', { name: 'Home' })).toHaveAttribute('aria-selected', 'true');
	await editor.getByRole('searchbox', { name: 'Tell me what you want to do' }).fill('envelopes');
	await editor.getByRole('option', { name: 'Envelopes' }).click();
	await expect(editor.getByRole('tab', { name: 'Mailings' })).toHaveAttribute(
		'aria-selected',
		'true',
	);
	await expect(editor.getByRole('textbox', { name: 'Delivery address' })).toBeFocused();
});
