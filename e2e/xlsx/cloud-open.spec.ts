import { expect, test } from '@playwright/test';
import { getCell, loadXlsx } from 'ooxml-core/xlsx';
import {
	FRAMEWORKS,
	editor,
	editorProperty,
	goToCell,
	newWorkbook,
	openLanding,
	pageErrors,
	typeInActiveCell,
} from './helpers';
import { graphDouble, openCloudPlace, OWN, signIn } from './support/onedrive-graph';

test('File > Open > OneDrive opens, saves back to the item, keeps failed saves dirty, and opens other drives read-only', async ({
	page,
}) => {
	const errors = pageErrors(page);
	const graph = await graphDouble(page);
	await newWorkbook(page);
	await openCloudPlace(page);
	await signIn(page);

	const cloud = editor(page).locator('office-ui-cloud-files');
	await cloud.locator('[data-view="files"]').click();
	await expect(cloud.locator('[data-entry]')).toHaveCount(2);
	await cloud.locator('[data-entry]', { hasText: 'Plan.xlsx' }).click();
	await expect.poll(() => editorProperty<string>(page, 'fileName')).toBe('Plan.xlsx');
	await expect(editor(page).locator('[part="sheet-tabs"]')).toContainText('Cloud plan');
	expect(await editorProperty<boolean>(page, 'readOnly')).toBe(false);

	// An edit saved with Ctrl+S goes to the same OneDrive item and then marks the workbook clean.
	await goToCell(page, 'B2');
	await typeInActiveCell(page, '42');
	await expect.poll(() => editorProperty<boolean>(page, 'dirty')).toBe(true);
	await page.keyboard.press('Control+s');
	await expect.poll(() => graph.uploads.length).toBe(1);
	expect(graph.uploads[0]).toMatchObject({ drive: OWN, id: 'item-plan' });
	const saved = await loadXlsx(graph.uploads[0]!.bytes);
	expect(getCell(saved.sheets[0]!, 1, 1)?.value).toBe(42);
	await expect.poll(() => editorProperty<boolean>(page, 'dirty')).toBe(false);

	// A failed upload stays unsaved and reports the error.
	graph.failUploads = true;
	await goToCell(page, 'B3');
	await typeInActiveCell(page, '7');
	await page.keyboard.press('Control+s');
	await expect(editor(page)).toContainText('OneDrive request failed');
	expect(await editorProperty<boolean>(page, 'dirty')).toBe(true);
	expect(graph.uploads).toHaveLength(1);
	graph.failUploads = false;
	await page.keyboard.press('Control+s');
	await expect.poll(() => graph.uploads.length).toBe(2);
	await expect.poll(() => editorProperty<boolean>(page, 'dirty')).toBe(false);

	// A file on another drive opens read-only (the demo allows edits on the user's own drive only).
	await openCloudPlace(page);
	await editor(page).locator('office-ui-cloud-files [data-view="recent"]').click();
	await editor(page)
		.locator('office-ui-cloud-files [data-entry]', { hasText: 'Shared.xlsx' })
		.click();
	await expect.poll(() => editorProperty<string>(page, 'fileName')).toBe('Shared.xlsx');
	await expect.poll(() => editorProperty<boolean>(page, 'readOnly')).toBe(true);
	await expect(editor(page).locator('[part="sheet-tabs"]')).toContainText('Shared sheet');
	expect(errors).toEqual([]);
});

for (const framework of FRAMEWORKS)
	test(`File > Open offers the OneDrive place in ${framework}`, async ({ page }) => {
		await openLanding(page, framework);
		await page.locator('#blank').click();
		await editor(page).getByRole('button', { name: 'File', exact: true }).click();
		await editor(page).locator('[data-backstage-item="open"]').click();
		const places = editor(page).locator('office-ui-open-places');
		await expect(places.getByRole('tab')).toHaveText(['This device', 'OneDrive']);
		await places.getByRole('tab', { name: 'OneDrive' }).click();
		await expect(editor(page).locator('office-ui-cloud-files')).toBeVisible();
	});

for (const framework of FRAMEWORKS)
	test(`Open from OneDrive on the start page opens a file and saves to the same item in ${framework}`, async ({
		page,
	}) => {
		const graph = await graphDouble(page);
		await openLanding(page, framework);
		await page.locator('#onedrive').click();
		const dialog = page.locator('ooxml-demo-cloud-picker');
		await dialog.getByRole('button', { name: 'Sign in', exact: true }).click();
		await page.getByText('Quick personal test').click();
		await page.getByLabel('Access token').fill('test-token');
		await page.getByRole('button', { name: 'Continue' }).click();
		await dialog.locator('[data-view="files"]').click();
		await dialog.locator('[data-entry]', { hasText: 'Plan.xlsx' }).click();
		await expect(dialog).toBeHidden();
		await expect.poll(() => editorProperty<string>(page, 'fileName')).toBe('Plan.xlsx');
		await expect(editor(page).locator('[part="sheet-tabs"]')).toContainText('Cloud plan');
		expect(await editorProperty<boolean>(page, 'readOnly')).toBe(false);
		await goToCell(page, 'B2');
		await typeInActiveCell(page, '42');
		await page.keyboard.press('Control+s');
		await expect.poll(() => graph.uploads.length).toBe(1);
		expect(graph.uploads[0]).toMatchObject({ drive: OWN, id: 'item-plan' });
		await expect.poll(() => editorProperty<boolean>(page, 'dirty')).toBe(false);
	});
