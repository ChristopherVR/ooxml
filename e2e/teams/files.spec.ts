import { readFile } from 'node:fs/promises';
import { expect, test } from '@playwright/test';
import type { TeamsApp } from '../../src/ui/src/teams/app/teams-app';

test('closes the workbook form with Escape and restores the Shared toolbar trigger', async ({
	page,
}) => {
	await page.goto(`/?local=1&name=Ada&room=workbook-form-keyboard-${Date.now()}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
	await page.locator('teams-app').evaluate((element) => {
		const app = element as TeamsApp;
		app.uploadFile = async () => {
			throw new Error('Cancel should not upload a file');
		};
		app.workspaceId = 'workbook-form-keyboard-' + Date.now();
	});
	await page.getByRole('tab', { name: 'Shared', exact: true }).click();
	const trigger = page.getByRole('button', { name: '+ New', exact: true });
	const form = page.getByRole('form', { name: 'Create Excel workbook', exact: true });
	await expect(trigger).toBeEnabled();
	await trigger.press('ArrowDown');
	await page.getByRole('menuitem', { name: 'New Excel workbook', exact: true }).press('Enter');
	const name = form.getByRole('textbox', { name: 'Workbook name', exact: true });
	await expect(name).toBeFocused();
	await name.fill('Discard this draft');
	await page.keyboard.press('Escape');
	await expect(form).toHaveCount(0);
	await expect(trigger).toBeFocused();

	await page.keyboard.press('ArrowDown');
	await page.keyboard.press('Enter');
	await expect(name).toHaveValue('');
	await form.getByRole('button', { name: 'Cancel', exact: true }).press('Enter');
	await expect(form).toHaveCount(0);
	await expect(trigger).toBeFocused();
});

test('creates a workbook and uploads, retries and searches channel files', async ({ page }) => {
	test.setTimeout(90_000);
	await page.route('**/content/*', async (route) => {
		const name = new URL(route.request().url()).pathname.split('/').pop()!;
		const bytes = await page.evaluate(
			(name) => (window as unknown as { copies: Record<string, number[]> }).copies[name],
			name,
		);
		await route.fulfill({ body: Buffer.from(bytes ?? []) });
	});
	await page.goto('/?local=1&name=Ada&room=files-start');
	await page.locator('teams-app').evaluate((element) => {
		const app = element as TeamsApp;
		const storage = window as unknown as { copies: Record<string, number[]>; failNext?: boolean };
		storage.copies = {};
		app.uploadFile = async (file) => {
			if (storage.failNext) {
				storage.failNext = false;
				throw new Error('Storage offline');
			}
			storage.copies[file.name] = Array.from(new Uint8Array(await (file as File).arrayBuffer()));
			return { url: `${location.origin}/content/${file.name}` };
		};
		app.workspaceId = `files-${Date.now()}`;
	});
	await expect
		.poll(() =>
			page
				.locator('teams-app')
				.evaluate((el) => (el as TeamsApp).client?.getState().canUploadFiles),
		)
		.toBe(true);
	await page
		.locator('teams-app')
		.evaluate((element) => (element as TeamsApp).client!.createChannel('Finance'));
	await expect(page.getByRole('heading', { name: '# Finance' })).toBeVisible();
	await page.getByRole('tab', { name: 'Shared', exact: true }).click();
	await expect(page.getByRole('toolbar', { name: 'File actions' })).toBeVisible();
	await expect(page.getByRole('textbox', { name: 'Website URL' })).toHaveCount(0);
	await expect(page.getByRole('table', { name: 'Shared files' })).toBeVisible();
	await expect(page.getByRole('columnheader', { name: 'Name', exact: true })).toBeVisible();
	const newCommand = page.getByRole('button', { name: '+ New', exact: true });
	const newWorkbook = page.getByRole('menuitem', { name: 'New Excel workbook', exact: true });
	await newCommand.press('ArrowDown');
	await expect(newWorkbook).toBeFocused();
	await newWorkbook.press('Escape');
	await expect(newCommand).toBeFocused();
	await expect(newWorkbook).toBeHidden();
	await newCommand.press('Enter');
	await newWorkbook.press('Enter');
	await expect(page.getByRole('textbox', { name: 'Workbook name', exact: true })).toBeFocused();
	await page.getByRole('button', { name: 'Cancel', exact: true }).press('Enter');
	await expect(page.getByRole('textbox', { name: 'Workbook name', exact: true })).toHaveCount(0);
	await expect(newCommand).toBeFocused();
	await newCommand.press('Enter');
	await newWorkbook.press('Enter');
	await page.getByRole('textbox', { name: 'Workbook name', exact: true }).fill('Budget');
	await page.getByRole('button', { name: 'Create workbook', exact: true }).click();
	await expect(page.getByRole('button', { name: 'Edit workbook', exact: true })).toBeVisible({
		timeout: 60_000,
	});
	await expect
		.poll(() =>
			page
				.locator('xlsx-editor')
				.evaluate(
					(el) =>
						(el as HTMLElement & { workbook?: { sheets: { name: string }[] } }).workbook?.sheets[0]
							?.name,
				),
		)
		.toBe('Sheet1');
	await page.getByRole('button', { name: 'Close preview', exact: true }).click();
	const original = await readFile(
		new URL('../../src/core/xlsx/__fixtures__/openpyxl-features.xlsx', import.meta.url),
	);
	await page.evaluate(() => ((window as unknown as { failNext: boolean }).failNext = true));
	await page.getByLabel('Upload files', { exact: true }).setInputFiles([
		{
			name: 'Budget.xlsx',
			mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
			buffer: original,
		},
		{
			name: 'Notes.md',
			mimeType: 'text/markdown',
			buffer: Buffer.from('# Project notes\nUpload review'),
		},
	]);
	await expect(page.getByRole('alert')).toContainText('could not be uploaded');
	await page.getByRole('button', { name: 'Retry sharing files', exact: true }).click();
	await expect(page.getByRole('button', { name: /^Open / })).toHaveCount(3);
	const nameColumn = page.getByRole('columnheader', { name: 'Name', exact: true });
	const nameSort = nameColumn.getByRole('button', { name: 'Name', exact: true });
	await nameSort.press('Enter');
	await expect(nameColumn).toHaveAttribute('aria-sort', 'ascending');
	expect(
		(await page.getByRole('button', { name: /^Open / }).allTextContents()).map((name) =>
			name.trim(),
		),
	).toEqual(['Budget.xlsx', 'Budget.xlsx', 'Notes.md']);
	await nameSort.press('Enter');
	await expect(nameColumn).toHaveAttribute('aria-sort', 'descending');
	expect(
		(await page.getByRole('button', { name: /^Open / }).allTextContents()).map((name) =>
			name.trim(),
		),
	).toEqual(['Notes.md', 'Budget.xlsx', 'Budget.xlsx']);
	await page
		.getByRole('columnheader', { name: 'Shared on', exact: true })
		.getByRole('button')
		.click();
	await expect(nameColumn).not.toHaveAttribute('aria-sort');
	await page.screenshot({ path: test.info().outputPath('shared-files-desktop.png') });
	await page.setViewportSize({ width: 390, height: 844 });
	await expect(page.getByRole('button', { name: 'Upload', exact: true })).toBeVisible();
	const mobileAction = page.getByRole('button', { name: 'More actions for Notes.md', exact: true });
	const actionBounds = (await mobileAction.boundingBox())!;
	expect(actionBounds.x + actionBounds.width).toBeLessThanOrEqual(390);
	await page.screenshot({ path: test.info().outputPath('shared-files-mobile.png') });
	const bounds = await page.locator('teams-app').evaluate((element) => {
		const root = element.shadowRoot!;
		const panel = root.querySelector('teams-files-panel')!;
		return {
			width: innerWidth,
			scroll: document.documentElement.scrollWidth,
			main: root.querySelector('.main')!.getBoundingClientRect().right,
			panel: panel.getBoundingClientRect().right,
			list: panel.shadowRoot!.querySelector('.file-list')!.getBoundingClientRect().right,
		};
	});
	expect(bounds.scroll).toBeLessThanOrEqual(bounds.width);
	for (const edge of [bounds.main, bounds.panel, bounds.list])
		expect(edge).toBeLessThanOrEqual(bounds.width);
	await page.setViewportSize({ width: 1280, height: 720 });
	await page.getByRole('searchbox', { name: 'Search files', exact: true }).fill('notes ada');
	await expect(page.getByRole('button', { name: /^Open / })).toHaveCount(1);
	await page.getByRole('button', { name: /^Open / }).click();
	await expect(page.getByRole('heading', { name: 'Project notes', exact: true })).toBeVisible();
	await page.getByRole('button', { name: 'Close preview', exact: true }).click();
	await page.getByRole('searchbox', { name: 'Search files', exact: true }).fill('budget');
	await expect(page.getByRole('button', { name: /^Open / })).toHaveCount(2);
	const budgets = await page.locator('teams-app').evaluate((element) =>
		(element as TeamsApp)
			.client!.getState()
			.files.filter((file) => file.name === 'Budget.xlsx')
			.map((file) => file.url),
	);
	expect(new Set(budgets).size).toBe(2);
	await page.getByRole('searchbox', { name: 'Search files', exact: true }).fill('absent');
	await expect(page.getByRole('cell', { name: 'No matching files.', exact: true })).toBeVisible();
});

test('finds equivalent accented filenames in Shared and Add a tab without renaming attachments', async ({
	page,
}) => {
	await page.goto(`/?local=1&name=Ada&room=files-accent-${Date.now()}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
	const decomposed = 'Re\u0301sume\u0301.xlsx';
	await page.locator('teams-app').evaluate((element, name) => {
		const client = (element as TeamsApp).client!;
		client.workspace.chat.post(client.getState().selectedChannelId, {
			text: 'Shared resources',
			attachments: [{ name, kind: 'xlsx', url: `${location.origin}/content/resume.xlsx` }],
		});
	}, decomposed);
	await page.getByRole('tab', { name: 'Shared', exact: true }).click();
	const search = page.getByRole('searchbox', { name: 'Search files', exact: true });
	await search.fill('RÉSUMÉ');
	const file = page.getByRole('button', { name: /^Open / });
	await expect(file).toHaveCount(1);
	expect((await file.textContent())?.trim()).toBe(decomposed);
	await search.fill('resume');
	await expect(page.getByRole('cell', { name: 'No matching files.', exact: true })).toBeVisible();
	await search.fill('');
	await expect(file).toHaveCount(1);
	await page.getByRole('button', { name: 'Add tab', exact: true }).click();
	const dialog = page.getByRole('dialog', { name: 'Add a tab', exact: true });
	await dialog.getByRole('button', { name: 'Choose Excel', exact: true }).click();
	const pickerSearch = dialog.getByRole('searchbox', { name: 'Search shared files', exact: true });
	await pickerSearch.fill('RÉSUMÉ');
	const matchingFile = dialog.getByRole('radio', {
		name: new RegExp(decomposed.replace('.', '\\.')),
	});
	await expect(matchingFile).toHaveCount(1);
	await matchingFile.check();
	await expect(dialog.getByRole('button', { name: 'Save', exact: true })).toBeEnabled();
	await pickerSearch.fill('resume');
	await expect(dialog.getByText('No matching files.', { exact: true })).toBeVisible();
});
