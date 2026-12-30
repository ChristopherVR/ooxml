import { readFile } from 'node:fs/promises';
import type { Page } from '@playwright/test';
import JSZip from 'jszip';
import { axeViolations } from './support/axe';
import { excelWorkbook, wordDocument } from './support/fixtures';
import { expect, openHome, settle, test } from './support/suite';

async function chooseZip(page: Page, buffer: Buffer, name = 'Repair workshop.zip') {
	const pick = page.waitForEvent('filechooser');
	await page.getByRole('button', { name: 'Import project ZIP' }).press('Enter');
	await (await pick).setFiles({ name, mimeType: 'application/zip', buffer });
	const dialog = page.getByRole('dialog', { name: 'Import project ZIP' });
	await expect(dialog).toBeVisible();
	return dialog;
}
async function archive() {
	const zip = new JSZip();
	zip.file('Notes.docx', (await wordDocument()).buffer);
	zip.file('Costs.xlsx', (await excelWorkbook()).buffer);
	return zip.generateAsync({ type: 'nodebuffer' });
}

test('the Office ZIP creates independent local copies and a bookmark after a review', async ({
	page,
}) => {
	await openHome(page);
	for (const id of ['meeting-notes', 'budget']) {
		await page.locator('#create-new').click();
		await page.locator('#dialog [data-template-id="' + id + '"]').click();
		await page.waitForURL(/#\/file\//u);
		await page.locator('#tabs [data-home]').click();
	}
	await page.locator('#select-files').check();
	await page.locator('#project-selected').click();
	const name = page.getByRole('textbox', { name: 'Project name' });
	await name.fill('Team handoff');
	await name.press('Enter');
	await expect(page.locator('#home-title')).toHaveText('Team handoff');
	const original = page.url();
	await page.locator('#select-files').check();
	const [download] = await Promise.all([
		page.waitForEvent('download'),
		page.getByRole('button', { name: 'Download ZIP' }).click(),
	]);
	await page.locator('#project-switch').click();
	const dialog = await chooseZip(
		page,
		await readFile(await download.path()),
		download.suggestedFilename(),
	);
	await expect(name).toHaveValue('Team handoff (2)');
	await expect(dialog).toContainText('Meeting notes (2).docx');
	await expect(dialog).toContainText('Monthly budget (2).xlsx');
	await expect(dialog.getByRole('checkbox')).toHaveCount(2);
	await dialog.getByRole('button', { name: 'Clear all' }).click();
	await expect(dialog.getByRole('button', { name: 'Import project', exact: true })).toBeDisabled();
	await dialog.getByRole('button', { name: 'Select all' }).click();
	await dialog.getByRole('checkbox', { name: /budget/u }).uncheck();
	await expect(dialog).toContainText('1 of 2 selected');
	await name.press('Enter');
	await expect(page.locator('#home-title')).toHaveText('Team handoff (2)');
	await expect(page.locator('#files strong')).toHaveText(['Meeting notes (2).docx']);
	expect(page.url()).not.toEqual(original);
	await page.reload();
	await expect(page.locator('#files strong')).toHaveText(['Meeting notes (2).docx']);
	await page.locator('#files [data-open]').click();
	await expect(page.locator('.document-host:not([hidden]) .ProseMirror').first()).toContainText(
		/workshop/iu,
	);
	await page.goto(original);
	await expect(page.locator('#files strong')).toHaveCount(2);
	await expect(page.locator('#files')).not.toContainText('(2)');
});

test('a phone review keeps an unfinished project and imports nothing on Cancel or an invalid ZIP', async ({
	page,
}) => {
	await openHome(page);
	await page.locator('#rail [data-library=project]').click();
	const name = page.getByRole('textbox', { name: 'Project name' });
	await name.fill('My own project');
	await page.setViewportSize({ width: 320, height: 720 });
	const dialog = await chooseZip(page, await archive());
	await expect(name).toHaveValue('Repair workshop');
	await expect(name).toBeFocused();
	await settle(page);
	expect(await dialog.evaluate((e) => e.scrollWidth <= e.clientWidth)).toBe(true);
	expect(await axeViolations(page)).toEqual([]);
	await page.keyboard.press('Escape');
	await expect(name).toHaveValue('My own project');
	await expect(page.getByRole('button', { name: 'Import project ZIP' })).toBeFocused();
	await chooseZip(page, Buffer.from('PRIVATE broken zip'));
	await expect(dialog.getByRole('alert')).toContainText('Office could not read');
	await expect(dialog).not.toContainText('PRIVATE');
	await dialog.getByRole('button', { name: 'Go back' }).click();
	await expect(name).toHaveValue('My own project');
	await page.keyboard.press('Escape');
	await expect(page.locator('#files [data-open]')).toHaveCount(0);
});

test('a workshop ZIP includes the changed cost and recalculated balances without saving', async ({
	page,
}) => {
	await openHome(page);
	await page.locator('#create-new').click();
	await page.getByRole('button', { name: /Try a sample project/u }).click();
	const dialog = page.getByRole('dialog', { name: 'Sample project' });
	await dialog.getByRole('button', { name: 'Create project' }).click();
	await expect(page.locator('#files strong')).toHaveCount(5, { timeout: 45000 });
	await page
		.locator('#files [data-open]')
		.filter({ hasText: 'Workshop budget.xlsx' })
		.first()
		.click();
	await page.waitForURL(/#\/file\//u);
	await expect(page.locator('css:light=#status')).toHaveText('Ready', { timeout: 60000 });
	const address = page.locator('xlsx-editor [part="name-box"]').first();
	await address.fill('C4');
	await address.press('Enter');
	await expect(page.locator('xlsx-editor [part="formula-bar"] textarea').first()).toHaveValue(
		'135',
	);
	await page.keyboard.press('F2');
	await page.keyboard.press('Control+a');
	await page.keyboard.type('140');
	await page.keyboard.press('Enter');
	const tab = page.locator('#tabs [role=tab]').filter({ hasText: 'Workshop budget.xlsx' });
	await expect(tab).toContainText('•');
	await page.locator('#tabs [data-home]').click();
	await page.locator('#select-files').check();
	const [download] = await Promise.all([
		page.waitForEvent('download'),
		page.getByRole('button', { name: 'Download ZIP' }).click(),
	]);
	const project = await JSZip.loadAsync(await readFile(await download.path()));
	expect(Object.keys(project.files)).toHaveLength(5);
	const workbook = await JSZip.loadAsync(
		await project.file('Workshop budget.xlsx')!.async('nodebuffer'),
	);
	const sheet = await workbook.file('xl/worksheets/sheet1.xml')!.async('string');
	const totals = await page.evaluate((xml) => {
		const rows = new DOMParser().parseFromString(xml, 'application/xml');
		return ['C4', 'C10', 'D10'].map((cell) => {
			const node = rows.querySelector(`c[r="${cell}"]`);
			return [node?.querySelector('f')?.textContent, node?.querySelector('v')?.textContent];
		});
	}, sheet);
	expect(totals).toEqual([
		[undefined, '140'],
		['SUM(C4:C9)', '275'],
		['SUM(D4:D9)', '75'],
	]);
	await expect(tab).toContainText('•');
});

test('the sample project creates only the chosen examples after review and can be reopened', async ({
	page,
}) => {
	await openHome(page);
	await page.locator('#create-new').click();
	const example = page.getByRole('button', { name: /Try a sample project/u });
	await example.press('Enter');
	const sample = page.getByRole('dialog', { name: 'Sample project' });
	await expect(sample.getByRole('checkbox')).toHaveCount(5);
	await expect(sample.getByRole('textbox', { name: 'Project name' })).toHaveValue(
		'Repair workshop',
	);
	await expect(page.locator('#files tr')).toHaveCount(0);
	await page.keyboard.press('Escape');
	await expect(example).toBeFocused();
	await expect(page.locator('#dialog [data-template-id]')).toHaveCount(8);
	await page.keyboard.press('Escape');
	await expect(page.locator('#files tr')).toHaveCount(0);

	await page.locator('#rail [data-library=project]').click();
	await example.press('Enter');
	await sample.getByRole('checkbox', { name: /Meeting notes/u }).uncheck();
	await sample.getByRole('textbox', { name: 'Project name' }).fill('Library repairs');
	await expect(sample.getByRole('status')).toContainText('4 of 5 selected');
	await sample.getByRole('button', { name: 'Create project' }).click();
	await expect(page.locator('#home-title')).toHaveText('Library repairs', { timeout: 45000 });
	await expect(page.locator('#files strong')).toHaveCount(4);
	const names = (await page.locator('#files strong').allTextContents()).sort();
	expect(names).toEqual([
		'Project brief.docx',
		'Project update.pptx',
		'Workshop budget.xlsx',
		'Workshop flow.vsdx',
	]);
	await page.reload();
	await expect(page.locator('#home-title')).toHaveText('Library repairs');
	await expect(page.locator('#files strong')).toHaveCount(4);
	await page.locator('#project-switch').click();
	await example.click();
	await expect(sample).toContainText('Project brief (2).docx');
	await expect(sample).toContainText('Meeting notes.docx');
	await sample.getByRole('button', { name: 'Cancel' }).click();
	await expect(example).toBeFocused();
	await page.keyboard.press('Escape');
	await expect(page.locator('#files strong')).toHaveCount(4);
});

test('the phone sample review can be cancelled during generation without creating a file', async ({
	page,
}) => {
	await page.setViewportSize({ width: 320, height: 620 });
	await openHome(page);
	await page.locator('#create-new').click();
	await page.getByRole('button', { name: /Try a sample project/u }).click();
	const dialog = page.getByRole('dialog', { name: 'Sample project' });
	await expect(dialog.getByRole('checkbox')).toHaveCount(5);
	await settle(page);
	expect(await dialog.evaluate((node) => node.scrollWidth <= node.clientWidth)).toBe(true);
	expect(await axeViolations(page)).toEqual([]);
	// Hold the first engine load until the user has returned to the template gallery.
	let resume!: () => void;
	const waiting = new Promise<void>((resolve) => {
		resume = resolve;
	});
	await page.route('**/*.js', async (route) => {
		await waiting;
		await route.fallback();
	});
	try {
		await dialog.getByRole('button', { name: 'Create project' }).click();
		await expect(dialog.getByRole('status')).toContainText('Preparing Project brief.docx');
		await dialog.getByRole('button', { name: 'Cancel' }).click();
		await expect(page.getByRole('dialog', { name: 'Create a file' })).toBeVisible();
	} finally {
		resume();
		await page.unrouteAll({ behavior: 'wait' });
	}
	await page.keyboard.press('Escape');
	await page.reload();
	await expect(page.locator('#empty-title')).toBeVisible();
	await expect(page.locator('#files tr')).toHaveCount(0);
});

test('retrying the project after storage failure groups the same files exactly once', async ({
	page,
}) => {
	await openHome(page);
	await page.locator('#rail [data-library=project]').click();
	const dialog = await chooseZip(page, await archive());
	await expect(dialog.getByRole('checkbox')).toHaveCount(2);
	await page.evaluate(() => {
		const save = Storage.prototype.setItem;
		Storage.prototype.setItem = function (key, value) {
			if (key.startsWith('ooxml-suite-projects-')) {
				Storage.prototype.setItem = save;
				throw new DOMException('PRIVATE DETAILS', 'QuotaExceededError');
			}
			save.call(this, key, value);
		};
	});
	await dialog.getByRole('button', { name: 'Import project', exact: true }).click();
	await expect(dialog.getByRole('alert')).toContainText('copies are in My files');
	await expect(dialog).not.toContainText('PRIVATE');
	await expect(dialog.getByRole('checkbox').first()).toBeDisabled();
	await dialog.getByRole('button', { name: 'Finish project' }).click();
	await expect(page.locator('#home-title')).toHaveText('Repair workshop');
	await expect(page.locator('#files strong')).toHaveCount(2);
	await page.locator('#rail [data-library=files]').click();
	await expect(page.locator('#files strong')).toHaveCount(2);
});

test('cancel stops the ZIP reader without replacing the project draft or creating files', async ({
	page,
}) => {
	await openHome(page);
	await page.locator('#rail [data-library=project]').click();
	const name = page.getByRole('textbox', { name: 'Project name' });
	await name.fill('Plans in progress');
	await page.evaluate(() => {
		const start = Worker.prototype.postMessage;
		Worker.prototype.postMessage = function (...args: unknown[]) {
			if (args[0] instanceof Blob) {
				Worker.prototype.postMessage = start;
				document.documentElement.dataset.zipReader = 'waiting';
				const terminate = this.terminate.bind(this);
				this.terminate = () => {
					terminate();
					document.documentElement.dataset.zipReader = 'stopped';
				};
				return;
			}
			Reflect.apply(start, this, args);
		};
	});
	const dialog = await chooseZip(page, await archive());
	await expect(page.locator('html')).toHaveAttribute('data-zip-reader', 'waiting');
	await dialog.getByRole('button', { name: 'Cancel' }).click();
	await expect(page.locator('html')).toHaveAttribute('data-zip-reader', 'stopped');
	await expect(name).toHaveValue('Plans in progress');
	await page.keyboard.press('Escape');
	await expect(page.locator('#files [data-open]')).toHaveCount(0);
});
