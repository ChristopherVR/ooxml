import { readFile } from 'node:fs/promises';
import type { Page } from '@playwright/test';
import JSZip from 'jszip';
import { axeViolations } from './support/axe';
import { excelWorkbook, wordDocument } from './support/fixtures';
import { expect, openHome, settle, test, whileOffline } from './support/suite';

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

test('compare a revised ZIP offline after searching the project and import only the differences', async ({
	page,
	context,
}) => {
	await openHome(page);
	await page.waitForFunction(() => !!navigator.serviceWorker.controller, undefined, {
		timeout: 20_000,
	});
	const original = await archive();
	const projects = page.locator('#rail [data-library=project]');
	await projects.click();
	const dialog = await chooseZip(page, original);
	const submit = dialog.getByRole('button', { name: 'Import project', exact: true });
	await expect(dialog.getByRole('combobox')).toHaveCount(0);
	await submit.click();
	await expect(page.locator('#files strong')).toHaveCount(2);
	const first = page.url();
	// Warm the readers through a search, without ever opening Compare text online.
	await page.locator('#search').fill('Sales');
	await page.locator('#search-content').check();
	await expect(page.locator('#content-progress')).toContainText('2 saved files checked', {
		timeout: 30_000,
	});
	await page.locator('#search').fill('');

	const revised = await JSZip.loadAsync(original);
	const costs = await JSZip.loadAsync(await revised.file('Costs.xlsx')!.async('nodebuffer'));
	const part = 'xl/worksheets/sheet1.xml';
	const xml = await costs.file(part)!.async('string');
	costs.file(part, xml.replace('<v>100</v>', '<v>115</v>'));
	revised.file('Costs.xlsx', await costs.generateAsync({ type: 'nodebuffer' }));
	const notes = await revised.file('Notes.docx')!.async('nodebuffer');
	revised.remove('Notes.docx');
	revised.file('Minutes.docx', notes);
	await projects.click();
	await chooseZip(page, await revised.generateAsync({ type: 'nodebuffer' }), 'Revision.zip');
	const picker = dialog.getByRole('combobox', { name: 'Compare with saved project' });
	await expect(picker).toHaveValue('');
	await picker.selectOption({ label: 'Repair workshop' });
	await expect(dialog).toContainText('1 identical · 1 different');
	await expect(dialog).toContainText('Identical to Notes.docx');
	await expect(dialog).toContainText('2 of 2 selected');
	const compare = dialog.getByRole('button', { name: 'Compare text in Costs.xlsx' });
	const change = dialog.locator('.project-text-changes section').filter({ hasText: 'Sales!B2' });
	await whileOffline(context, async () => {
		await compare.press('Enter');
		await expect(change).toContainText('100', { timeout: 30_000 });
		await expect(change).toContainText('115');
	});
	await expect(change.locator('del')).toHaveText('100');
	await expect(change.locator('ins')).toHaveText('115');
	await expect(dialog.getByRole('button', { name: 'Back to files' })).toBeFocused();
	await page.setViewportSize({ width: 320, height: 700 });
	await settle(page);
	expect(await dialog.evaluate((e) => e.scrollWidth <= e.clientWidth)).toBe(true);
	expect(await axeViolations(page)).toEqual([]);
	await page.keyboard.press('Escape');
	await expect(compare).toBeFocused();
	await dialog.getByRole('button', { name: 'Deselect identical' }).click();
	await expect(dialog.getByRole('checkbox', { name: /Minutes/u })).not.toBeChecked();
	await expect(dialog.getByRole('checkbox', { name: /Costs/u })).toBeChecked();
	await expect(dialog).toContainText('1 of 2 selected');
	expect(await dialog.evaluate((e) => e.scrollWidth <= e.clientWidth)).toBe(true);
	await expect(submit).toBeInViewport();
	await dialog.getByRole('button', { name: 'Select identical' }).click();
	await expect(dialog).toContainText('2 of 2 selected');
	await dialog.getByRole('button', { name: 'Deselect identical' }).click();
	await expect(dialog).toContainText('1 of 2 selected');
	expect(await axeViolations(page)).toEqual([]);
	await submit.click();
	await expect(page.locator('#home-title')).toHaveText('Revision');
	await expect(page.locator('#files strong')).toHaveText(['Costs (2).xlsx']);
	await page.goto(first);
	await expect(page.locator('#files strong')).toHaveCount(2);
	await expect(page.locator('#files')).toContainText('Notes.docx');
	await expect(page.locator('#files')).not.toContainText('(2)');
});

test.describe('comparing chart data', () => {
	test.use({ layout: 'simple', viewport: { width: 1440, height: 900 } });

	test('a chart-only edit in the downloaded ZIP differs from the saved slide on this device', async ({
		page,
	}) => {
		await openHome(page);
		await page.locator('#featured-templates [data-template-id="project-update"]').click();
		await page.waitForURL(/#\/file\//u);
		await page.getByRole('button', { name: 'Go to slide 3' }).click();
		const slide = page.locator('[data-pptx-viewport]');
		await slide.locator('[aria-roledescription="chart"]').filter({ visible: true }).first().click();
		const price = page
			.locator('pptx-ui-chart-data-sheet')
			.filter({ visible: true })
			.locator('[data-row="1"][data-col="1"]')
			.first();
		await expect(price).toHaveValue('135');
		await price.fill('140');
		await price.press('Enter');
		await expect(price).toHaveValue('140');
		const tab = page.locator('#tabs [role=tab]').filter({ hasText: 'Project update.pptx' });
		await expect(tab).toContainText('•');
		await page.locator('#tabs [data-home]').click();
		await page.locator('#select-files').check();
		await page.locator('#project-selected').click();
		const name = page.getByRole('textbox', { name: 'Project name' });
		await name.fill('Workshop slides');
		await name.press('Enter');
		await expect(page.locator('#home-title')).toHaveText('Workshop slides');
		await page.locator('#select-files').check();
		const [download] = await Promise.all([
			page.waitForEvent('download'),
			page.getByRole('button', { name: 'Download ZIP' }).click(),
		]);
		await page.locator('#project-switch').click();
		const dialog = await chooseZip(
			page,
			await readFile(await download.path()),
			'Revised slides.zip',
		);
		await dialog.getByRole('combobox').selectOption({ label: 'Workshop slides' });
		await expect(dialog).toContainText('Different · Unsaved edits here');
		const compare = dialog.getByRole('button', {
			name: 'Compare text and data in Project update.pptx',
		});
		await page.setViewportSize({ width: 320, height: 720 });
		await compare.press('Enter');
		const changes = dialog.locator('.project-text-changes section');
		await expect(changes).toHaveCount(1, { timeout: 30_000 });
		await expect(changes).toContainText('Slide 3 · Chart 1');
		await expect(changes).toContainText('Spare parts');
		await expect(changes.locator('del')).toHaveText('135');
		await expect(changes.locator('ins')).toHaveText('140');
		await settle(page);
		expect(await dialog.evaluate((node) => node.scrollWidth <= node.clientWidth)).toBe(true);
		expect(await axeViolations(page)).toEqual([]);
		await page.keyboard.press('Escape');
		await expect(compare).toBeFocused();
		await page.keyboard.press('Escape');
		await page.keyboard.press('Escape');
		await expect(tab).toContainText('•');
		await expect(page.locator('#files strong')).toHaveText(['Project update.pptx']);
	});
});

test('abandoning a comparison cancels late results and leaves selections in place', async ({
	page,
}) => {
	await openHome(page);
	const input = await archive();
	const projects = page.locator('#rail [data-library=project]');
	await projects.click();
	const dialog = await chooseZip(page, input);
	await dialog.getByRole('button', { name: 'Import project', exact: true }).click();
	await expect(page.locator('#files strong')).toHaveCount(2);
	await projects.click();
	await chooseZip(page, input, 'Revision.zip');
	const picker = dialog.getByRole('combobox', { name: 'Compare with saved project' });
	const costs = dialog.getByRole('checkbox', { name: /Costs/u });
	await costs.uncheck();
	await picker.selectOption({ label: 'Repair workshop' });
	await picker.selectOption({ label: 'No comparison' });
	await expect(dialog.locator('.file-comparison')).toHaveCount(0);
	await expect(costs).not.toBeChecked();
	await picker.selectOption({ label: 'Repair workshop' });
	await expect(dialog).toContainText('2 identical');
	await expect(costs).not.toBeChecked();
	await dialog.getByRole('button', { name: 'Deselect identical' }).click();
	await expect(dialog.getByRole('button', { name: 'Import project', exact: true })).toBeDisabled();
	await dialog.getByRole('button', { name: 'Cancel' }).click();
	await expect(page.getByRole('dialog', { name: 'Projects' })).toBeVisible();
	await page.keyboard.press('Escape');
	await expect(page.locator('#files strong')).toHaveCount(2);
});

test('skipping identical files respects unsaved edits and a project changed in another window', async ({
	page,
	context,
}) => {
	await openHome(page);
	const input = await archive();
	const projects = page.locator('#rail [data-library=project]');
	await projects.click();
	const dialog = await chooseZip(page, input);
	await dialog.getByRole('button', { name: 'Import project', exact: true }).click();
	await expect(page.locator('#files strong')).toHaveCount(2);
	const link = page.url();
	await page.locator('#files [data-open]').filter({ hasText: 'Notes.docx' }).first().click();
	const word = page.locator('docx-editor .ProseMirror').first();
	await word.click();
	await page.keyboard.type('Review draft');
	const tab = page.locator('#tabs .file-tab').filter({ hasText: 'Notes.docx' });
	await expect(tab).toContainText('•');
	await page.locator('#tabs [data-home]').click();
	await projects.click();
	await chooseZip(page, input, 'Revision.zip');
	const picker = dialog.getByRole('combobox', { name: 'Compare with saved project' });
	await picker.selectOption({ label: 'Repair workshop' });
	const notes = dialog.getByRole('checkbox', { name: /Notes.*Unsaved edits here/u });
	await expect(notes).toBeChecked();
	const skip = dialog.getByRole('button', { name: 'Deselect identical' });
	await skip.click();
	await expect(notes).toBeChecked();
	await expect(dialog.getByRole('checkbox', { name: /Costs/u })).not.toBeChecked();
	await dialog.getByRole('button', { name: 'Select all' }).click();
	const other = await context.newPage();
	await other.goto(link);
	await other.locator('#project-manage').click();
	const field = other.getByRole('textbox', { name: 'Project name' });
	await field.fill('Approved');
	await field.press('Enter');
	await expect(other.locator('#home-title')).toHaveText('Approved');
	await other.close();
	await skip.click();
	await expect(dialog).toContainText('The project changed');
	await expect(dialog).toContainText('2 of 2 selected');
	await expect(picker).toHaveValue('');
	await page.keyboard.press('Escape');
	await page.keyboard.press('Escape');
	await expect(tab).toContainText('•');
	await tab.getByRole('tab').click();
	await expect(word).toContainText('Review draft');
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
