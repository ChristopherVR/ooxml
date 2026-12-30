import { readFile } from 'node:fs/promises';
import type { Page } from '@playwright/test';
import JSZip from 'jszip';
import { expect, openHome, test } from './support/suite';

async function starter(page: Page, id: string) {
	await page.getByRole('button', { name: 'Create', exact: true }).click();
	await page.locator(`#dialog [data-template-id="${id}"]`).click();
	await page.waitForURL(/#\/file\//u);
}

test('an older Home tab sees new project members and chooses a fresh starter name', async ({
	page,
	context,
}) => {
	await openHome(page);
	const other = await context.newPage();
	await openHome(other);
	await starter(other, 'project-brief');
	await other.locator('#tabs [data-home]').click();
	await other.locator('#select-files').check();
	await other.locator('#project-selected').click();
	const name = other.getByRole('textbox', { name: 'Project name' });
	await name.fill('April');
	await name.press('Enter');
	await expect(other.locator('#home-title')).toHaveText('April');
	await page.locator('#rail [data-library=project]').click();
	await page.getByRole('button', { name: /April.*1 file/u }).click();
	await expect(page.locator('#files strong')).toHaveText('Project brief.docx');
	await page.locator('#project-manage').click();
	const input = page.getByRole('textbox', { name: 'Project name' });
	await input.fill('May');
	await input.press('Enter');
	await expect(page.locator('#files strong')).toHaveText('Project brief.docx');
	await page.locator('#rail [data-home]').click();
	await starter(page, 'project-brief');
	await expect(page.locator('#tabs .file-tab')).toHaveText(/Project brief 2\.docx/u);
	await other.locator('#project-switch').click();
	await other.getByRole('button', { name: /May.*1 file/u }).click();
	await expect(other.locator('#files strong')).toHaveText(['Project brief.docx']);
});

test('editing one profile keeps a workspace created and selected in another window', async ({
	page,
	context,
}) => {
	await openHome(page);
	const other = await context.newPage();
	await openHome(other);
	await other.locator('#profile-toggle').click();
	await other.getByRole('button', { name: 'Switch workspace', exact: true }).click();
	await other.getByRole('button', { name: 'Add a local workspace' }).click();
	await other.getByRole('textbox', { name: 'Profile name' }).fill('Studio');
	await Promise.all([
		other.waitForEvent('load'),
		other.getByRole('button', { name: 'Create profile' }).click(),
	]);
	await expect(other.locator('#profile-toggle')).toHaveAccessibleName('Account manager for Studio');
	await starter(other, 'meeting-notes');
	await other.locator('#tabs [data-home]').click();
	await other.getByRole('button', { name: 'Grid view' }).click();
	await other.getByLabel('Sort files').selectOption('reverse');
	await page.locator('#profile-toggle').click();
	await page.getByRole('button', { name: 'View my profile' }).click();
	await page.getByRole('textbox', { name: 'Display name', exact: true }).fill('Personal');
	await page.getByRole('button', { name: 'Save profile', exact: true }).click();
	await expect(page.locator('#profile-toggle')).toHaveAccessibleName(
		'Account manager for Personal',
	);
	await expect(page.locator('#files tr')).toHaveCount(0);
	await page.reload();
	await expect(page.locator('#profile-toggle')).toHaveAccessibleName('Account manager for Studio');
	await expect(page.locator('#files strong')).toHaveText('Meeting notes.docx');
	await expect(page.locator('#file-table')).toHaveAttribute('data-layout', 'grid');
	await expect(page.getByLabel('Sort files')).toHaveValue('reverse');
	await page.locator('#search').fill('Private meeting details');
	await page.locator('#search-content').check();
	await page.locator('#profile-toggle').click();
	await page.getByRole('button', { name: 'Switch workspace', exact: true }).click();
	await expect(page.locator('[data-switch-profile]')).toHaveCount(2);
	await expect(page.locator('[data-switch-profile=default]')).toContainText('Personal');
	await page.locator('[data-switch-profile=default]').click();
	await expect(page.locator('#profile-toggle')).toHaveAccessibleName(
		'Account manager for Personal',
	);
	await expect(page.locator('#search')).toHaveValue('');
	await expect(page.locator('#search-content')).not.toBeChecked();
	await starter(page, 'project-brief');
	await page.locator('#tabs [data-home]').click();
	await expect(page.locator('#file-table')).toHaveAttribute('data-layout', 'list');
	await expect(page.getByLabel('Sort files')).toHaveValue('recent');
});

test('a failed attachment display cannot leave an invisible file in the next request', async ({
	page,
}) => {
	await openHome(page);
	await starter(page, 'project-brief');
	await page.locator('#tabs [data-home]').click();
	await page.locator('#files [data-select]').check();
	await page.evaluate(() => {
		const getAll = IDBObjectStore.prototype.getAll;
		IDBObjectStore.prototype.getAll = function (...args) {
			if (this.name === 'info' && this.transaction.db.name === 'ooxml-suite-documents') {
				IDBObjectStore.prototype.getAll = getAll;
				throw new DOMException('Private storage details', 'AbortError');
			}
			return getAll.apply(this, args);
		};
	});
	await page.locator('#ask-selected').click();
	await expect(page.locator('#workspace-errors')).toContainText('All attachments were removed');
	await expect(page.locator('body')).not.toContainText('Private storage details');
	await expect(page.locator('#chat-scope')).toBeHidden();
	const input = page.locator('#chat-input');
	await input.fill('What can you do?');
	await input.press('Enter');
	const thread = page.locator('#chat-messages');
	await expect(thread.locator('.from-assistant .md')).toContainText('With a model connected', {
		timeout: 30000,
	});
	await expect(thread).not.toContainText('Project brief.docx');
	await expect(thread.locator('.chat-references')).toHaveCount(0);
});

test('renaming a deck keeps an open embedded workbook linked and unsaved', async ({ page }) => {
	await openHome(page);
	await starter(page, 'project-update');
	await page.locator('#actions-more').click();
	await page.getByRole('menuitem', { name: 'Embedded files', exact: true }).click();
	await page.locator('#dialog .embedded-file').filter({ hasText: '.xlsx' }).click();
	const excel = page.locator('xlsx-editor');
	await expect
		.poll(() => excel.evaluate((e) => Boolean((e as HTMLElement & { workbook: unknown }).workbook)))
		.toBe(true);
	await excel.evaluate((e) => {
		const sheet = e as HTMLElement & { select(address: string): void; focusGrid(): void };
		sheet.select('B1');
		sheet.focusGrid();
	});
	await page.keyboard.press('F2');
	await page.keyboard.press('Control+a');
	await page.keyboard.type('5800');
	await page.keyboard.press('Enter');
	const tab = page.locator('#tabs .file-tab [role=tab]').filter({ hasText: '.xlsx' });
	await expect(tab).toContainText('•');
	await page.locator('#tabs [data-home]').click();
	await page.getByRole('button', { name: 'File actions: Project update.pptx' }).click();
	await page.getByRole('menuitem', { name: 'Rename' }).click();
	const name = page.getByRole('textbox', { name: 'File name' });
	await name.fill('Revised project.pptx');
	await name.press('Enter');
	await expect(page.locator('#files strong')).toHaveText('Revised project.pptx');
	await expect(tab).toContainText('•');
	await tab.click();
	await page.locator('#back-parent').click();
	await expect(page.getByRole('tab', { name: 'Revised project.pptx' })).toHaveAttribute(
		'aria-selected',
		'true',
	);
	await expect(tab).not.toContainText('•');
	await expect(page.locator('#workspace-error-panel')).toBeHidden();
	await page.locator('#tabs [data-home]').click();
	const [download] = await Promise.all([
		page.waitForEvent('download'),
		page.getByRole('button', { name: 'Download Revised project.pptx' }).click(),
	]);
	const deck = await JSZip.loadAsync(await readFile(await download.path()));
	const book = await JSZip.loadAsync(
		await deck.file(/^ppt\/embeddings\/.*\.xlsx$/u)[0]!.async('nodebuffer'),
	);
	const sheet = await book.file('xl/worksheets/sheet1.xml')!.async('string');
	expect(sheet).toContain('5800');
});
