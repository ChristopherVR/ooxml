import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import type { Page } from '@playwright/test';
import { expect, openHome, settle, test } from './support/suite';
import { axeViolations } from './support/axe';

async function create(page: Page, kind: 'docx' | 'xlsx') {
	await page.locator(`#quick-create [data-create="${kind}"]`).click();
	await expect(page.locator(`.document-host:not([hidden]) ${kind}-editor`)).toBeVisible({
		timeout: 60000,
	});
	await expect(page.locator('#status')).toHaveText('Ready', { timeout: 60000 });
}
async function home(page: Page) {
	await page.locator('#tabs [data-home]').click();
	await expect(page.locator('#home')).toBeVisible();
}

test('list and grid keep a visible selection and favourites respect the active filter', async ({
	page,
}) => {
	await openHome(page);
	for (const kind of ['xlsx', 'docx'] as const) {
		await create(page, kind);
		await home(page);
	}
	const list = page.locator('#files');
	const all = page.getByRole('checkbox', { name: 'Select all shown files' });
	const word = page.getByRole('checkbox', { name: 'Select Document 1.docx' });
	const sheet = page.getByRole('checkbox', { name: 'Select Workbook 1.xlsx' });
	await expect(list.locator('tr')).toHaveCount(2);
	await page.getByLabel('Sort files').selectOption('oldest');
	await expect(list.locator('strong').first()).toHaveText('Workbook 1.xlsx');
	await word.check();
	await expect(all).toBeChecked({ indeterminate: true });
	await page.getByRole('button', { name: 'Grid view' }).press('Enter');
	await expect(word).toBeChecked();
	await expect(sheet).not.toBeChecked();
	await all.check();
	await expect(page.locator('#selected-count')).toHaveText('2 selected');
	await page.getByRole('button', { name: 'Add to favourites', exact: true }).click();
	await expect(page.locator('#file-selection')).toBeHidden();
	await page.locator('[data-library="favourites"]').click();
	await expect(list.locator('tr')).toHaveCount(2);
	await page.locator('[data-file-filter="xlsx"]').click();
	await expect(list.locator('tr')).toHaveCount(1);
	await sheet.press('Space');
	await page.getByRole('button', { name: 'Remove stars' }).press('Enter');
	await expect(page.locator('#empty-title')).toBeFocused();
	await page.locator('[data-file-filter=""]').click();
	await page.getByRole('button', { name: 'List view' }).click();
	await expect(word).toBeVisible();
	await expect(sheet).toHaveCount(0);
	await expect(page.locator('#file-selection')).toBeHidden();
	await page.reload();
	await page.locator('[data-library="favourites"]').click();
	await expect(list.locator('strong')).toHaveText(['Document 1.docx']);
});

test('a local copy includes open edits without saving its source, and rename updates the open tab', async ({
	page,
}) => {
	await openHome(page);
	await create(page, 'docx');
	const editor = page.locator('.document-host:not([hidden]) docx-editor .ProseMirror').first();
	await editor.click();
	await page.keyboard.type('Unpublished project changes');
	await home(page);
	const actions = page.getByRole('button', { name: 'File actions: Document 1.docx' });
	await actions.click();
	await page.getByRole('menuitem', { name: 'Make a copy' }).press('Enter');
	const dialog = page.getByRole('dialog');
	const name = dialog.getByRole('textbox', { name: 'File name' });
	await expect(name).toHaveValue('Document 1 copy.docx');
	await name.fill('Review.xlsx');
	await name.press('Enter');
	await expect(dialog.getByRole('alert')).toContainText('Keep the .docx extension');
	await name.fill('Review.docx');
	await name.press('Enter');
	await expect(dialog).toBeHidden();
	await expect(page.getByRole('tab', { name: /Review\.docx/u })).toHaveAttribute(
		'aria-selected',
		'true',
	);
	await expect(editor).toContainText('Unpublished project changes');
	await expect(page.getByRole('tab', { name: /Document 1\.docx/u })).toContainText('•');
	await home(page);
	await page.getByRole('button', { name: 'File actions: Review.docx' }).press('Enter');
	await page.getByRole('menuitem', { name: 'Rename' }).press('Enter');
	await name.fill('Board review.docx');
	await name.press('Enter');
	await expect(page.getByRole('tab', { name: /Board review\.docx/u })).toBeVisible();
	await page.locator('#files [data-open]').filter({ hasText: 'Board review.docx' }).click();
	await expect(page.getByRole('region', { name: 'Board review.docx', exact: true })).toBeVisible();
	await expect(editor).toContainText('Unpublished project changes');
});

test('asking about selected files prepares a private draft and a reply can reopen its attachments', async ({
	page,
}) => {
	await openHome(page);
	for (const kind of ['docx', 'xlsx'] as const) {
		await create(page, kind);
		await home(page);
	}
	await page.locator('#home-ask-input').fill('Which files did I attach?');
	await page.getByRole('checkbox', { name: 'Select Workbook 1.xlsx' }).check();
	await page.getByRole('button', { name: 'Ask about files', exact: true }).click();
	const input = page.locator('#chat-input');
	const scope = page.locator('#chat-scope');
	await expect(input).toHaveValue('Which files did I attach?');
	await expect(input).toBeFocused();
	await expect(scope.locator('.chat-chip')).toHaveCount(1);
	await expect(scope).toContainText('Workbook 1.xlsx');
	await expect(page.locator('#chat-messages .chat-msg')).toHaveCount(0);
	await page.locator('#chat-send').click();
	const answer = page.locator('#chat-messages .from-assistant');
	const link = answer.getByRole('button', { name: 'Open attached file Workbook 1.xlsx' });
	await expect(link).toBeVisible({ timeout: 30000 });
	await expect(answer).not.toContainText('Document 1.docx');
	await link.click();
	await expect(page.getByRole('tab', { name: /Workbook 1\.xlsx/u })).toHaveAttribute(
		'aria-selected',
		'true',
	);
	await home(page);
	await page.getByRole('checkbox', { name: 'Select Document 1.docx' }).check();
	await page.locator('#ask-selected').click();
	await expect(scope).toContainText('Document 1.docx');
	await expect(scope).not.toContainText('Workbook 1.xlsx');
	await page.locator('[data-chat-new]').click();
	await expect(scope).toBeHidden();
	await expect(input).toHaveValue('');
});

test('Attach offers a device upload in a new workspace, without sending the prompt', async ({
	page,
}) => {
	await openHome(page);
	await page.locator('#home-ask-input').fill('Use these notes');
	await page.getByRole('button', { name: 'Attach files', exact: true }).click();
	const picker = page.waitForEvent('filechooser');
	await page
		.getByRole('dialog', { name: 'Attach files' })
		.getByRole('button', { name: /Upload from this device/u })
		.click();
	await (
		await picker
	).setFiles({
		name: 'Notes.txt',
		mimeType: 'text/plain',
		buffer: Buffer.from('Private test note'),
	});
	await expect(page.locator('#chat-scope')).toContainText('Notes.txt');
	await expect(page.locator('#chat-input')).toHaveValue('Use these notes');
	await expect(page.locator('#chat-messages .chat-msg')).toHaveCount(0);
});

test('a named project survives reload, scopes search and leaves its files in the library when deleted', async ({
	page,
}) => {
	await openHome(page);
	for (const kind of ['docx', 'xlsx'] as const) {
		await create(page, kind);
		await home(page);
	}
	const word = 'Document 1.docx';
	const book = 'Workbook 1.xlsx';
	const table = page.locator('#files');
	const wordBox = page.getByRole('checkbox', { name: 'Select ' + word });
	const bookBox = page.getByRole('checkbox', { name: 'Select ' + book });
	await wordBox.check();
	await page.getByRole('button', { name: 'Add to project' }).click();
	const dialog = page.locator('#dialog');
	const projectName = dialog.getByRole('textbox', { name: 'Project name' });
	await expect(projectName).toBeFocused();
	await expect(dialog.getByRole('checkbox', { name: word })).toBeChecked();
	await expect(dialog.getByRole('checkbox', { name: book })).not.toBeChecked();
	await projectName.fill('December <review>');
	await projectName.press('Enter');
	await expect(page.getByRole('heading', { name: 'December <review>' })).toBeFocused();
	await expect(table.locator('strong')).toHaveText([word]);
	await page.getByRole('searchbox', { name: 'Search files' }).fill('Workbook');
	await expect(page.getByRole('heading', { name: 'No matching files' })).toBeVisible();
	await page.getByLabel('Search inside saved files').check();
	await expect(page.locator('#content-progress')).toHaveText('1 saved file checked', {
		timeout: 30000,
	});
	await expect(page.locator('#disk-search')).toBeHidden();
	await page.getByRole('button', { name: 'Clear search' }).click();
	await page.locator('[data-library="files"]').click();
	await bookBox.check();
	await page.getByRole('button', { name: 'Add to project' }).click();
	await dialog.getByRole('button', { name: /December <review>/u }).click();
	await expect(table.locator('tr')).toHaveCount(2);
	await expect(page.getByRole('heading', { name: 'December <review>' })).toBeVisible();
	await page.reload();
	await page.locator('#rail').getByRole('button', { name: 'Projects', exact: true }).press('Enter');
	await dialog.getByRole('button', { name: /December <review>/u }).click();
	const manage = page.getByRole('button', { name: 'Manage project', exact: true });
	await manage.click();
	await dialog.getByRole('searchbox', { name: 'Filter project files' }).fill('Workbook');
	await expect(dialog.getByRole('checkbox', { name: word })).toBeHidden();
	await dialog.getByRole('checkbox', { name: book }).uncheck();
	await projectName.fill('Committee');
	await dialog.getByRole('button', { name: 'Save changes' }).click();
	await expect(table.locator('strong')).toHaveText([word]);
	await expect(page.getByRole('heading', { name: 'Committee' })).toBeVisible();
	await table.getByRole('button', { name: new RegExp('^Document 1', 'u') }).click();
	await expect(page.getByRole('tab', { name: word })).toHaveAttribute('aria-selected', 'true');
	await home(page);
	await expect(page.getByRole('heading', { name: 'Committee' })).toBeVisible();
	await expect(table.locator('strong')).toHaveText([word]);
	await manage.click();
	await dialog.getByRole('button', { name: 'Delete project' }).click();
	await expect(dialog.getByRole('button', { name: 'Cancel' })).toBeFocused();
	await dialog.getByRole('button', { name: 'Delete project' }).press('Enter');
	await expect(page.getByRole('heading', { name: 'My files' })).toBeVisible();
	await expect(table.locator('tr')).toHaveCount(2);
	await expect(wordBox).toBeVisible();
	await expect(bookBox).toBeVisible();
});

test('renaming a document preserves unsaved edits even when the first prompt is cancelled', async ({
	page,
}) => {
	await openHome(page);
	await create(page, 'docx');
	const editor = page.locator('docx-editor .ProseMirror').first();
	await editor.click();
	await page.keyboard.type('First draft');
	await home(page);
	const actions = page.getByRole('button', { name: 'File actions: Document 1.docx' });
	const original = page.getByRole('tab', { name: /Document 1\.docx/u });
	const rename = page.getByRole('menuitem', { name: 'Rename' });
	await actions.click();
	await rename.click();
	const field = page.getByRole('textbox', { name: 'File name' });
	await expect(field).toBeVisible();
	await field.press('Escape');
	await expect(original).toContainText('•');
	await actions.click();
	await rename.click();
	await field.fill('Draft.docx');
	await field.press('Enter');
	const renamed = page.getByRole('tab', { name: /Draft\.docx/u });
	await expect(renamed).toContainText('•');
	await renamed.click();
	await expect(editor).toContainText('First draft');
	await page.keyboard.press('Control+s');
	await expect(renamed).not.toContainText('•');
	await page.reload();
	await expect(editor).toContainText('First draft');
	await expect(renamed).toBeVisible();
});

test('file layout and order survive separate changes in two windows without saving the search or selection', async ({
	page,
	context,
}) => {
	await openHome(page);
	await create(page, 'docx');
	await home(page);
	const other = await context.newPage();
	await openHome(other);
	await page.getByRole('button', { name: 'Grid view' }).click();
	await other.getByLabel('Sort files').selectOption('size');
	await page.locator('#search').fill('Document');
	await page.getByRole('checkbox', { name: 'Select Document 1.docx' }).check();
	await page.reload();
	await expect(page.locator('#files strong')).toHaveText('Document 1.docx');
	await expect(page.getByRole('button', { name: 'Grid view' })).toHaveAttribute(
		'aria-pressed',
		'true',
	);
	await expect(page.locator('#file-table')).toHaveAttribute('data-layout', 'grid');
	await expect(page.getByLabel('Sort files')).toHaveValue('size');
	await expect(page.locator('#search')).toHaveValue('');
	await expect(page.getByRole('checkbox', { name: 'Select Document 1.docx' })).not.toBeChecked();

	await page.evaluate(() => {
		Storage.prototype.setItem = () => {
			throw new DOMException('Storage full', 'QuotaExceededError');
		};
	});
	await page.getByRole('button', { name: 'List view' }).click();
	await page.getByLabel('Sort files').selectOption('name');
	await expect(page.locator('#file-table')).toHaveAttribute('data-layout', 'list');
	await expect(page.getByLabel('Sort files')).toHaveValue('name');
	await page.reload();
	await expect(page.getByRole('button', { name: 'Grid view' })).toHaveAttribute(
		'aria-pressed',
		'true',
	);
	await expect(page.getByLabel('Sort files')).toHaveValue('size');
});

test('new and keyboard-selected tabs stay in view on a crowded phone strip', async ({ page }) => {
	await page.setViewportSize({ width: 390, height: 840 });
	await openHome(page);
	for (let i = 1; i <= 4; i++) {
		await page.locator('#quick-create [data-create="docx"]').click();
		await expect(page.locator('.document-host:not([hidden]) docx-editor')).toBeVisible({
			timeout: 60000,
		});
		if (i < 4) await page.locator('.suite-header .brand').click();
	}
	const last = page.locator('#tabs .file-tab').last();
	await expect(last.getByRole('tab')).toHaveAttribute('aria-selected', 'true');
	await expect(last).toHaveAttribute('title', /^Document 4\.docx/u);
	await expect(last.getByRole('button', { name: /Close/u })).toBeInViewport({ ratio: 0.95 });
	await last.getByRole('tab').press('Home');
	await expect(page.locator('#tabs [data-home]')).toHaveAttribute('aria-selected', 'true');
	await expect(page.locator('#tabs [data-home]')).toBeInViewport({ ratio: 0.95 });
	const switcher = page.getByRole('button', { name: 'Switch tabs' });
	await switcher.press('Enter');
	const dialog = page.getByRole('dialog', { name: 'Switch tabs' });
	const search = dialog.getByRole('searchbox', { name: 'Search open tabs' });
	await expect(search).toBeFocused();
	await expect(dialog.locator('[aria-current]')).toHaveText('Home');
	await settle(page);
	expect(await axeViolations(page)).toEqual([]);
	await search.press('ArrowDown');
	await expect(dialog.getByRole('button', { name: 'Home' })).toBeFocused();
	await page.keyboard.press('Escape');
	await expect(switcher).toBeFocused();
	await switcher.press('Enter');
	await search.fill('nonexistent');
	await expect(dialog.getByRole('status')).toHaveText('No matching tabs');
	await search.press('Enter');
	await expect(dialog).toBeVisible();
	await search.fill('ment 3');
	await search.press('Enter');
	const third = page.getByRole('tab', { name: 'Document 3.docx' });
	await expect(third).toHaveAttribute('aria-selected', 'true');
	await expect(third).toBeFocused();
	await expect(third).toBeInViewport({ ratio: 0.95 });
	await expect(page.locator('#tabs .file-tab')).toHaveCount(4);
	await page.setViewportSize({ width: 1550, height: 840 });
	await expect(switcher).toBeHidden();
});

test('a project download contains only selected files and includes edits without saving the source', async ({
	page,
}) => {
	await openHome(page);
	await create(page, 'xlsx');
	await home(page);
	await create(page, 'docx');
	const editor = page.locator('.document-host:not([hidden]) docx-editor .ProseMirror').first();
	await editor.click();
	await page.keyboard.type('Workshop notes for the team');
	await home(page);
	await page.locator('#select-files').check();
	await page.locator('#project-selected').click();
	const field = page.getByRole('textbox', { name: 'Project name' });
	await field.fill('Repair workshop');
	await field.press('Enter');
	await expect(page.getByRole('heading', { name: 'Repair workshop' })).toBeVisible();
	await page.locator('#select-files').check();
	const archive = page.getByRole('button', { name: 'Download ZIP' });
	const [download] = await Promise.all([page.waitForEvent('download'), archive.press('Enter')]);
	await expect(archive).toBeEnabled();
	expect(download.suggestedFilename()).toBe('Repair workshop.zip');
	const zip = await JSZip.loadAsync(await readFile(await download.path()), { checkCRC32: true });
	expect(Object.keys(zip.files).sort()).toEqual(['Document 1.docx', 'Workbook 1.xlsx']);
	const doc = await JSZip.loadAsync(await zip.file('Document 1.docx')!.async('nodebuffer'));
	expect(await doc.file('word/document.xml')!.async('text')).toContain(
		'Workshop notes for the team',
	);
	const book = await JSZip.loadAsync(await zip.file('Workbook 1.xlsx')!.async('nodebuffer'));
	expect(book.file('xl/workbook.xml')).toBeTruthy();
	await expect(page.getByRole('tab', { name: /Document 1\.docx/u })).toContainText('•');
	await page.getByRole('checkbox', { name: 'Select Workbook 1.xlsx' }).uncheck();
	const [subset] = await Promise.all([page.waitForEvent('download'), archive.click()]);
	const one = await JSZip.loadAsync(await readFile(await subset.path()));
	expect(Object.keys(one.files)).toEqual(['Document 1.docx']);
	await expect(page.locator('#files tr')).toHaveCount(2);
});

test('a new private draft can send while the preceding reply is being stopped', async ({
	page,
}) => {
	await openHome(page);
	await create(page, 'docx');
	await home(page);
	await page.locator('#files [data-select]').check();
	await page.locator('#ask-selected').click();
	const input = page.locator('#chat-input');
	await input.fill('Draft a project brief for a new community centre');
	await input.press('Enter');
	await expect(page.locator('#chat-stop')).toBeVisible();
	// Reproduce the two actions in the same turn while the previous request still holds its controller.
	await page.locator('[data-chat-new]').evaluate((button) => {
		(button as HTMLButtonElement).click();
		(document.getElementById('chat-input') as HTMLTextAreaElement).value =
			'Show me what you can do';
		(document.getElementById('chat-form') as HTMLFormElement).requestSubmit();
	});
	const thread = page.locator('#chat-messages');
	await expect(thread.locator('.from-assistant .md')).toContainText('With a model connected', {
		timeout: 30000,
	});
	await expect(thread).not.toContainText('community centre');
	await expect(thread).not.toContainText('Document 1.docx');
	await expect(page.locator('#chat-scope')).toBeHidden();
	await expect(page.locator('#chat-send')).toBeVisible();
	await expect(thread).not.toHaveAttribute('aria-busy', 'true');
});
