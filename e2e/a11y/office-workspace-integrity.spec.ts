import { readFile } from 'node:fs/promises';
import type { Page } from '@playwright/test';
import JSZip from 'jszip';
import { expect, openHome, test } from './support/suite';

async function starter(page: Page, id: string) {
	await page.getByRole('button', { name: 'Create', exact: true }).click();
	await page.locator(`#dialog [data-template-id="${id}"]`).click();
	await page.waitForURL(/#\/file\//u);
}

test('the document fills its host before and after the opening status disappears', async ({
	page,
}) => {
	await openHome(page);
	// A locator can miss the first layout when the editor opens from a warm cache.
	const offsets = await page.locator('#editors').evaluateHandle((editors) => {
		const measured: { opening?: number; ready?: number } = {};
		const observer = new MutationObserver(() => {
			const editor = editors.querySelector('.document-host > docx-editor');
			const host = editor?.parentElement;
			if (!editor || !host || !host.getBoundingClientRect().height) return;
			const top = editor.getBoundingClientRect().top - host.getBoundingClientRect().top;
			if (host.querySelector(':scope > .document-loading[role=status]')) measured.opening ??= top;
			else {
				measured.ready = top;
				observer.disconnect();
			}
		});
		observer.observe(editors, { childList: true, subtree: true });
		return measured;
	});
	await page.locator('#quick-create [data-create=docx]').click();
	await page.waitForURL(/#\/file\//u);
	expect(await offsets.jsonValue()).toEqual({ opening: 0, ready: 0 });
});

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

async function embeddedSheet(bytes: Uint8Array) {
	const deck = await JSZip.loadAsync(bytes);
	const book = await JSZip.loadAsync(
		await deck.file(/^ppt\/embeddings\/.*\.xlsx$/u)[0]!.async('nodebuffer'),
	);
	return book.file('xl/worksheets/sheet1.xml')!.async('string');
}

async function downloadFromHome(page: Page, action: string) {
	const [download] = await Promise.all([
		page.waitForEvent('download', { timeout: 20000 }),
		page.getByRole('button', { name: action, exact: true }).click(),
	]);
	return readFile(await download.path());
}

test('renaming a deck keeps an open embedded workbook linked and unsaved', async ({
	page,
	context,
}) => {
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
	await page.locator('#select-files').check();
	const archive = await JSZip.loadAsync(await downloadFromHome(page, 'Download ZIP'));
	expect(Object.keys(archive.files)).toEqual(['Revised project.pptx']);
	const copy = await archive.file('Revised project.pptx')!.async('uint8array');
	expect(await embeddedSheet(copy)).toContain('5800');
	await expect(tab).toContainText('•');
	await page.getByRole('button', { name: 'File actions: Revised project.pptx' }).click();
	await page.getByRole('menuitem', { name: 'Make a copy' }).click();
	await page.getByRole('button', { name: 'Create copy' }).click();
	await expect(page.getByRole('tab', { name: 'Revised project copy.pptx' })).toHaveAttribute(
		'aria-selected',
		'true',
	);
	await expect(tab).toContainText('•');
	const other = await context.newPage();
	await openHome(other);
	expect(
		await embeddedSheet(await downloadFromHome(other, 'Download Revised project copy.pptx')),
	).toContain('5800');
	expect(
		await embeddedSheet(await downloadFromHome(other, 'Download Revised project.pptx')),
	).not.toContain('5800');
	await other.close();
	await tab.click();
	await page.locator('#back-parent').click();
	await expect(page.getByRole('tab', { name: 'Revised project.pptx' })).toHaveAttribute(
		'aria-selected',
		'true',
	);
	await expect(tab).not.toContainText('•');
	await expect(page.locator('#workspace-error-panel')).toBeHidden();
	await page.locator('#tabs [data-home]').click();
	expect(
		await embeddedSheet(await downloadFromHome(page, 'Download Revised project.pptx')),
	).toContain('5800');
});

test('Home and ZIP use the library revision while a stale draft remains downloadable from its editor', async ({
	page,
	context,
}) => {
	await openHome(page);
	await page.locator('#quick-create [data-create="docx"]').click();
	await page.waitForURL(/#\/file\//u);
	const other = await context.newPage();
	await openHome(other);
	await other.locator('#files [data-open]').click();
	await other.waitForURL(/#\/file\//u);
	const editor = other.locator('docx-editor .ProseMirror').first();
	await editor.click();
	await other.keyboard.type('New content from the second window');
	const otherTab = other.locator('#tabs .file-tab [role="tab"]');
	await expect(otherTab).toContainText('•');
	await other.keyboard.press('Control+s');
	await expect(otherTab).not.toContainText('•');
	await other.locator('#tabs [data-home]').click();
	await other.getByRole('button', { name: 'File actions: Document 1.docx' }).click();
	await other.getByRole('menuitem', { name: 'Rename' }).click();
	const name = other.getByRole('textbox', { name: 'File name' });
	await name.fill('Approved notes.docx');
	await name.press('Enter');
	await expect(other.locator('#files strong')).toHaveText('Approved notes.docx');
	await other.close();

	await page.locator('#tabs [data-home]').click();
	await expect(page.locator('#files strong')).toHaveText('Approved notes.docx');
	await page.locator('#select-files').check();
	const archive = await JSZip.loadAsync(await downloadFromHome(page, 'Download ZIP'));
	expect(Object.keys(archive.files)).toEqual(['Approved notes.docx']);
	const stored = await JSZip.loadAsync(
		await archive.file('Approved notes.docx')!.async('uint8array'),
	);
	expect(await stored.file('word/document.xml')!.async('string')).toContain(
		'New content from the second window',
	);
	const oldTab = page.getByRole('tab', { name: /Document 1\.docx/u });
	await oldTab.click();
	await page.locator('docx-editor .ProseMirror').first().click();
	await page.keyboard.type('Unsaved earlier draft');
	await expect(oldTab).toContainText('•');
	await page.locator('#tabs [data-home]').click();
	await page.locator('#select-files').check();
	const downloads: string[] = [];
	page.on('download', (file) => downloads.push(file.suggestedFilename()));
	await page.getByRole('button', { name: 'Download ZIP' }).click();
	await expect(page.locator('#workspace-error-panel')).toContainText('another window');
	expect(downloads).toEqual([]);
	await oldTab.click();
	await page.locator('#actions-more').click();
	const [rescued] = await Promise.all([
		page.waitForEvent('download'),
		page.getByRole('menuitem', { name: 'Download', exact: true }).click(),
	]);
	const local = await JSZip.loadAsync(await readFile(await rescued.path()));
	expect(await local.file('word/document.xml')!.async('string')).toContain('Unsaved earlier draft');
	await expect(oldTab).toContainText('•');
});

test('returning from a question finds the edits that were saved for its attachment', async ({
	page,
}) => {
	await openHome(page);
	await page.locator('#quick-create [data-create="docx"]').click();
	await page.waitForURL(/#\/file\//u);
	await page.locator('docx-editor .ProseMirror').first().click();
	await page.keyboard.type('Volunteer briefing at Riverside');
	const tab = page.locator('#tabs .file-tab [role="tab"]');
	await expect(tab).toContainText('•');
	await page.locator('#tabs [data-home]').click();
	await page.locator('#select-files').check();
	await page.locator('#ask-selected').click();
	await page.locator('#chat-input').fill('Which files did I attach?');
	await page.locator('#chat-send').click();
	await expect(page.locator('#chat-messages .chat-references')).toBeVisible({ timeout: 30000 });
	await expect(tab).not.toContainText('•');
	await page.locator('#tabs [data-home]').click();
	await page.locator('#search').fill('Riverside');
	await page.locator('#search-content').check();
	await expect(page.locator('#files mark')).toHaveText('Riverside', { timeout: 20000 });
	await expect(page.locator('#content-progress')).toContainText('1 saved file checked');
});

test('closing the last active tab from Home keeps the library visible and shortcuts leave hidden drafts alone', async ({
	page,
}) => {
	await openHome(page);
	await starter(page, 'invoice');
	await page.locator('#tabs [data-home]').click();
	await page.locator('#quick-create [data-create="docx"]').click();
	await page.waitForURL(/#\/file\//u);
	await page.locator('docx-editor .ProseMirror').first().click();
	await page.keyboard.type('Keep this draft open');
	const tab = page.getByRole('tab', { name: /Document 1\.docx/u });
	await expect(tab).toContainText('•');
	await page.locator('#tabs [data-home]').click();
	await page.locator('#search').fill('Document');
	const commands = await page.evaluate(() => {
		let count = 0;
		const save = document.getElementById('save')!;
		save.addEventListener('click', () => count++);
		document
			.getElementById('search')!
			.dispatchEvent(
				new KeyboardEvent('keydown', { key: 's', ctrlKey: true, bubbles: true, cancelable: true }),
			);
		return count;
	});
	expect(commands).toBe(0);
	await expect(tab).toContainText('•');
	await page.getByRole('button', { name: 'Close Document 1.docx' }).press('Enter');
	await expect(tab).toHaveCount(0);
	await expect(page.locator('#home')).toBeVisible();
	await expect(page.locator('#search')).toHaveValue('Document');
	await expect(page.getByRole('tab', { name: 'Home' })).toHaveAttribute('aria-selected', 'true');
});
