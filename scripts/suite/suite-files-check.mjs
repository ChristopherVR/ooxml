import { createRequire } from 'node:module';
import { join } from 'node:path';
import assert from 'node:assert/strict';
import { mkdtemp, writeFile, unlink, rmdir } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { ribbonLayoutInit } from './suite-check-init.mjs';
const require = createRequire(new URL('../../e2e/docx/package.json', import.meta.url));
const { chromium, expect } = require('@playwright/test');
const { createDocx } = await import('../../src/core/dist/automation/index.mjs');
const browser = await chromium.launch({ channel: 'chromium' });
const context = await browser.newContext({ viewport: { width: 1440, height: 960 } });
// Skip the start chooser; these checks drive the whole suite.
await context.addInitScript(ribbonLayoutInit);
const page = await context.newPage();
page.setDefaultTimeout(15000);
const errors = [];
page.on('pageerror', (e) => errors.push(e.message));
let fixturePath;
try {
	await page.goto(process.env.SUITE_URL || 'http://127.0.0.1:8133');
	await page.locator('#profile-toggle').click();
	await expect(page.locator('#account-menu')).toBeVisible();
	await expect(page.locator('#account-menu [data-switch-profile]')).toHaveCount(0);
	await page.locator('.workspace-switch').click();
	await expect(page.locator('#workspace-menu')).toBeVisible();
	await expect(page.locator('#account-menu')).toBeHidden();
	await expect(page.locator('#workspace-menu [data-switch-profile]')).toHaveCount(1);
	await page.locator('#storage-toggle').click();
	await expect(page.locator('#storage-menu')).toBeVisible();
	await expect(page.locator('#workspace-menu')).toBeHidden();
	await page.keyboard.press('Escape');
	const bytes = Array.from(await createDocx(['Disk source, keep this original.']));
	await page.evaluate(async (bytes) => {
		const root = await navigator.storage.getDirectory();
		const folder = await root.getDirectoryHandle('Fixture folder', { create: true });
		for (const name of ['brief.docx', 'budget.docx']) {
			const handle = await folder.getFileHandle(name, { create: true });
			const writer = await handle.createWritable();
			await writer.write(new Uint8Array(bytes));
			await writer.close();
		}
		window.showDirectoryPicker = async () => folder;
	}, bytes);
	await page.locator('#storage-toggle').click();
	await page.evaluate(() => {
		const picker = window.showDirectoryPicker;
		window.showDirectoryPicker = async () => {
			window.showDirectoryPicker = picker;
			throw new DOMException('Private diagnostic from the picker.', 'SecurityError');
		};
	});
	await page.locator('#storage-menu [data-connect-folder]').click();
	const folderError = page.locator('#storage-menu .storage-folder-error');
	await expect(folderError).toContainText('Could not connect the folder');
	await expect(page.locator('#storage-menu')).not.toContainText('Private diagnostic');
	await page.locator('#storage-menu [data-connect-folder]').click();
	await expect(page.locator('#storage-menu .connected-folders')).toContainText('Fixture folder');
	await expect(folderError).toBeEmpty();
	await page.evaluate(() => {
		const prototype = FileSystemDirectoryHandle.prototype;
		let attempts = 0;
		prototype.requestPermission = async () => (++attempts === 1 ? 'denied' : 'granted');
	});
	await page.locator('#storage-menu [data-reconnect]').click();
	await expect(folderError).toContainText('Folder access was not granted');
	await page.locator('#storage-menu [data-reconnect]').click();
	await expect(folderError).toBeEmpty();
	await page.evaluate(async (bytes) => {
		const root = await navigator.storage.getDirectory();
		const folder = await root.getDirectoryHandle('Backup folder', { create: true });
		const handle = await folder.getFileHandle('retained.docx', { create: true });
		const writer = await handle.createWritable();
		await writer.write(new Uint8Array(bytes));
		await writer.close();
		window.showDirectoryPicker = async () => folder;
	}, bytes);
	await page.locator('#storage-menu [data-connect-folder]').click();
	await expect(page.locator('#storage-menu .connected-folders')).toContainText('Backup folder');
	await page.keyboard.press('Escape');
	await page.evaluate(() => {
		const prototype = FileSystemDirectoryHandle.prototype;
		window.restoreFolderSearch = () => {
			prototype.values = original;
		};
		const original = prototype.values;
		prototype.values = function () {
			if (this.name === 'Fixture folder')
				throw new DOMException('Private diagnostic from the folder scan.', 'InvalidStateError');
			return original.call(this);
		};
	});
	await page.locator('#search').fill('retained');
	const searchIssue = page.locator('#disk-search .search-issue');
	await expect(searchIssue).toContainText('Fixture folder: Could not search this folder.');
	await expect(searchIssue.getByRole('button', { name: 'Manage folders' })).toBeVisible();
	await expect(page.locator('#disk-search')).not.toContainText('Private diagnostic');
	await expect(page.locator('#disk-search')).not.toHaveAttribute('aria-busy', 'true');
	await expect(page.locator('#disk-search [data-disk-open]')).toContainText('retained.docx');
	await searchIssue.getByRole('button', { name: 'Manage folders' }).click();
	await expect(page.locator('#storage-menu')).toBeVisible();
	const backup = page.locator('.connected-folders > div').filter({ hasText: 'Backup folder' });
	await backup.getByRole('button', { name: 'Disconnect' }).click();
	await expect(backup).toHaveCount(0);
	await page.keyboard.press('Escape');
	await page.evaluate(() => window.restoreFolderSearch());
	await page.locator('#search').fill('brief.docx');
	await expect(searchIssue).toHaveCount(0);
	await expect(page.locator('#disk-search [data-disk-open]')).toHaveCount(1);
	await expect(page.locator('#disk-search')).toContainText('brief.docx');
	await page.locator('#search').fill('bud');
	await page.locator('#search').fill('brief');
	await page.locator('#search').fill('budget');
	await expect(page.locator('#disk-search [data-disk-open]')).toHaveCount(1);
	await expect(page.locator('#disk-search')).toContainText('budget.docx');
	await expect(page.locator('#disk-search')).not.toContainText('brief.docx');
	await page.evaluate(() => {
		const put = IDBObjectStore.prototype.put;
		IDBObjectStore.prototype.put = function (value, ...rest) {
			if (this.name === 'sources' && value.path === 'budget.docx') {
				IDBObjectStore.prototype.put = put;
				throw new DOMException('Private source-link write diagnostic.', 'QuotaExceededError');
			}
			return put.call(this, value, ...rest);
		};
	});
	await page.locator('#disk-search [data-disk-open]').click();
	await expect(page.locator('docx-editor')).toBeVisible();
	const id = await page.locator('.file-tab [data-open]').getAttribute('data-open');
	await expect(page.locator('#workspace-errors')).toContainText(
		'The workspace copy is open, but Office could not save its link to the original folder.',
	);
	await expect(page.locator('#workspace-errors')).not.toContainText('Private source-link');
	await page.locator('#dismiss-workspace-errors').click();
	await expect(page.locator('#workspace-error-panel')).toBeHidden();
	await page.locator('.file-tab [data-open]').click({ button: 'middle' });
	await expect(page.locator('.file-tab')).toHaveCount(0);
	await page.locator('#search').fill('budget.docx');
	await page.locator('#disk-search [data-disk-open]').click();
	await expect(page.locator('docx-editor')).toBeVisible();
	await expect(page.locator('.file-tab [data-open]')).toHaveAttribute('data-open', id);
	await page.locator('.file-tab [data-open]').click({ button: 'right' });
	await page.getByRole('menuitem', { name: 'File location', exact: true }).click();
	await expect(page.locator('#dialog')).toContainText('Fixture folder/budget.docx');
	await page.locator('#dialog-close').click();
	const editor = page.locator('docx-editor [contenteditable=true]').first();
	await editor.click();
	await page.keyboard.press('Control+End');
	await page.keyboard.type(' Unsaved tab edit.');
	await page.locator('.file-tab [data-open]').click({ button: 'middle' });
	await expect(page.locator('.file-tab')).toHaveCount(0);
	await page.locator('#search').fill('');
	await page.locator(`#files [data-open="${id}"]`).click();
	await expect(page.locator('docx-editor [contenteditable=true]').first()).toContainText(
		'Unsaved tab edit.',
	);
	for (let n = 0; n < 2; n++) {
		await page.locator('#rail [data-home]').click();
		await page.locator('[data-create=docx]').click();
		await expect(page.locator('.file-tab')).toHaveCount(n + 2);
	}
	await page.locator('.file-tab [data-open]').first().click({ button: 'right' });
	await page.getByRole('menuitem', { name: 'Close tabs to the right' }).click();
	await expect(page.locator('.file-tab')).toHaveCount(1);
	await page.locator('#rail [data-home]').click();
	await page.locator(`#files [data-file-menu="${id}"]`).click();
	await page.getByRole('menuitem', { name: 'Remove from workspace…' }).click();
	await page.locator('[data-confirm-remove]').click();
	await expect(page.locator(`#files [data-open="${id}"]`)).toHaveCount(0);
	await expect(page.locator('.file-tab')).toHaveCount(0);
	const original = await page.evaluate(async () => {
		const root = await navigator.storage.getDirectory();
		return Array.from(
			new Uint8Array(
				await (
					await (await root.getDirectoryHandle('Fixture folder')).getFileHandle('budget.docx')
				)
					.getFile()
					.then((f) => f.arrayBuffer()),
			),
		);
	});
	assert.deepEqual(original, bytes);
	await page.locator('.file-undo').click();
	await expect(page.locator(`#files [data-open="${id}"]`)).toHaveCount(1);
	// Chromium crashes when using an OPFS test handle deserialized after navigation.
	// Verify persisted metadata here; real disk permission prompts remain platform-owned.
	const savedFolders = await page.evaluate(
		() =>
			new Promise((resolve) => {
				const request = indexedDB.open('ooxml-suite-documents-locations');
				request.onsuccess = () => {
					const tx = request.result.transaction('folders');
					const read = tx.objectStore('folders').getAllKeys();
					read.onsuccess = () => resolve(read.result);
				};
			}),
	);
	assert.equal(savedFolders.length, 1);
	await page.locator('#search').fill('budget');
	await expect(page.locator('#disk-search [data-disk-open]')).toHaveCount(1);
	await page.locator('#storage-toggle').click();
	await page.locator('[data-disconnect]').click();
	await page.keyboard.press('Escape');
	await expect(page.locator('#disk-search')).toContainText('Connect a folder');

	// Test the browser fallback with a real directory selection and no persistent handle API.
	fixturePath = await mkdtemp(join(tmpdir(), 'ooxml-folder-check-'));
	await writeFile(join(fixturePath, 'snapshot.docx'), new Uint8Array(bytes));
	await page.evaluate(() => {
		window.showDirectoryPicker = undefined;
	});
	await page.locator('#storage-toggle').click();
	const picker = page.waitForEvent('filechooser');
	await page.locator('#storage-menu [data-connect-folder]').click();
	await (await picker).setFiles(fixturePath);
	await page.keyboard.press('Escape');
	await page.locator('#search').fill('snapshot');
	await expect(page.locator('#disk-search [data-disk-open]')).toHaveCount(1);
	await page.reload();
	await page.locator('#search').fill('snapshot');
	await expect(page.locator('#disk-search')).toContainText('Connect a folder');
	await page.locator('#search').fill('');
	await expect(page.locator('#library-title')).toHaveText('Your documents');
	await page.evaluate(() => {
		const original = File.prototype.arrayBuffer;
		File.prototype.arrayBuffer = function () {
			if (this.name === 'cannot-read.docx')
				return Promise.reject(
					new DOMException('Private diagnostic from the file reader.', 'NotReadableError'),
				);
			if (this.name === 'cancelled.docx')
				return Promise.reject(new DOMException('Cancelled.', 'AbortError'));
			return original.call(this);
		};
	});
	await page.locator('#file-input').setInputFiles([
		{ name: 'cannot-read.docx', mimeType: 'application/octet-stream', buffer: Buffer.from(bytes) },
		{ name: 'cancelled.docx', mimeType: 'application/octet-stream', buffer: Buffer.from(bytes) },
		{ name: 'imported.docx', mimeType: 'application/octet-stream', buffer: Buffer.from(bytes) },
	]);
	const importErrors = page.locator('#workspace-errors li');
	await expect(importErrors).toHaveCount(1);
	await expect(importErrors).toHaveText(
		'Could not read a selected file. Choose it again or try a local copy.',
	);
	await expect(
		page.locator('.file-tab [data-open]').filter({ hasText: 'imported.docx' }),
	).toBeVisible();
	await page.locator('#dismiss-workspace-errors').click();
	if (await page.locator('#rename').isVisible()) await page.locator('#rename').click();
	else {
		await page.locator('#actions-more').click();
		await page.getByRole('menuitem', { name: 'Rename', exact: true }).click();
	}
	const renameDialog = page.getByRole('dialog', { name: 'Rename file' });
	const renameInput = renameDialog.getByRole('textbox', { name: 'File name' });
	const renameSubmit = renameDialog.getByRole('button', { name: 'Rename', exact: true });
	const renameError = renameDialog.getByRole('alert');
	await renameInput.fill('new-name.xlsx');
	await renameSubmit.click();
	await expect(renameError).toHaveText('Keep the .docx extension.');
	const failNextDocumentWrite = () =>
		page.evaluate(() => {
			const transaction = IDBDatabase.prototype.transaction;
			IDBDatabase.prototype.transaction = function (names, mode, ...rest) {
				if (
					this.name === 'ooxml-suite-documents' &&
					mode === 'readwrite' &&
					Array.isArray(names) &&
					names.includes('documents')
				) {
					IDBDatabase.prototype.transaction = transaction;
					throw new DOMException('Private diagnostic from document storage.', 'UnknownError');
				}
				return transaction.call(this, names, mode, ...rest);
			};
		});
	await failNextDocumentWrite();
	await renameInput.fill('new-name.docx');
	await renameSubmit.click();
	await expect(renameError).toHaveText(
		'Could not rename the file. Try again, or reopen the file and retry.',
	);
	await expect(renameInput).toHaveValue('new-name.docx');
	await expect(
		page.locator('.file-tab [data-open]').filter({ hasText: 'imported.docx' }),
	).toBeVisible();
	await expect(page.locator('#workspace-error-panel')).toBeHidden();
	await renameSubmit.click();
	await expect(renameDialog).toBeHidden();
	await expect(
		page.locator('.file-tab [data-open]').filter({ hasText: 'new-name.docx' }),
	).toBeVisible();

	const renamedTab = page.locator('.file-tab [data-open]').filter({ hasText: 'new-name.docx' });
	const renamedId = await renamedTab.getAttribute('data-open');
	const content = page.locator('docx-editor [contenteditable=true]').first();
	await content.click();
	await page.keyboard.press('Control+End');
	await page.keyboard.type(' Retain this unsaved edit.');
	await failNextDocumentWrite();
	const saveDocument = async () => {
		if (await page.locator('#save').isVisible()) await page.locator('#save').click();
		else {
			await page.locator('#actions-more').click();
			await page.getByRole('menuitem', { name: 'Save', exact: true }).click();
		}
	};
	await saveDocument();
	await expect(page.locator('#workspace-errors li')).toHaveText(
		'Could not save the file. Your edits are still open. Try saving again or download a copy.',
	);
	await expect(content).toContainText('Retain this unsaved edit.');
	await page.locator('#dismiss-workspace-errors').click();
	await saveDocument();
	await expect(page.locator('#status')).toHaveText('Saved to this device');
	await page.reload();
	await expect(page.locator('docx-editor [contenteditable=true]').first()).toContainText(
		'Retain this unsaved edit.',
	);
	await expect(page.locator(`.file-tab [data-open="${renamedId}"]`)).toBeVisible();

	await page.locator('#rail [data-home]').click();
	await page.setViewportSize({ width: 390, height: 844 });
	await page.locator('[data-storage]').first().click();
	const box = await page.locator('#storage-menu').boundingBox();
	assert(box.x >= 0 && box.x + box.width <= 390);
	await page.screenshot({
		path: join(process.env.TEMP, 'ooxml-storage-phone.png'),
		animations: 'disabled',
	});
	assert.deepEqual(errors, []);
	console.log(
		'Distinct menus, connected folder search, snapshot fallback, stale query protection, original-file preservation, remove/undo, tab close/save and context menus passed.',
	);
} finally {
	await browser.close();
	if (fixturePath) {
		await unlink(join(fixturePath, 'snapshot.docx'));
		await rmdir(fixturePath);
	}
}
