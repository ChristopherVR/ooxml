import { createRequire } from 'node:module';
import { fileCommand, ribbonLayoutInit } from './suite-check-init.mjs';

const require = createRequire(new URL('../../e2e/docx/package.json', import.meta.url));
const { chromium, expect } = require('@playwright/test');
const browser = await chromium.launch({ channel: 'chromium' });
try {
	const page = await browser.newPage();
	await page.addInitScript(ribbonLayoutInit);
	await page.goto(process.env.SUITE_URL || 'http://127.0.0.1:8133');
	await page.locator('[data-create=docx]').click();
	await expect(page.locator('docx-editor [contenteditable=true]').first()).toBeVisible();

	const renameError = 'Could not rename the file. Try again, or reopen the file and retry.';
	const refreshError =
		'The file was renamed, but the Home list did not refresh. Reload Office to see the new name there.';
	const dialog = page.locator('#dialog');
	const field = dialog.getByRole('textbox', { name: 'File name' });
	const notices = page.locator('#workspace-errors li');
	const tab = page.locator('#tabs [role=tab][aria-selected=true]');
	const openRename = async () => {
		await fileCommand(page, 'rename');
		await expect(field).toBeVisible();
	};
	const submit = () => dialog.getByRole('button', { name: 'Rename', exact: true }).click();
	const failNext = (which) =>
		page.evaluate((fault) => {
			const prototype = IDBDatabase.prototype;
			const original = prototype.transaction;
			let committed = false;
			prototype.transaction = function (stores, mode, ...options) {
				const write = mode === 'readwrite' && Array.isArray(stores) && stores.includes('documents');
				// Rename first reads the embedded links. Only a later read, after a
				// successful commit, can exercise recovery from a failed Home refresh.
				if (fault === 'refresh' && !committed) {
					const tx = original.call(this, stores, mode, ...options);
					if (write) tx.addEventListener('complete', () => (committed = true));
					return tx;
				}
				const matches =
					fault === 'refresh' || fault === 'links'
						? stores === 'info' && mode !== 'readwrite'
						: write;
				if (!matches) return original.call(this, stores, mode, ...options);
				prototype.transaction = original;
				// Model dismissal at the moment the asynchronous rename write completes unsuccessfully.
				if (fault === 'dismissed') document.getElementById('dialog').close();
				throw new DOMException('Synthetic storage failure', 'UnknownError');
			};
		}, which);

	await openRename();
	const original = await field.inputValue();
	await field.fill('Links unavailable.docx');
	await failNext('links');
	await submit();
	await expect(dialog.getByRole('alert')).toHaveText(renameError);
	await expect(field).toHaveValue('Links unavailable.docx');
	await expect(tab).toContainText(original);
	await page.keyboard.press('Escape');

	await openRename();
	await expect(field).toHaveValue(original);
	await field.fill('Not saved.docx');
	await failNext('inline');
	await submit();
	await expect(dialog.getByRole('alert')).toHaveText(renameError);
	await expect(notices).toHaveCount(0);
	await expect(tab).toContainText(original);
	await page.keyboard.press('Escape');
	await expect(dialog).toBeHidden();

	await openRename();
	await field.fill('Not saved either.docx');
	await failNext('dismissed');
	await submit();
	await expect(dialog).toBeHidden();
	await expect(notices).toHaveText([renameError]);
	await expect(tab).toContainText(original);

	await openRename();
	await field.fill('Saved despite refresh.docx');
	await failNext('refresh');
	await submit();
	await expect(dialog).toBeHidden();
	await expect(notices).toHaveText([renameError, refreshError]);
	await expect(tab).toContainText('Saved despite refresh.docx');
	await openRename();
	await expect(field).toHaveValue('Saved despite refresh.docx');
	await field.fill('Ordinary rename.docx');
	await submit();
	await expect(tab).toContainText('Ordinary rename.docx');
	await expect(notices).toHaveCount(2);
	console.log(
		'Office Rename: inline and persistent failures, saved rename with failed refresh, and normal retry passed.',
	);
} finally {
	await browser.close();
}
