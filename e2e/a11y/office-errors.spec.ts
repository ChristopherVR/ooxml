import { createHash } from 'node:crypto';
import { open, readFile, writeFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { excelWorkbook, wordDocument } from './support/fixtures';
import { expect, openDocument, openHome, settle, test, whileOffline } from './support/suite';

test('Excel export failures stay visible after a successful save, until dismissed', async ({
	page,
}) => {
	await openDocument(page, 'xlsx');
	await page.evaluate(() => {
		const click = HTMLAnchorElement.prototype.click;
		HTMLAnchorElement.prototype.click = function () {
			if (this.download.endsWith('.csv')) {
				HTMLAnchorElement.prototype.click = click;
				throw new Error('The spreadsheet download could not start.');
			}
			click.call(this);
		};
	});
	const editor = page.locator('xlsx-editor');
	await editor.getByRole('button', { name: 'File', exact: true }).click();
	await editor
		.locator('.item')
		.filter({ hasText: /^Export$/u })
		.click();
	await editor.getByRole('button', { name: 'Export as CSV' }).click();

	const errors = page.getByRole('region', { name: 'Office errors' });
	await expect(errors.getByRole('listitem')).toHaveText(
		'The spreadsheet download could not start.',
	);
	await page.keyboard.press('Control+s');
	await expect(page.locator('footer.statusbar #status')).toHaveText('Saved to this device');
	await expect(errors.getByRole('listitem')).toHaveCount(1);
	await errors.getByRole('button', { name: 'Dismiss errors' }).click();
	await expect(errors).toBeHidden();
});

test('a failure to load the Office workspace is visible instead of leaving a blank shell', async ({
	page,
}) => {
	await page.route('**/suite-assets/main-*.js', (route) => route.abort());
	await page.goto('/?suite#/');
	await expect(page.getByRole('region', { name: 'Office errors' })).toContainText(
		'Could not load part of the app.',
	);
});

for (const [route, errorName] of [
	['Home', 'AbortError'],
	['a direct document', 'UnknownError'],
] as const) {
	test(`startup explains an interrupted Home file list when opening ${route}`, async ({ page }) => {
		await openHome(page);
		await expect(page.locator('html[data-boot]')).toHaveCount(0);
		await page.locator('#create-row [data-create="docx"]').click();
		const tab = page.getByRole('tab', { name: /Document 1\.docx/u });
		const editor = page.locator('docx-editor .ProseMirror').first();
		await expect(tab).toBeVisible();
		await expect(page.locator('#status')).toHaveText(/^(?:Ready|Local|Saved)/u);
		await editor.focus();
		await page.keyboard.type('Saved before the library was interrupted.');
		await page.keyboard.press('Control+s');
		await expect(page.locator('#status')).toHaveText('Saved to this device');
		if (route === 'Home')
			await page.locator('#tabs').getByRole('tab', { name: 'Home', exact: true }).click();

		await page.addInitScript((name) => {
			const key = 'office-test-initial-file-list-fault';
			if (sessionStorage.getItem(key)) return;
			const getAll = IDBObjectStore.prototype.getAll;
			IDBObjectStore.prototype.getAll = function (query, count) {
				if (this.name !== 'info' || this.transaction.mode !== 'readonly')
					return getAll.call(this, query, count);
				IDBObjectStore.prototype.getAll = getAll;
				sessionStorage.setItem(key, name);
				document.documentElement.dataset.startupFileListFailure = name;
				if (name === 'AbortError') {
					const request = getAll.call(this, query, count);
					this.transaction.abort();
					return request;
				}
				throw new DOMException('PRIVATE-STARTUP-FILE-LIST-DETAIL', name);
			};
		}, errorName);

		await page.reload();
		await expect(page.locator('html')).toHaveAttribute('data-startup-file-list-failure', errorName);
		await expect(page.locator('html[data-boot]')).toHaveCount(0);
		if (route === 'Home')
			await expect(page.getByRole('heading', { name: 'Your documents' })).toBeVisible();
		else await expect(editor).toContainText('Saved before the library was interrupted.');
		const errors = page.getByRole('region', { name: 'Office errors' });
		await expect(errors.getByRole('listitem')).toHaveText(
			'Office could not load the Home file list. Save any open edits before reloading Office.',
		);
		await expect(errors).not.toContainText('PRIVATE-STARTUP-FILE-LIST-DETAIL');

		await page.reload();
		if (route === 'Home')
			await page.locator('#files [data-open]').filter({ hasText: 'Document 1.docx' }).click();
		await expect(editor).toContainText('Saved before the library was interrupted.');
		await expect(errors).toBeHidden();
	});
}

test('an opened gallery sample survives an interrupted Home list refresh', async ({ page }) => {
	const { buffer } = await wordDocument();
	const sha256 = createHash('sha256').update(buffer).digest('hex');
	await page.route('**/samples/manifest.json', (route) =>
		route.fulfill({
			json: {
				samples: [
					{ id: 'sample-test', file: 'docx/sample-test.docx', size: buffer.length, sha256 },
				],
			},
		}),
	);
	let downloads = 0;
	await page.route('**/samples/docx/sample-test.docx', (route) => {
		downloads++;
		return route.fulfill({ body: buffer });
	});
	await page.addInitScript(() => {
		if (!new URL(location.href).searchParams.has('sample')) return;
		const getAll = IDBObjectStore.prototype.getAll;
		IDBObjectStore.prototype.getAll = function (query, count) {
			const request = getAll.call(this, query, count);
			if (
				this.transaction.db.name === 'ooxml-suite-documents' &&
				this.name === 'info' &&
				this.transaction.mode === 'readonly' &&
				document.querySelector('docx-editor')
			) {
				IDBObjectStore.prototype.getAll = getAll;
				document.documentElement.dataset.testSampleRefresh = 'interrupted';
				this.transaction.abort();
			}
			return request;
		};
	});
	await page.goto('/?suite&sample=sample-test#/');
	const tab = page.getByRole('tab', { name: /sample-test\.docx/u });
	const editor = page.locator('docx-editor .ProseMirror').first();
	await expect(tab).toBeVisible();
	await expect(editor).toContainText('Annual report');
	await expect(page.locator('html')).toHaveAttribute('data-test-sample-refresh', 'interrupted');
	await expect(
		page.getByRole('region', { name: 'Office errors' }).getByRole('listitem'),
	).toHaveText(
		'The sample is open, but the Home list did not refresh. Save any open edits before reloading Office.',
	);
	await expect(page.getByRole('button', { name: 'Retry', exact: true })).toHaveCount(0);
	expect(downloads).toBe(1);
	await page.reload();
	await expect(editor).toContainText('Annual report');
	await page.locator('#tabs').getByRole('tab', { name: 'Home', exact: true }).click();
	await expect(
		page.locator('#files [data-open]').filter({ hasText: 'sample-test.docx' }),
	).toHaveCount(1);
	expect(downloads).toBe(1);
	await expect(page.locator('#workspace-error-panel')).toBeHidden();
});

test('canceling Word PDF options does not report an error', async ({ page }) => {
	await openDocument(page, 'docx');
	const editor = page.locator('docx-editor');
	await editor.locator('.dve-ribbon .file').click();
	await editor.locator('.dve-backstage .item', { hasText: 'Export' }).click();
	await editor.getByRole('button', { name: 'Create PDF' }).click();
	const options = editor.locator('.dve-pdf-options-dialog');
	await options.getByRole('button', { name: 'Cancel' }).click();
	await expect(options).toBeHidden();
	await expect(page.getByRole('region', { name: 'Office errors' })).toBeHidden();
});

test('Visio File > Export reports a PDF writer failure in the workspace without losing the drawing', async ({
	page,
}) => {
	await openDocument(page, 'vsdx');
	let missingWriter = false;
	await page.route('**/suite-assets/viewer-pdf-*.js', (route) => {
		missingWriter = true;
		return route.abort();
	});
	const viewer = page.locator('visio-viewer');
	await viewer.locator('office-ui-ribbon .file').click();
	await viewer.locator('[data-backstage-item="export"]').click();
	const exportButton = viewer.locator('[data-backstage-action="export-pdf"]').first();
	await exportButton.click();
	await expect.poll(() => missingWriter).toBe(true);
	const errors = page.getByRole('region', { name: 'Office errors' });
	await expect(errors.getByRole('listitem')).toHaveText(
		'Could not load part of the app. Check your connection, then reload the app.',
	);
	await expect(exportButton).toBeEnabled();
	const drawingStatus = viewer.locator('[data-status]');
	await expect(drawingStatus).toHaveCount(1);
	await expect(drawingStatus).not.toContainText(/Preparing the PDF|dynamically imported module/u);
	await errors.getByRole('button', { name: 'Dismiss errors' }).click();
	await expect(errors).toBeHidden();
	await viewer.locator('.backstage').press('Escape');
	await expect(viewer.locator('svg.paper').first()).toBeVisible();
});

test('Visio File > Export still downloads the drawing when the PDF writer is available', async ({
	page,
}) => {
	await openDocument(page, 'vsdx');
	const viewer = page.locator('visio-viewer');
	await viewer.locator('office-ui-ribbon .file').click();
	await viewer.locator('[data-backstage-item="export"]').click();
	const [download] = await Promise.all([
		page.waitForEvent('download'),
		viewer.locator('[data-backstage-action="export-pdf"]').first().click(),
	]);
	expect(download.suggestedFilename()).toBe('Process.pdf');
	const pdf = (await readFile(await download.path())).toString('latin1');
	expect(pdf.startsWith('%PDF-')).toBe(true);
	expect(pdf).toContain('/Type /Page');
	await expect(page.getByRole('region', { name: 'Office errors' })).toBeHidden();
});

for (const action of ['Download', 'Restore']) {
	test(`Version history explains when a version selected for ${action.toLowerCase()} has expired`, async ({
		page,
	}) => {
		await openDocument(page, 'docx');
		const editable = page.locator('docx-editor .ProseMirror').first();
		await editable.focus();
		await page.keyboard.press('Control+End');
		await page.keyboard.type(' Saved edit.');
		await page.keyboard.press('Control+s');
		await expect(page.locator('footer.statusbar #status')).toHaveText('Saved to this device');

		const openHistory = async () => {
			await page.locator('#actions-more').click();
			await page.getByRole('menuitem', { name: 'Versions', exact: true }).click();
		};
		await openHistory();
		const history = page.locator('dialog#dialog');
		await expect(history.getByRole('heading')).toHaveText('Version history');
		const versionAction = history.getByRole('button', { name: action, exact: true });
		await expect(versionAction).toHaveCount(1);
		// Simulate another tab pruning the version after this tab opened its history.
		const versionId = await versionAction.getAttribute(`data-version-${action.toLowerCase()}`);
		if (!versionId) throw new Error('Expected an existing version');
		await page.evaluate(
			(id) =>
				new Promise<void>((resolve, reject) => {
					const open = indexedDB.open('ooxml-suite-versions', 1);
					open.onerror = () => reject(open.error);
					open.onsuccess = () => {
						const db = open.result;
						const tx = db.transaction('versions', 'readwrite');
						tx.objectStore('versions').delete(id);
						tx.oncomplete = () => {
							db.close();
							resolve();
						};
						tx.onabort = () => {
							db.close();
							reject(tx.error);
						};
					};
				}),
			versionId,
		);

		await versionAction.click();
		await expect(history).toBeHidden();
		const errors = page.getByRole('region', { name: 'Office errors' });
		await expect(errors.getByRole('listitem')).toHaveText(
			'This version is no longer available. Open Version history again to refresh the list.',
		);
		await expect(editable).toContainText('Saved edit.');
		await openHistory();
		await expect(history).toContainText('No earlier versions yet.');
	});
}

test.describe('workspace removal download', () => {
	test.use({ serviceWorkers: 'block' });

	test('loads workspace removal only when selected and reports an unavailable action', async ({
		page,
	}) => {
		let requests = 0;
		await page.route('**/suite-assets/remove-workspace-file-*.js', (route) => {
			requests++;
			return route.abort();
		});
		await openDocument(page, 'docx');
		expect(requests).toBe(0);
		const tab = page.getByRole('tab', { name: /Accessible report\.docx/u });
		await tab.click({ button: 'right' });
		const remove = page.getByRole('menuitem', { name: /^Remove from workspace/u });
		await expect(remove).toBeVisible();
		expect(requests).toBe(0);
		await remove.click();

		await expect(page.getByRole('region', { name: 'Office errors' })).toContainText(
			'Office could not open file removal. Reload the workspace and try again.',
		);
		expect(requests).toBe(1);
		await expect(page.getByRole('dialog', { name: 'Remove file' })).toBeHidden();
		await expect(tab).toBeVisible();
		await expect(page.locator('docx-editor .ProseMirror').first()).toContainText('Annual report');
	});
});

test('first workspace removal still works offline after the shell is installed', async ({
	page,
	context,
}) => {
	await openDocument(page, 'docx');
	await page.waitForFunction(() => !!navigator.serviceWorker.controller, undefined, {
		timeout: 20_000,
	});
	await whileOffline(context, async () => {
		const tab = page.getByRole('tab', { name: /Accessible report\.docx/u });
		await tab.click({ button: 'right' });
		const loaded = page.waitForResponse('**/suite-assets/remove-workspace-file-*.js');
		await page.getByRole('menuitem', { name: /^Remove from workspace/u }).click();
		const dialog = page.getByRole('dialog', { name: 'Remove file' });
		await dialog.getByRole('button', { name: 'Remove from workspace', exact: true }).click();
		expect((await loaded).fromServiceWorker()).toBe(true);
		await expect(tab).toHaveCount(0);
		const undo = page.getByRole('button', { name: 'Undo removal', exact: true });
		await undo.click();
		await expect(undo).toBeHidden();
		await expect(
			page.locator('#files [data-open]').filter({ hasText: 'Accessible report.docx' }),
		).toBeVisible();
	});
});

for (const place of ['document tab', 'Home row'] as const) {
	test(`Remove from workspace explains a failed initial read from the ${place}`, async ({
		page,
	}) => {
		await openDocument(page, 'docx');
		const tab = page.getByRole('tab', { name: /Accessible report\.docx/u });
		const file = page.getByRole('button', { name: 'File actions: Accessible report.docx' });
		if (place === 'Home row') await page.locator('#tabs [data-home]').click();
		await page.evaluate((where) => {
			const get = IDBObjectStore.prototype.get;
			IDBObjectStore.prototype.get = function (key) {
				if (this.name !== 'documents' || this.transaction.mode !== 'readonly')
					return get.call(this, key);
				IDBObjectStore.prototype.get = get;
				if (where === 'Home row')
					throw new DOMException('PRIVATE-REMOVE-DOCUMENT-DETAIL', 'UnknownError');
				const request = get.call(this, key);
				this.transaction.abort();
				return request;
			};
		}, place);
		const openRemoval = async () => {
			if (place === 'Home row') await file.click();
			else await tab.click({ button: 'right' });
			await page.getByRole('menuitem', { name: /^Remove from workspace/u }).click();
		};
		await openRemoval();
		const errors = page.getByRole('region', { name: 'Office errors' });
		const dialog = page.getByRole('dialog', { name: 'Remove file' });
		await expect(errors.getByRole('listitem')).toHaveText(
			'Office could not open file removal. Try Remove from workspace again.',
		);
		await expect(errors).not.toContainText('PRIVATE-REMOVE-DOCUMENT-DETAIL');
		await expect(dialog).toBeHidden();
		await expect(tab).toBeVisible();
		if (place === 'Home row') await expect(file).toBeVisible();

		await errors.getByRole('button', { name: 'Dismiss errors' }).click();
		await openRemoval();
		await expect(dialog).toBeVisible();
		await dialog.getByRole('button', { name: 'Cancel', exact: true }).click();
		await expect(tab).toBeVisible();
		if (place === 'Home row') await expect(file).toBeVisible();
		await expect(errors).toBeHidden();
	});
}

test('a failed workspace removal is explained in the dialog and can be retried', async ({
	page,
}) => {
	await openDocument(page, 'docx');
	const tab = page.getByRole('tab', { name: /Accessible report\.docx/u });
	const openRemoval = async () => {
		await tab.click({ button: 'right' });
		await page.getByRole('menuitem', { name: /^Remove from workspace/u }).click();
	};
	const dialog = page.getByRole('dialog', { name: 'Remove file' });
	await openRemoval();
	await dialog.getByRole('button', { name: 'Cancel', exact: true }).click();
	await expect(dialog).toBeHidden();
	await expect(page.locator('#workspace-error-panel')).toBeHidden();
	await expect(tab).toBeVisible();

	await openRemoval();
	await page.evaluate(() => {
		const transaction = IDBDatabase.prototype.transaction;
		IDBDatabase.prototype.transaction = function (stores, mode, options) {
			if (
				this.name === 'ooxml-suite-documents' &&
				mode === 'readwrite' &&
				Array.isArray(stores) &&
				stores.includes('documents')
			) {
				IDBDatabase.prototype.transaction = transaction;
				throw new DOMException('PRIVATE-REMOVE-STORAGE-DIAGNOSTIC', 'UnknownError');
			}
			return transaction.call(this, stores, mode, options);
		};
	});
	const confirm = dialog.getByRole('button', { name: 'Remove from workspace', exact: true });
	await confirm.click();
	await expect(dialog.getByRole('alert')).toHaveText(
		'Office could not remove the file from this workspace. Try Remove from workspace again.',
	);
	await expect(page.locator('#workspace-error-panel')).toBeHidden();
	await expect(page.locator('body')).not.toContainText('PRIVATE-REMOVE-STORAGE-DIAGNOSTIC');
	await expect(confirm).toBeFocused();
	await expect(tab).toBeVisible();

	await confirm.click();
	await expect(dialog).toBeHidden();
	await expect(tab).toHaveCount(0);
	const undo = page.getByRole('button', { name: 'Undo removal', exact: true });
	await undo.click();
	await expect(undo).toBeHidden();
	await page.locator('#files [data-open]').filter({ hasText: 'Accessible report.docx' }).click();
	await expect(page.locator('docx-editor .ProseMirror').first()).toContainText('Annual report');
	await expect(page.locator('#workspace-error-panel')).toBeHidden();
});

test('a completed workspace removal reports an interrupted Home list refresh', async ({ page }) => {
	await openDocument(page, 'docx');
	const tab = page.getByRole('tab', { name: /Accessible report\.docx/u });
	await tab.click({ button: 'right' });
	await page.getByRole('menuitem', { name: /^Remove from workspace/u }).click();
	const dialog = page.getByRole('dialog', { name: 'Remove file' });
	await expect(dialog).toBeVisible();

	// The Undo button is created only after removal commits. Leave the earlier list read alone.
	await page.evaluate(() => {
		const getAll = IDBObjectStore.prototype.getAll;
		IDBObjectStore.prototype.getAll = function (query, count) {
			const request = getAll.call(this, query, count);
			if (
				this.transaction.db.name === 'ooxml-suite-documents' &&
				this.name === 'info' &&
				this.transaction.mode === 'readonly' &&
				document.querySelector('.file-undo')
			) {
				IDBObjectStore.prototype.getAll = getAll;
				document.documentElement.dataset.testRemoveRefresh = 'interrupted';
				this.transaction.abort();
			}
			return request;
		};
	});
	await dialog.getByRole('button', { name: 'Remove from workspace', exact: true }).click();
	await expect(dialog).toBeHidden();
	await expect(tab).toHaveCount(0);
	await expect(page.getByRole('button', { name: 'Undo removal', exact: true })).toBeVisible();
	await expect(page.locator('footer.statusbar #status')).toHaveText(
		'Accessible report.docx removed. Original disk file kept.',
	);
	await expect(page.locator('html')).toHaveAttribute('data-test-remove-refresh', 'interrupted');
	await expect(
		page.getByRole('region', { name: 'Office errors' }).getByRole('listitem'),
	).toHaveText(
		'The file was removed, but the Home list did not refresh. Undo is still available. Save open edits before reloading Office.',
	);

	await page.reload();
	await expect(page.locator('html[data-boot]')).toHaveCount(0);
	await expect(
		page.locator('#files [data-open]').filter({ hasText: 'Accessible report.docx' }),
	).toHaveCount(0);
	await expect(page.locator('#workspace-error-panel')).toBeHidden();
});

test('Undo removal reports an interrupted Home refresh after the file is restored', async ({
	page,
}) => {
	await openDocument(page, 'docx');
	const tab = page.getByRole('tab', { name: /Accessible report\.docx/u });
	await tab.click({ button: 'right' });
	await page.getByRole('menuitem', { name: /^Remove from workspace/u }).click();
	await page
		.getByRole('dialog', { name: 'Remove file' })
		.getByRole('button', { name: 'Remove from workspace', exact: true })
		.click();
	const undo = page.getByRole('button', { name: 'Undo removal', exact: true });
	await expect(undo).toBeVisible();
	const file = page.locator('#files [data-open]').filter({ hasText: 'Accessible report.docx' });
	await expect(file).toHaveCount(0);

	// Let Undo commit. Interrupt only the subsequent Home list read.
	await page.evaluate(() => {
		const getAll = IDBObjectStore.prototype.getAll;
		IDBObjectStore.prototype.getAll = function (query, count) {
			const request = getAll.call(this, query, count);
			if (
				this.transaction.db.name === 'ooxml-suite-documents' &&
				this.name === 'info' &&
				this.transaction.mode === 'readonly'
			) {
				IDBObjectStore.prototype.getAll = getAll;
				this.transaction.abort();
			}
			return request;
		};
	});
	await undo.click();
	await expect(undo).toBeHidden();
	await expect(page.locator('footer.statusbar #status')).toHaveText('File restored');
	await expect(
		page.getByRole('region', { name: 'Office errors' }).getByRole('listitem'),
	).toHaveText(
		'The file was restored, but the Home list did not refresh. Save any open edits before reloading Office.',
	);
	await page.reload();
	await expect(file).toHaveCount(1);
	await file.click();
	await expect(page.locator('docx-editor .ProseMirror').first()).toContainText('Annual report');
	await expect(page.locator('#workspace-error-panel')).toBeHidden();
});

test('Version history shows a failed download inside the dialog and retries the same version', async ({
	page,
}) => {
	await openDocument(page, 'docx');
	const editable = page.locator('docx-editor .ProseMirror').first();
	await editable.focus();
	await page.keyboard.press('Control+End');
	await page.keyboard.type(' Newer edits stay open.');
	await page.keyboard.press('Control+s');
	await expect(page.locator('footer.statusbar #status')).toHaveText('Saved to this device');

	await page.locator('#actions-more').click();
	await page.getByRole('menuitem', { name: 'Versions', exact: true }).click();
	const history = page.getByRole('dialog', { name: 'Version history' });
	const downloadVersion = history.getByRole('button', { name: 'Download', exact: true });
	await page.evaluate(() => {
		const click = HTMLAnchorElement.prototype.click;
		HTMLAnchorElement.prototype.click = function () {
			if (this.download.startsWith('Accessible report (')) {
				HTMLAnchorElement.prototype.click = click;
				throw new Error('PRIVATE-VERSION-DOWNLOAD-DIAGNOSTIC');
			}
			click.call(this);
		};
	});

	await downloadVersion.click();
	const alert = history.getByRole('alert');
	await expect(alert).toHaveText(
		'The browser could not start downloading this version. Try Download again.',
	);
	await expect(page.getByRole('region', { name: 'Office errors' })).toBeHidden();
	const [file] = await Promise.all([page.waitForEvent('download'), downloadVersion.click()]);
	expect(file.suggestedFilename()).toMatch(/^Accessible report \(.*\)\.docx$/u);
	const zip = await JSZip.loadAsync(await readFile(await file.path()));
	const xml = await zip.file('word/document.xml')?.async('string');
	expect(xml).toContain('Annual report');
	expect(xml).not.toContain('Newer edits stay open.');
	await expect(history).toBeVisible();
	await expect(alert).toBeEmpty();
	await history.getByRole('button', { name: 'Close' }).click();
	await expect(editable).toContainText('Newer edits stay open.');
});

test('Version history explains an interrupted version read and downloads only once when retried', async ({
	page,
}) => {
	await openDocument(page, 'docx');
	const editable = page.locator('docx-editor .ProseMirror').first();
	await editable.focus();
	await page.keyboard.press('Control+End');
	await page.keyboard.type(' Current version stays open.');
	await page.keyboard.press('Control+s');
	await expect(page.locator('footer.statusbar #status')).toHaveText('Saved to this device');
	await page.locator('#actions-more').click();
	await page.getByRole('menuitem', { name: 'Versions', exact: true }).click();
	const history = page.getByRole('dialog', { name: 'Version history' });
	const download = history.getByRole('button', { name: 'Download', exact: true });
	await expect(download).toBeVisible();
	await page.evaluate(() => {
		const get = IDBObjectStore.prototype.get;
		IDBObjectStore.prototype.get = function (key) {
			const request = get.call(this, key);
			if (this.name === 'versions' && this.transaction.mode === 'readonly') {
				IDBObjectStore.prototype.get = get;
				this.transaction.abort();
			}
			return request;
		};
	});

	const downloads: string[] = [];
	page.on('download', (file) => downloads.push(file.suggestedFilename()));
	await download.click();
	const alert = history.getByRole('alert');
	await expect(alert).toHaveText(
		'Office could not read this version on this device. Try Download again.',
	);
	await expect(download).toBeFocused();
	await expect(page.getByRole('region', { name: 'Office errors' })).toBeHidden();
	expect(downloads).toEqual([]);

	const [file] = await Promise.all([
		page.waitForEvent('download'),
		download.evaluate((button) => {
			if (!(button instanceof HTMLButtonElement)) throw new Error('Expected Download button');
			button.click();
			button.click();
		}),
	]);
	const zip = await JSZip.loadAsync(await readFile(await file.path()));
	const xml = await zip.file('word/document.xml')?.async('string');
	expect(xml).toContain('Annual report');
	expect(xml).not.toContain('Current version stays open.');
	await expect(alert).toBeEmpty();
	await expect(history).toBeVisible();
	await history.getByRole('button', { name: 'Close' }).click();
	await expect(editable).toContainText('Current version stays open.');
	expect(downloads).toEqual([file.suggestedFilename()]);
});

test('Version history explains an interrupted restore read and restores only when retried', async ({
	page,
}) => {
	await openDocument(page, 'docx');
	const editable = page.locator('docx-editor .ProseMirror').first();
	await editable.focus();
	await page.keyboard.press('Control+End');
	await page.keyboard.type(' Current version stays open.');
	await page.keyboard.press('Control+s');
	await expect(page.locator('footer.statusbar #status')).toHaveText('Saved to this device');

	const openHistory = async () => {
		await page.locator('#actions-more').click();
		await page.getByRole('menuitem', { name: 'Versions', exact: true }).click();
	};
	await openHistory();
	const history = page.getByRole('dialog', { name: 'Version history' });
	const restore = history.getByRole('button', { name: 'Restore', exact: true });
	await expect(restore).toBeVisible();
	await page.evaluate(() => {
		const get = IDBObjectStore.prototype.get;
		IDBObjectStore.prototype.get = function (key) {
			const request = get.call(this, key);
			if (this.name === 'versions' && this.transaction.mode === 'readonly') {
				IDBObjectStore.prototype.get = get;
				this.transaction.abort();
			}
			return request;
		};
	});

	await restore.click();
	await expect(history.getByRole('alert')).toHaveText(
		'Office could not read this version on this device. Try Restore again.',
	);
	await expect(restore).toBeFocused();
	await expect(editable).toContainText('Current version stays open.');
	await expect(page.getByRole('region', { name: 'Office errors' })).toBeHidden();

	await restore.click();
	await expect(history).toBeHidden();
	await expect(editable).toContainText('Annual report');
	await expect(editable).not.toContainText('Current version stays open.');
	await openHistory();
	await expect(history).toContainText('Replaced by: Restored an earlier version');
	await expect(page.getByRole('region', { name: 'Office errors' })).toBeHidden();
});

for (const failure of ['UnknownError', 'AbortError'] as const) {
	test(`Version history reports a failed restore save where it can be retried (${failure})`, async ({
		page,
	}) => {
		await openDocument(page, 'docx');
		const editable = page.locator('docx-editor .ProseMirror').first();
		await editable.focus();
		await page.keyboard.press('Control+End');
		await page.keyboard.type(' Current version stays open.');
		await page.keyboard.press('Control+s');
		await expect(page.locator('footer.statusbar #status')).toHaveText('Saved to this device');

		await page.locator('#actions-more').click();
		await page.getByRole('menuitem', { name: 'Versions', exact: true }).click();
		const history = page.getByRole('dialog', { name: 'Version history' });
		const restore = history.getByRole('button', { name: 'Restore', exact: true });
		await expect(restore).toHaveCount(1);
		await page.evaluate((failureName) => {
			const transaction = IDBDatabase.prototype.transaction;
			IDBDatabase.prototype.transaction = function (stores, mode, options) {
				if (this.name === 'ooxml-suite-documents' && mode === 'readwrite') {
					IDBDatabase.prototype.transaction = transaction;
					throw new DOMException('PRIVATE-RESTORE-STORAGE-DIAGNOSTIC', failureName);
				}
				return transaction.call(this, stores, mode, options);
			};
		}, failure);

		await restore.click();
		await expect(history.getByRole('alert')).toHaveText(
			'Office could not restore this version. Try Restore again.',
		);
		await expect(restore).toBeFocused();
		await expect(editable).toContainText('Current version stays open.');
		await expect(page.getByRole('region', { name: 'Office errors' })).toBeHidden();

		await restore.press('Enter');
		await expect(history).toBeHidden();
		await expect(editable).toContainText('Annual report');
		await expect(editable).not.toContainText('Current version stays open.');
		await expect(page.getByRole('region', { name: 'Office errors' })).toBeHidden();
	});
}

test.describe('version history dialog loading', () => {
	test.use({ serviceWorkers: 'block' });

	test('loads only when requested and clearly reports an unavailable dialog', async ({ page }) => {
		let requests = 0;
		const chunk = '**/suite-assets/version-history-dialog-*.js';
		await page.route(chunk, (route) => {
			requests++;
			return route.abort();
		});
		await openDocument(page, 'docx');
		const openHistory = async () => {
			await page.locator('#actions-more').click();
			await page.getByRole('menuitem', { name: 'Versions', exact: true }).click();
		};
		expect(requests).toBe(0);
		await openHistory();
		const errors = page.getByRole('region', { name: 'Office errors' });
		await expect(errors.getByRole('listitem')).toHaveText(
			'Office could not load Version history. Reload the workspace and try again.',
		);
		expect(requests).toBe(1);
		const history = page.getByRole('dialog', { name: 'Version history' });
		await expect(history).toBeHidden();
		const editable = page.locator('docx-editor .ProseMirror').first();
		await expect(editable).toContainText('Annual report');

		await page.unroute(chunk);
		await page.reload();
		await expect(editable).toContainText('Annual report');
		await openHistory();
		await expect(history).toContainText('No earlier versions yet.');
		await expect(errors).toBeHidden();
	});
});

test('first Version history download works offline after the shell is installed', async ({
	page,
	context,
}) => {
	await openDocument(page, 'docx');
	const editable = page.locator('docx-editor .ProseMirror').first();
	await editable.focus();
	await page.keyboard.press('Control+End');
	await page.keyboard.type(' Later local changes.');
	await page.keyboard.press('Control+s');
	await expect(page.locator('footer.statusbar #status')).toHaveText('Saved to this device');
	await page.waitForFunction(() => !!navigator.serviceWorker.controller, undefined, {
		timeout: 20_000,
	});

	await whileOffline(context, async () => {
		const loaded = page.waitForResponse('**/suite-assets/version-history-dialog-*.js');
		await page.locator('#actions-more').click();
		await page.getByRole('menuitem', { name: 'Versions', exact: true }).click();
		const history = page.getByRole('dialog', { name: 'Version history' });
		const [file] = await Promise.all([
			page.waitForEvent('download'),
			history.getByRole('button', { name: 'Download', exact: true }).click(),
		]);
		expect((await loaded).fromServiceWorker()).toBe(true);
		const zip = await JSZip.loadAsync(await readFile(await file.path()));
		const xml = await zip.file('word/document.xml')?.async('string');
		expect(xml).toContain('Annual report');
		expect(xml).not.toContain('Later local changes.');
		await expect(history.getByRole('alert')).toBeEmpty();
	});
});

test('first download and rename work offline with unsaved edits', async ({ page, context }) => {
	await openDocument(page, 'docx');
	const editable = page.locator('docx-editor .ProseMirror').first();
	await page.waitForFunction(() => !!navigator.serviceWorker.controller, undefined, {
		timeout: 20_000,
	});
	await editable.focus();
	await page.keyboard.press('Control+End');
	await page.keyboard.type(' Written offline.');

	await whileOffline(context, async () => {
		await page.locator('#actions-more').click();
		const [file] = await Promise.all([
			page.waitForEvent('download'),
			page.getByRole('menuitem', { name: 'Download', exact: true }).click(),
		]);
		const zip = await JSZip.loadAsync(await readFile(await file.path()));
		expect(await zip.file('word/document.xml')?.async('string')).toContain('Written offline.');

		await page.locator('#actions-more').click();
		await page.getByRole('menuitem', { name: 'Rename', exact: true }).click();
		const name = page.getByRole('textbox', { name: 'File name' });
		await name.fill('Offline report.docx');
		await name.press('Enter');
		await expect(page.locator('#tabs [role=tab]')).toContainText(['Offline report.docx']);
		await expect(page.getByRole('region', { name: 'Office errors' })).toBeHidden();
	});
});

for (const [kind, type] of [
	['xlsx', 'Workbook'],
	['pptx', 'Presentation'],
	['vsdx', 'Drawing'],
] as const) {
	test(`a new ${type} can be saved and downloaded offline before it was ever saved`, async ({
		page,
		context,
	}) => {
		await openHome(page);
		await page.locator(`[data-create="${kind}"]`).first().click();
		await page.waitForURL(/#\/file\//u);
		await expect(page.locator('footer.statusbar #status')).toHaveText(/Ready|Saved/u);
		await page.waitForFunction(() => !!navigator.serviceWorker.controller, undefined, {
			timeout: 20_000,
		});
		await settle(page);
		await whileOffline(context, async () => {
			await page.locator('#actions-more').click();
			await page.getByRole('menuitem', { name: 'Save', exact: true }).click();
			await page.locator('#actions-more').click();
			const [file] = await Promise.all([
				page.waitForEvent('download'),
				page.getByRole('menuitem', { name: 'Download', exact: true }).click(),
			]);
			expect(file.suggestedFilename()).toMatch(new RegExp(`\\.${kind}$`, 'u'));
			await expect(page.getByRole('region', { name: 'Office errors' })).toBeHidden();
		});
	});
}

for (const order of ['first', 'last']) {
	test('a rejected file does not hide a valid file: ' + order, async ({ page }, testInfo) => {
		await openHome(page);
		const workbook = await excelWorkbook();
		const workbookPath = testInfo.outputPath(workbook.name);
		const oversizePath = testInfo.outputPath('Oversize.docx');
		const oversized = await open(oversizePath, 'w');
		try {
			await oversized.truncate(32 * 1024 * 1024 + 1);
		} finally {
			await oversized.close();
		}
		await writeFile(workbookPath, workbook.buffer);
		await page
			.locator('#file-input')
			.setInputFiles(
				order === 'first' ? [oversizePath, workbookPath] : [workbookPath, oversizePath],
			);

		const errors = page.getByRole('region', { name: 'Office errors' });
		await expect(errors.getByRole('listitem')).toHaveText('Choose a file smaller than 32 MB.');
		await expect(page.locator('xlsx-editor')).toBeVisible();
		await expect(page.getByRole('tab', { name: /Accessible sales.xlsx/u })).toBeVisible();
		await expect(page.getByRole('tab', { name: /Oversize.docx/u })).toHaveCount(0);
		await page.locator('#tabs').getByRole('tab', { name: 'Home', exact: true }).click();
		await expect(page.locator('button.file-name').filter({ hasText: workbook.name })).toBeVisible();
		await expect(errors.getByRole('listitem')).toHaveCount(1);
	});
}
test('Home lets users cancel a legacy Word copy without hiding the next valid import', async ({
	page,
}) => {
	const legacy = await readFile(
		new URL(
			'../../src/core/docx/load/__fixtures__/legacy-doc/structure-table-simple.doc',
			import.meta.url,
		),
	);
	const workbook = await excelWorkbook();
	await openHome(page);
	await page
		.locator('#file-input')
		.setInputFiles([
			{ name: 'Legacy report.DOC', mimeType: 'application/msword', buffer: legacy },
			workbook,
		]);
	const dialog = page.getByRole('dialog', { name: 'Convert Word file' });
	await expect(dialog).toContainText('Legacy report.docx');
	await expect(dialog).toContainText('Revision marks');
	await expect(page.locator('docx-editor')).toHaveCount(0);
	await dialog.getByRole('button', { name: 'Cancel' }).click();
	await expect(page.locator('xlsx-editor')).toBeVisible();
	await expect(page.getByRole('region', { name: 'Office errors' })).toBeHidden();
	await expect(page.getByRole('tab', { name: /Legacy report/u })).toHaveCount(0);
	await page.locator('#tabs').getByRole('tab', { name: 'Home', exact: true }).click();
	await expect(page.locator('button.file-name').filter({ hasText: workbook.name })).toBeVisible();
	await expect(page.locator('button.file-name').filter({ hasText: 'Legacy report' })).toHaveCount(
		0,
	);
});

test('Home explains a malformed legacy Word file and continues importing valid files', async ({
	page,
}) => {
	const workbook = await excelWorkbook();
	await openHome(page);
	await page
		.locator('#file-input')
		.setInputFiles([
			{ name: 'Broken.doc', mimeType: 'application/msword', buffer: Buffer.from('Private data') },
			workbook,
		]);
	const errors = page.getByRole('region', { name: 'Office errors' });
	await expect(errors.getByRole('listitem')).toHaveText(
		'Office could not convert this DOC file. Check its format and keep the original.',
	);
	await expect(page.locator('xlsx-editor')).toBeVisible();
	await expect(page.getByRole('tab', { name: /Broken/u })).toHaveCount(0);
	await page.locator('#tabs').getByRole('tab', { name: 'Home', exact: true }).click();
	await expect(page.locator('button.file-name').filter({ hasText: workbook.name })).toBeVisible();
	await expect(page.locator('button.file-name').filter({ hasText: 'Broken' })).toHaveCount(0);
});

test('Home identifies an unsupported file dropped before claiming a storage failure', async ({
	page,
}) => {
	await openHome(page);
	const files = await page.evaluateHandle(() => {
		const transfer = new DataTransfer();
		transfer.items.add(new File(['plain text'], 'Read me.txt', { type: 'text/plain' }));
		return transfer;
	});
	await page.locator('body').dispatchEvent('drop', { dataTransfer: files });
	await expect(
		page.getByRole('region', { name: 'Office errors' }).getByRole('listitem'),
	).toHaveText('Choose a Word, Excel, PowerPoint or Visio document.');
	await expect(page.locator('button.file-name').filter({ hasText: 'Read me.txt' })).toHaveCount(0);
});

test('Home still asks before importing a converted legacy Excel copy', async ({ page }) => {
	const legacy = await readFile(new URL('../xlsx/support/legacy-97.xls', import.meta.url));
	await openHome(page);
	await page.locator('#file-input').setInputFiles({
		name: 'Legacy workbook.xls',
		mimeType: 'application/vnd.ms-excel',
		buffer: legacy,
	});
	const dialog = page.getByRole('dialog', { name: 'Convert Excel file' });
	await expect(dialog).toBeVisible();
	await expect(page.locator('xlsx-editor')).toHaveCount(0);
	await dialog.getByRole('button', { name: 'Import converted copy' }).click();
	await expect(page.locator('xlsx-editor')).toBeVisible();
	await expect(page.getByRole('tab', { name: 'Legacy workbook.xlsx' })).toBeVisible();
	await expect(page.getByRole('region', { name: 'Office errors' })).toBeHidden();
});

test('an editor startup failure leaves the previous document usable and allows retry from Home', async ({
	page,
}) => {
	await openDocument(page, 'docx');
	const originalTab = page.getByRole('tab', { name: /Accessible report/u });
	const originalRoute = new URL(page.url()).hash;
	const workbook = await excelWorkbook();
	await page.evaluate(() => {
		const append = Element.prototype.append;
		Element.prototype.append = function (...nodes) {
			if (
				this.id === 'editors' &&
				nodes.some(
					(node) => node instanceof HTMLElement && node.classList.contains('document-host'),
				)
			) {
				Element.prototype.append = append;
				throw new Error('Private document contents from the failing editor.');
			}
			append.apply(this, nodes);
		};
	});
	await page.locator('#file-input').setInputFiles(workbook);
	const errors = page.getByRole('region', { name: 'Office errors' });
	await expect(errors.getByRole('listitem')).toHaveText(
		'The editor could not open this document. Open it again from Home, or reload OOXML Office and retry.',
	);
	await expect(page.locator('docx-editor')).toBeVisible();
	await expect(originalTab).toHaveAttribute('aria-selected', 'true');
	expect(new URL(page.url()).hash).toBe(originalRoute);
	await expect(page.getByRole('tab', { name: /Accessible sales.xlsx/u })).toHaveCount(0);

	await page.locator('#tabs').getByRole('tab', { name: 'Home', exact: true }).click();
	await page.locator('button.file-name').filter({ hasText: workbook.name }).click();
	await expect(page.locator('xlsx-editor')).toBeVisible();
	await expect(page.getByRole('tab', { name: /Accessible sales.xlsx/u })).toHaveAttribute(
		'aria-selected',
		'true',
	);
});

test('an interrupted workspace file read is visible and the same file can be reopened', async ({
	page,
}) => {
	await openDocument(page, 'docx');
	const tab = page.getByRole('tab', { name: /Accessible report\.docx/u });
	await page.getByRole('button', { name: 'Close Accessible report.docx', exact: true }).click();
	const file = page.locator('button.file-name').filter({ hasText: 'Accessible report.docx' });
	await expect(file).toBeVisible();
	await page.evaluate(() => {
		const get = IDBObjectStore.prototype.get;
		IDBObjectStore.prototype.get = function (key) {
			if (this.name !== 'documents' || this.transaction.mode !== 'readonly')
				return get.call(this, key);
			IDBObjectStore.prototype.get = get;
			const request = get.call(this, key);
			this.transaction.abort();
			return request;
		};
	});

	await file.click();
	const errors = page.getByRole('region', { name: 'Office errors' });
	await expect(errors.getByRole('listitem')).toHaveText(
		'Office could not read the saved file. Try opening it again from Home.',
	);
	await expect(file).toBeVisible();
	await expect(tab).toHaveCount(0);
	await errors.getByRole('button', { name: 'Dismiss errors' }).click();

	await file.click();
	await expect(page.locator('docx-editor')).toBeVisible();
	await expect(tab).toHaveAttribute('aria-selected', 'true');
	await expect(errors).toBeHidden();
});

test('a file removed after a connected-folder search tells the user how to refresh', async ({
	page,
}) => {
	await openHome(page);
	const workbook = await excelWorkbook();
	await page.evaluate(
		async ({ name, bytes }) => {
			const root = await navigator.storage.getDirectory();
			const folder = await root.getDirectoryHandle('Test connected folder', { create: true });
			const file = await folder.getFileHandle(name, { create: true });
			const writer = await file.createWritable();
			await writer.write(Uint8Array.from(bytes));
			await writer.close();
			Object.defineProperty(window, 'showDirectoryPicker', { value: async () => folder });
		},
		{ name: workbook.name, bytes: Array.from(workbook.buffer) },
	);

	const storage = page.locator('#storage-menu');
	await page.locator('#storage-toggle').click();
	await storage.locator('[data-connect-folder]').click();
	await expect(storage.getByRole('button', { name: 'Refresh folder search' })).toBeVisible();
	await page.keyboard.press('Escape');
	const diskResults = page.locator('#disk-search');
	const file = diskResults.getByRole('button', { name: /Accessible sales\.xlsx/u }).first();
	await expect(file).toBeVisible();
	await page.evaluate(async (name) => {
		const root = await navigator.storage.getDirectory();
		const folder = await root.getDirectoryHandle('Test connected folder');
		await folder.removeEntry(name);
	}, workbook.name);
	await file.click();

	const errors = page.getByRole('region', { name: 'Office errors' });
	await expect(errors.getByRole('listitem')).toHaveText(
		'This file is no longer in the connected folder. Refresh folder search and try again.',
	);
	await expect(page.locator('xlsx-editor')).toHaveCount(0);
	await expect(errors.getByRole('listitem')).toHaveCount(1);
	await page.locator('#storage-toggle').click();
	await storage.getByRole('button', { name: 'Refresh folder search' }).click();
	await page.keyboard.press('Escape');
	await expect(diskResults).toContainText('0 matches');
	await expect(file).toHaveCount(0);
});

for (const interruption of ['getFile', 'arrayBuffer'] as const) {
	test(`a connected-file ${interruption} interruption reports a retryable read error`, async ({
		page,
	}) => {
		await openHome(page);
		const workbook = await excelWorkbook();
		await page.evaluate(
			async ({ name, bytes, interruption }) => {
				const root = await navigator.storage.getDirectory();
				const folder = await root.getDirectoryHandle('Retryable connected folder', {
					create: true,
				});
				const handle = await folder.getFileHandle(name, { create: true });
				const writer = await handle.createWritable();
				await writer.write(Uint8Array.from(bytes));
				await writer.close();
				Object.defineProperty(window, 'showDirectoryPicker', { value: async () => folder });
				function interrupted() {
					throw new DOMException('Private diagnostic: retryable connected file', 'AbortError');
				}
				if (interruption === 'getFile') {
					const getFile = FileSystemFileHandle.prototype.getFile;
					FileSystemFileHandle.prototype.getFile = async function () {
						if (this.name === name) {
							FileSystemFileHandle.prototype.getFile = getFile;
							interrupted();
						}
						return getFile.call(this);
					};
				} else {
					const read = Blob.prototype.arrayBuffer;
					Blob.prototype.arrayBuffer = async function () {
						if (this instanceof File && this.name === name) {
							Blob.prototype.arrayBuffer = read;
							interrupted();
						}
						return read.call(this);
					};
				}
			},
			{ name: workbook.name, bytes: Array.from(workbook.buffer), interruption },
		);
		const storage = page.locator('#storage-menu');
		await page.locator('#storage-toggle').click();
		await storage.getByRole('button', { name: 'Connect folder…' }).click();
		await expect(storage.getByText('Retryable connected folder', { exact: true })).toBeVisible();
		await page.keyboard.press('Escape');

		const file = page.locator('#disk-search [data-disk-open]').filter({ hasText: workbook.name });
		await file.click();
		const errors = page.getByRole('region', { name: 'Office errors' });
		await expect(errors.getByRole('listitem')).toHaveText(
			'The file read was interrupted. Select the file again to retry.',
		);
		await expect(page.locator('xlsx-editor')).toHaveCount(0);
		await expect(file).toBeEnabled();
		await file.click();
		await expect(page.locator('xlsx-editor')).toBeVisible();
		await expect(page.getByRole('tab', { name: /Accessible sales\.xlsx/u })).toHaveAttribute(
			'aria-selected',
			'true',
		);
		await expect(errors.getByRole('listitem')).toHaveCount(1);
	});
}

for (const phase of ['lookup', 'create'] as const) {
	test(`connected-folder workspace ${phase} failure allows retry without a duplicate`, async ({
		page,
	}) => {
		await openHome(page);
		const workbook = await excelWorkbook();
		await page.evaluate(
			async ({ name, bytes }) => {
				const root = await navigator.storage.getDirectory();
				const folder = await root.getDirectoryHandle('Team reports', { create: true });
				const handle = await folder.getFileHandle(name, { create: true });
				const writer = await handle.createWritable();
				await writer.write(Uint8Array.from(bytes));
				await writer.close();
				Object.defineProperty(window, 'showDirectoryPicker', { value: async () => folder });
			},
			{ name: workbook.name, bytes: Array.from(workbook.buffer) },
		);
		await page.locator('#storage-toggle').click();
		const menu = page.locator('#storage-menu');
		await menu.getByRole('button', { name: 'Connect folder…' }).click();
		await expect(menu.getByText('Team reports', { exact: true })).toBeVisible();
		await page.keyboard.press('Escape');
		const file = page.locator('#disk-search [data-disk-open]').filter({ hasText: workbook.name });
		await expect(file).toBeVisible();
		await page.evaluate((phase) => {
			const transaction = IDBDatabase.prototype.transaction;
			IDBDatabase.prototype.transaction = function (stores, mode, options) {
				const tx = transaction.call(this, stores, mode, options);
				const match =
					phase === 'lookup'
						? stores === 'sources' && mode === 'readonly'
						: Array.isArray(stores) && stores.includes('documents') && mode === 'readwrite';
				if (match) {
					IDBDatabase.prototype.transaction = transaction;
					queueMicrotask(() => tx.abort());
				}
				return tx;
			};
		}, phase);
		await file.click();
		const errors = page.getByRole('region', { name: 'Office errors' });
		await expect(errors.getByRole('listitem')).toHaveText(
			phase === 'lookup'
				? 'Could not look up the workspace copy. Select the file again to retry.'
				: 'Could not save a workspace copy. Select the file again to retry.',
		);
		await expect(page.locator('xlsx-editor')).toHaveCount(0);
		await errors.getByRole('button', { name: 'Dismiss errors' }).click();
		await file.click();
		await expect(page.locator('xlsx-editor')).toBeVisible();
		const tab = page.getByRole('tab', { name: /Accessible sales\.xlsx/u });
		const id = await tab.getAttribute('data-open');
		expect(id).toBeTruthy();
		await tab.click({ button: 'middle' });
		await expect(tab).toHaveCount(0);
		await expect(
			page.getByRole('button', { name: 'File actions: Accessible sales.xlsx' }),
		).toHaveCount(1);
		await file.click();
		await expect(tab).toHaveAttribute('data-open', id!);
		await expect(errors).toBeHidden();
	});
}

test('a temporary failure loading connected folders can be retried without reloading Office', async ({
	page,
}) => {
	await openHome(page);
	const file = await excelWorkbook();
	await page.evaluate(
		async ({ name, bytes }) => {
			const root = await navigator.storage.getDirectory();
			const folder = await root.getDirectoryHandle('Saved folder', { create: true });
			const handle = await folder.getFileHandle(name, { create: true });
			const writer = await handle.createWritable();
			await writer.write(Uint8Array.from(bytes));
			await writer.close();
			Object.defineProperty(window, 'showDirectoryPicker', { value: async () => folder });
		},
		{ name: file.name, bytes: Array.from(file.buffer) },
	);
	const storage = page.locator('#storage-menu');
	await page.locator('#storage-toggle').click();
	await storage.getByRole('button', { name: 'Connect folder…' }).click();
	await expect(storage.getByText('Saved folder', { exact: true })).toBeVisible();

	await page.addInitScript(() => {
		const open = IDBFactory.prototype.open;
		let failures = 0;
		IDBFactory.prototype.open = function (name, version) {
			if (name === 'ooxml-suite-documents-locations') {
				if (++failures === 2) IDBFactory.prototype.open = open;
				throw new DOMException('Private saved folder diagnostic', 'AbortError');
			}
			return version === undefined ? open.call(this, name) : open.call(this, name, version);
		};
	});
	await page.reload();

	const errors = page.getByRole('region', { name: 'Office errors' });
	await expect(errors.getByRole('listitem')).toHaveText(
		'Could not load saved folders. Refresh folder search to try again.',
	);
	await page.locator('#storage-toggle').click();
	const refresh = storage.getByRole('button', { name: 'Refresh folder search' });
	await refresh.click();
	await expect(storage.getByRole('alert')).toHaveText(
		'Could not load saved folders. Refresh folder search to try again.',
	);
	await refresh.click();
	await expect(storage.getByText('Saved folder', { exact: true })).toBeVisible();
	await expect(refresh).toBeFocused();
	await page.keyboard.press('Escape');
	const result = page
		.locator('#disk-search')
		.getByRole('button', { name: /^Accessible sales\.xlsx/u });
	await expect(result).toBeVisible();
	await result.click();
	await expect(page.locator('xlsx-editor')).toBeVisible();
	await expect(errors.getByRole('listitem')).toHaveCount(1);
});

for (const failure of ['put', 'transaction'] as const) {
	test(`a folder reconnect keeps the old search after a replacement ${failure} failure`, async ({
		page,
	}) => {
		await page.addInitScript(() => {
			Object.defineProperty(window, '__TAURI_INTERNALS__', {
				value: {
					async invoke(command: string, args: { root: string }) {
						if (command === 'disk_choose_folder') {
							const used = sessionStorage.getItem('test-original-folder-selected');
							sessionStorage.setItem('test-original-folder-selected', '1');
							return used ? 'D:/Synthetic/Replacement' : 'C:/Synthetic/Original';
						}
						if (command === 'disk_scan') {
							const name = args.root.endsWith('/Original') ? 'Old sheet.xlsx' : 'New sheet.xlsx';
							return { files: [{ name, path: name }] };
						}
						throw new Error('Unexpected desktop command in the folder fixture.');
					},
				},
			});
		});
		await openHome(page);
		const storage = page.locator('#storage-menu');
		const toggle = page.locator('#storage-toggle');
		await toggle.click();
		await storage.getByRole('button', { name: 'Connect folder…' }).click();
		await expect(storage.getByText('Original', { exact: true })).toBeVisible();
		await page.evaluate((mode) => {
			const put = IDBObjectStore.prototype.put;
			IDBObjectStore.prototype.put = function (value, key) {
				if (this.name !== 'folders' || value.name !== 'Replacement')
					return key === undefined ? put.call(this, value) : put.call(this, value, key);
				IDBObjectStore.prototype.put = put;
				if (mode === 'put')
					throw new DOMException('Private quota diagnostic', 'QuotaExceededError');
				const request = key === undefined ? put.call(this, value) : put.call(this, value, key);
				request.addEventListener('success', () => request.transaction?.abort(), { once: true });
				return request;
			};
		}, failure);
		await storage.getByRole('button', { name: 'Reconnect' }).click();
		await expect(storage.getByRole('alert')).toHaveText(
			'Could not save the folder connection. Your previous connection is unchanged. Try reconnecting again.',
		);
		await expect(storage.getByText('Original', { exact: true })).toBeVisible();
		await expect(storage.getByText('Replacement', { exact: true })).toHaveCount(0);

		await page.reload();
		const search = page.locator('#disk-search');
		await expect(search.getByRole('button', { name: /^Old sheet\.xlsx/u })).toBeVisible();
		await toggle.click();
		await expect(storage.getByText('Original', { exact: true })).toBeVisible();
		await storage.getByRole('button', { name: 'Reconnect' }).click();
		await expect(storage.getByText('Replacement', { exact: true })).toBeVisible();
		await expect(storage.getByText('Original', { exact: true })).toHaveCount(0);
		await expect(storage.getByRole('alert')).toBeEmpty();
		await page.keyboard.press('Escape');
		await expect(search.getByRole('button', { name: /^New sheet\.xlsx/u })).toBeVisible();
		await expect(search.getByRole('button', { name: /^Old sheet\.xlsx/u })).toHaveCount(0);
	});
}

for (const method of ['getAll', 'put'] as const) {
	test(`an aborted saved-folder ${method} after selection is visible and retryable`, async ({
		page,
	}) => {
		await openHome(page);
		await page.evaluate(async () => {
			const root = await navigator.storage.getDirectory();
			const folder = await root.getDirectoryHandle('Selected folder', { create: true });
			Object.defineProperty(window, 'showDirectoryPicker', { value: async () => folder });
		});
		const storage = page.locator('#storage-menu');
		await page.locator('#storage-toggle').click();
		await expect(storage.getByText('No folders connected.', { exact: true })).toBeVisible();
		await page.evaluate((operation) => {
			if (operation === 'getAll') {
				const get = IDBObjectStore.prototype.getAll;
				IDBObjectStore.prototype.getAll = function (...args) {
					if (this.name !== 'folders') return get.apply(this, args);
					IDBObjectStore.prototype.getAll = get;
					throw new DOMException('PRIVATE-FOLDER-LOOKUP', 'AbortError');
				};
			} else {
				const put = IDBObjectStore.prototype.put;
				IDBObjectStore.prototype.put = function (...args) {
					if (this.name !== 'folders') return put.apply(this, args);
					IDBObjectStore.prototype.put = put;
					throw new DOMException('PRIVATE-FOLDER-WRITE', 'AbortError');
				};
			}
		}, method);
		const connect = storage.locator('[data-connect-folder]');
		const message = storage.getByRole('alert');
		await connect.click();
		await expect(message).toHaveText('Could not save the folder connection. Try connecting again.');
		await expect(storage.getByText('No folders connected.', { exact: true })).toBeVisible();
		await connect.click();
		await expect(storage.getByText('Selected folder', { exact: true })).toBeVisible();
		await expect(message).toBeEmpty();
		await page.reload();
		await page.locator('#storage-toggle').click();
		await expect(storage.getByText('Selected folder', { exact: true })).toBeVisible();
	});
}

test('an aborted folder disconnect retains the connection and allows retry', async ({ page }) => {
	await openHome(page);
	const workbook = await excelWorkbook();
	await page.evaluate(
		async ({ name, bytes }) => {
			const root = await navigator.storage.getDirectory();
			const folder = await root.getDirectoryHandle('Searchable folder', { create: true });
			const handle = await folder.getFileHandle(name, { create: true });
			const writer = await handle.createWritable();
			await writer.write(Uint8Array.from(bytes));
			await writer.close();
			Object.defineProperty(window, 'showDirectoryPicker', { value: async () => folder });
		},
		{ name: workbook.name, bytes: Array.from(workbook.buffer) },
	);
	const storage = page.locator('#storage-menu');
	const toggle = page.locator('#storage-toggle');
	const search = page.locator('#disk-search');
	const file = search.getByRole('button', { name: /^Accessible sales\.xlsx/u });
	await toggle.click();
	await storage.locator('[data-connect-folder]').click();
	await expect(storage.getByText('Searchable folder', { exact: true })).toBeVisible();
	await page.keyboard.press('Escape');
	await expect(file).toBeVisible();

	await page.evaluate(() => {
		const remove = IDBObjectStore.prototype.delete;
		IDBObjectStore.prototype.delete = function (key) {
			if (this.name !== 'folders') return remove.call(this, key);
			IDBObjectStore.prototype.delete = remove;
			throw new DOMException('PRIVATE-FOLDER-DISCONNECT', 'AbortError');
		};
	});
	await toggle.click();
	const disconnect = storage.getByRole('button', { name: 'Disconnect', exact: true });
	await disconnect.click();
	await expect(storage.getByRole('alert')).toHaveText(
		'Could not disconnect the folder. It is still connected. Try disconnecting again.',
	);
	await expect(storage.getByText('Searchable folder', { exact: true })).toBeVisible();
	await expect(disconnect).toBeFocused();
	await page.keyboard.press('Escape');
	await expect(file).toBeVisible();

	await toggle.click();
	await disconnect.click();
	await expect(storage.getByText('No folders connected.', { exact: true })).toBeVisible();
	await expect(storage.getByRole('alert')).toBeEmpty();
	await page.keyboard.press('Escape');
	await expect(file).toHaveCount(0);
	await page.reload();
	await toggle.click();
	await expect(storage.getByText('No folders connected.', { exact: true })).toBeVisible();
});
test('canceling the connected-folder picker does not report an error', async ({ page }) => {
	await openHome(page);
	await page.evaluate(() => {
		Object.defineProperty(window, 'showDirectoryPicker', {
			value: async () => {
				throw new DOMException('Picker canceled', 'AbortError');
			},
		});
	});
	const storage = page.locator('#storage-menu');
	await page.locator('#storage-toggle').click();
	await storage.getByRole('button', { name: 'Connect folder…' }).click();
	await expect(storage.getByText('No folders connected.')).toBeVisible();
	await expect(storage.getByRole('alert')).toBeEmpty();
	await expect(page.getByRole('region', { name: 'Office errors' })).toBeHidden();
});

for (const source of ['menu', 'keyboard']) {
	test(`saving with the ${source} remains retryable when the previous version cannot be read`, async ({
		page,
	}) => {
		await openDocument(page, 'docx');
		const editable = page.locator('docx-editor .ProseMirror').first();
		await editable.focus();
		await page.keyboard.press('Control+End');
		await page.keyboard.type(' Unsaved version check.');

		// Fail only the previous document read, not the actual write transaction.
		await page.evaluate(() => {
			const get = IDBObjectStore.prototype.get;
			IDBObjectStore.prototype.get = function (key) {
				if (this.name === 'documents' && this.transaction.mode === 'readonly') {
					IDBObjectStore.prototype.get = get;
					throw new DOMException('Simulated local storage read failure', 'UnknownError');
				}
				return get.call(this, key);
			};
		});
		const save = async () => {
			if (source === 'keyboard') {
				await editable.focus();
				await page.locator('#save').evaluate((button) => {
					button.addEventListener(
						'click',
						() => {
							button.setAttribute('data-shell-save-clicked', '');
						},
						{ once: true },
					);
				});
				await page.keyboard.press('ControlOrMeta+s');
				await expect(page.locator('#save')).not.toHaveAttribute('data-shell-save-clicked');
			} else {
				await page.locator('#actions-more').click();
				await page.getByRole('menuitem', { name: 'Save', exact: true }).click();
			}
		};
		await save();

		const errors = page.getByRole('region', { name: 'Office errors' });
		await expect(errors.getByRole('listitem')).toHaveText(
			'Office could not keep the previous version. Your edits are still open. Try saving again.',
		);
		await expect(editable).toContainText('Unsaved version check.');
		const tab = page.getByRole('tab', { name: /Accessible report.docx/u });
		await expect(tab).toContainText('•');

		await errors.getByRole('button', { name: 'Dismiss errors' }).click();
		if (source === 'keyboard') {
			await tab.focus();
			await page.keyboard.press('ControlOrMeta+s');
		} else await save();
		await expect(tab).not.toContainText('•');
		await expect(errors).toBeHidden();

		await page.locator('#actions-more').click();
		await page.getByRole('menuitem', { name: 'Versions', exact: true }).click();
		const history = page.locator('dialog#dialog');
		await expect(history.getByRole('button', { name: 'Restore', exact: true })).toHaveCount(1);
		await history.getByRole('button', { name: 'Restore', exact: true }).click();
		await expect(history).toBeHidden();
		await expect(editable).not.toContainText('Unsaved version check.');
	});
}

test('Version history can be reopened after the local history database fails to open', async ({
	page,
}) => {
	await openDocument(page, 'docx');
	await page.evaluate(() => {
		const open = IDBFactory.prototype.open;
		IDBFactory.prototype.open = function (name, version) {
			if (name === 'ooxml-suite-versions') {
				IDBFactory.prototype.open = open;
				throw new DOMException('PRIVATE-HISTORY-DATABASE-DETAIL', 'UnknownError');
			}
			return open.call(this, name, version);
		};
	});
	const openHistory = async () => {
		await page.locator('#actions-more').click();
		await page.getByRole('menuitem', { name: 'Versions', exact: true }).click();
	};
	await openHistory();
	const errors = page.getByRole('region', { name: 'Office errors' });
	await expect(errors.getByRole('listitem')).toHaveCount(1);
	const failure = await errors.getByRole('listitem').textContent();
	await errors.getByRole('button', { name: 'Dismiss errors' }).click();
	await openHistory();
	const history = page.locator('dialog#dialog');
	await expect(history).toContainText('No earlier versions yet.');
	await expect(errors).toBeHidden();
	expect(failure).toBe(
		'Office could not open version history on this device. Open Version history again to retry.',
	);
});

for (const errorName of ['AbortError', 'UnknownError']) {
	test(`Version history explains an interrupted workspace document read (${errorName}) and allows retry`, async ({
		page,
	}) => {
		await openDocument(page, 'docx');
		await expect(page.locator('html[data-boot]')).toHaveCount(0);
		await page.evaluate((name) => {
			const get = IDBObjectStore.prototype.get;
			IDBObjectStore.prototype.get = function (key) {
				if (this.name !== 'documents' || this.transaction.mode !== 'readonly')
					return get.call(this, key);
				IDBObjectStore.prototype.get = get;
				if (name === 'AbortError') {
					const request = get.call(this, key);
					this.transaction.abort();
					return request;
				}
				throw new DOMException('PRIVATE-HISTORY-DOCUMENT-DETAIL', name);
			};
		}, errorName);
		const openHistory = async () => {
			await page.locator('#actions-more').click();
			await page.getByRole('menuitem', { name: 'Versions', exact: true }).click();
		};
		await openHistory();
		const errors = page.getByRole('region', { name: 'Office errors' });
		await expect(errors.getByRole('listitem')).toHaveText(
			'Office could not open version history on this device. Open Version history again to retry.',
		);
		await expect(errors).not.toContainText('PRIVATE-HISTORY-DOCUMENT-DETAIL');
		const history = page.locator('dialog#dialog');
		await expect(history).toBeHidden();
		await expect(page.locator('docx-editor')).toBeVisible();
		await errors.getByRole('button', { name: 'Dismiss errors' }).click();
		await openHistory();
		await expect(history).toContainText('No earlier versions yet.');
		await expect(errors).toBeHidden();
	});
}

for (const errorName of ['AbortError', 'UnknownError']) {
	test(`Home explains a closed file's failed download read (${errorName}) and retries once`, async ({
		page,
	}) => {
		const original = await wordDocument();
		await openHome(page);
		await page.locator('#file-input').setInputFiles(original);
		await expect(page.locator('#status')).toHaveText(/^(?:Ready|Local|Saved)/u);
		await page.getByRole('button', { name: 'Close Accessible report.docx', exact: true }).click();
		const download = page.getByRole('button', { name: 'Download Accessible report.docx' });
		await expect(download).toBeVisible();
		const downloads: string[] = [];
		page.on('download', (file) => downloads.push(file.suggestedFilename()));
		await page.evaluate((name) => {
			const get = IDBObjectStore.prototype.get;
			IDBObjectStore.prototype.get = function (key) {
				if (this.name !== 'documents' || this.transaction.mode !== 'readonly')
					return get.call(this, key);
				IDBObjectStore.prototype.get = get;
				if (name === 'AbortError') {
					const request = get.call(this, key);
					this.transaction.abort();
					return request;
				}
				throw new DOMException('PRIVATE-STORAGE-DETAIL', name);
			};
		}, errorName);
		const downloadCopy = async () => {
			if (errorName === 'UnknownError') return download.click();
			await page.getByRole('button', { name: 'File actions: Accessible report.docx' }).click();
			await page.getByRole('menuitem', { name: 'Download a copy' }).click();
		};
		await downloadCopy();
		const errors = page.getByRole('region', { name: 'Office errors' });
		await expect(errors.getByRole('listitem')).toHaveText(
			'Office could not read the saved file. Try downloading it again.',
		);
		expect(downloads).toEqual([]);
		await errors.getByRole('button', { name: 'Dismiss errors' }).click();
		const [file] = await Promise.all([page.waitForEvent('download'), downloadCopy()]);
		expect(await readFile(await file.path())).toEqual(original.buffer);
		expect(downloads).toEqual(['Accessible report.docx']);
		await expect(errors).toBeHidden();
	});
}

for (const errorName of ['NotAllowedError', 'AbortError']) {
	test(`the shared Download action explains a failed browser handoff (${errorName}) and allows a retry`, async ({
		page,
	}) => {
		await openDocument(page, 'docx');
		await page.evaluate((name) => {
			const click = HTMLAnchorElement.prototype.click;
			HTMLAnchorElement.prototype.click = function () {
				if (this.download === 'Accessible report.docx') {
					HTMLAnchorElement.prototype.click = click;
					throw new DOMException('PRIVATE-DOWNLOAD-DIAGNOSTIC', name);
				}
				click.call(this);
			};
		}, errorName);
		const downloadCopy = async () => {
			await page.locator('#actions-more').click();
			await page.getByRole('menuitem', { name: 'Download', exact: true }).click();
		};
		await downloadCopy();
		const errors = page.getByRole('region', { name: 'Office errors' });
		await expect(errors.getByRole('listitem')).toHaveText(
			'The browser could not start the download. Try downloading the file again.',
		);
		await expect(page.locator('docx-editor')).toBeVisible();
		await errors.getByRole('button', { name: 'Dismiss errors' }).click();
		const [file] = await Promise.all([page.waitForEvent('download'), downloadCopy()]);
		expect(file.suggestedFilename()).toBe('Accessible report.docx');
		const bytes = await readFile(await file.path());
		expect(bytes.subarray(0, 4)).toEqual(Buffer.from([0x50, 0x4b, 0x03, 0x04]));
		await expect(errors).toBeHidden();
	});
}

for (const errorName of ['AbortError', 'UnknownError']) {
	test(`Share explains an interrupted local document read (${errorName}) and can reopen the chooser`, async ({
		page,
	}) => {
		await openHome(page);
		await expect(page.locator('html[data-boot]')).toHaveCount(0);
		await page.locator('#create-row [data-create="docx"]').click();
		const tab = page.getByRole('tab', { name: /Document 1\.docx/u });
		await expect(tab).toBeVisible();
		await expect(page.locator('#status')).toHaveText(/^(?:Ready|Local|Saved)/u);
		const share = page.locator('docx-editor').getByRole('button', { name: 'Share', exact: true });
		await expect(share).toBeEnabled();
		await page.evaluate((name) => {
			const get = IDBObjectStore.prototype.get;
			IDBObjectStore.prototype.get = function (key) {
				if (this.name !== 'documents' || this.transaction.mode !== 'readonly')
					return get.call(this, key);
				IDBObjectStore.prototype.get = get;
				if (name === 'AbortError') {
					const request = get.call(this, key);
					this.transaction.abort();
					return request;
				}
				throw new DOMException('PRIVATE-SHARE-DOCUMENT-DETAIL', name);
			};
		}, errorName);

		const errors = page.getByRole('region', { name: 'Office errors' });
		const chooser = page.getByRole('dialog', { name: 'Share Document 1.docx', exact: true });
		await share.click();
		await expect(errors.getByRole('listitem')).toHaveText(
			'Office could not read the saved file for sharing. Select Share to try again.',
		);
		await expect(errors).not.toContainText('PRIVATE-SHARE-DOCUMENT-DETAIL');
		await expect(chooser).toBeHidden();
		await expect(tab).toBeVisible();
		await errors.getByRole('button', { name: 'Dismiss errors' }).click();
		await share.click();
		await expect(chooser).toContainText('Share a link to this file in a local Teams channel.');
		await chooser.getByRole('button', { name: 'Close dialog', exact: true }).click();
		await expect(chooser).toBeHidden();
		await expect(tab).toBeVisible();
		await expect(errors).toBeHidden();
	});
}

test('connected file open and share report failures in their dialogs and keep retry usable', async ({
	page,
}) => {
	const doc = await wordDocument();
	await page.addInitScript(
		({ bytes, name }) => {
			let opens = 0;
			let shares = 0;
			const file = {
				driveId: 'drive',
				itemId: 'document',
				name,
				eTag: '1',
				kind: 'docx',
				access: 'write',
			};
			Object.assign(globalThis, {
				ooxmlOneDriveOptions: {
					merge: false,
					client: {
						async open() {
							if (++opens === 1) throw new Error('provider-private-open-detail');
							return { file, bytes: Uint8Array.from(bytes) };
						},
						async metadata() {
							if (++shares === 2) throw new Error('provider-private-share-detail');
							return { ...file, webUrl: `https://example.invalid/shared/version-${shares}` };
						},
					},
				},
			});
		},
		{ bytes: Array.from(doc.buffer), name: doc.name },
	);
	await openHome(page);
	await page.getByRole('button', { name: 'Open from OneDrive', exact: true }).click();
	await expect(page.getByRole('dialog', { name: 'Open from OneDrive' })).toBeVisible();
	// Its fields are slotted into the dialog, so they are found through the element.
	const openDialog = page.locator('office-ui-cloud-link');
	const reference = openDialog.getByRole('textbox', { name: 'OneDrive sharing link' });
	const link = 'https://example.invalid/files/demo';
	await reference.fill(link);
	const submit = openDialog.getByRole('button', { name: 'Open', exact: true });
	await submit.click();
	await expect(openDialog.getByRole('alert')).toHaveText(
		'OneDrive could not open this file. Check sign-in, the link and your access.',
	);
	await expect(reference).toHaveValue(link);
	await expect(submit).toBeEnabled();
	await submit.click();
	await expect(openDialog).toHaveCount(0);
	await expect(page.locator('docx-editor .ProseMirror').first()).toContainText('Annual report');

	await page.locator('docx-editor').getByRole('button', { name: 'Share', exact: true }).click();
	const shareDialog = page.getByRole('dialog', { name: 'Share in OneDrive' });
	const getLink = shareDialog.getByRole('button', { name: 'Get link', exact: true });
	const output = shareDialog.getByRole('textbox', { name: 'Link', exact: true });
	await getLink.click();
	await expect(output).toHaveValue('https://example.invalid/shared/version-1');
	await expect(shareDialog.getByRole('status')).toContainText('OneDrive link ready.');
	await getLink.click();
	await expect(shareDialog.getByRole('alert')).toHaveText(
		'The OneDrive link could not be created. Check sign-in, sharing permissions and organization policy.',
	);
	await expect(output).toHaveValue('');
	await expect(shareDialog.getByRole('status')).toBeEmpty();
	await expect(getLink).toBeEnabled();
	await getLink.click();
	await expect(output).toHaveValue('https://example.invalid/shared/version-3');
	await expect(shareDialog.getByRole('alert')).toBeEmpty();
	await expect(shareDialog.getByRole('status')).toContainText('OneDrive link ready.');
	await expect(page.getByRole('region', { name: 'Office errors' })).toBeHidden();
});

test('Office reports a denied storage protection request and lets the user retry', async ({
	page,
}) => {
	await page.addInitScript(() => {
		let attempts = 0;
		Object.defineProperties(StorageManager.prototype, {
			estimate: { configurable: true, value: async () => ({ usage: 1000, quota: 1_000_000 }) },
			persisted: { configurable: true, value: async () => attempts === 2 },
			persist: { configurable: true, value: async () => ++attempts === 2 },
		});
	});
	await openHome(page);
	await page.locator('#theme-picker').click();
	const dialog = page.locator('office-ui-options-dialog[open]');
	await dialog.getByText('Privacy', { exact: true }).click();
	const request = dialog.getByRole('button', { name: 'Keep my files when space runs low' });
	const status = dialog.locator('[data-storage-persist-status]');
	await request.click();
	await expect(status).toContainText('The browser did not grant storage protection.');
	await expect(request).toBeEnabled();
	await request.click();
	await expect(status).toContainText('Storage protection is on.');
	await expect(request).toBeHidden();
	await expect(page.getByRole('region', { name: 'Office errors' })).toBeHidden();
});

test('embedded file failures are explained in the open dialog and can be retried', async ({
	page,
}) => {
	const parent = await wordDocument();
	const child = await excelWorkbook();
	const zip = await JSZip.loadAsync(parent.buffer);
	const note = 'Synthetic non-executable embedded bytes.';
	zip.file('word/embeddings/' + child.name, child.buffer);
	zip.file('word/embeddings/Legacy note.bin', note);
	await openHome(page);
	await page.locator('#file-input').setInputFiles({
		...parent,
		buffer: await zip.generateAsync({ type: 'nodebuffer' }),
	});
	await expect(page.locator('docx-editor')).toBeVisible();
	await expect(page.locator('footer.statusbar #status')).toHaveText('Ready');
	await page.locator('#actions-more').click();
	await page.getByRole('menuitem', { name: 'Embedded files', exact: true }).click();

	const dialog = page.getByRole('dialog', { name: 'Embedded documents' });
	const message = dialog.getByRole('alert');
	const legacy = dialog.getByRole('button', { name: /Legacy note/u });
	await page.evaluate(() => {
		const click = HTMLAnchorElement.prototype.click;
		let attempts = 0;
		HTMLAnchorElement.prototype.click = function () {
			if (this.download !== 'Legacy note.bin') return click.call(this);
			if (++attempts === 1) {
				document.body.dataset.embeddedDownloadCanceled = '';
				throw new DOMException('A synthetic cancellation.', 'AbortError');
			}
			HTMLAnchorElement.prototype.click = click;
			throw new Error('Private diagnostic about the embedded download.');
		};
	});
	await legacy.click();
	await expect(page.locator('body')).toHaveAttribute('data-embedded-download-canceled', '');
	await expect(message).toHaveText('Could not download the embedded file. Try again.');
	await expect(page.locator('#workspace-error-panel')).toBeHidden();
	await legacy.click();
	await expect(message).toHaveText('Could not download the embedded file. Try again.');
	await expect(legacy).toBeFocused();
	const [download] = await Promise.all([page.waitForEvent('download'), legacy.click()]);
	expect(download.suggestedFilename()).toBe('Legacy note.bin');
	expect(await readFile(await download.path(), 'utf8')).toBe(note);
	await expect(message).toHaveText('');

	const workbook = dialog.getByRole('button', { name: child.name, exact: true });
	for (const failure of ['AbortError', 'QuotaExceededError']) {
		await page.evaluate((failure) => {
			const transaction = IDBDatabase.prototype.transaction;
			IDBDatabase.prototype.transaction = function (stores, mode, options) {
				if (this.name === 'ooxml-suite-documents' && mode === 'readwrite') {
					IDBDatabase.prototype.transaction = transaction;
					throw new DOMException('Private diagnostic about the embedded copy.', failure);
				}
				return transaction.call(this, stores, mode, options);
			};
		}, failure);
		await workbook.click();
		await expect(message).toHaveText('Could not prepare the embedded file. Try again.');
		await expect(workbook).toBeFocused();
		await expect(dialog).not.toContainText('Private diagnostic');
		await expect(page.locator('#workspace-error-panel')).toBeHidden();
	}
	await workbook.click();
	await expect(dialog).toBeHidden();
	await expect(
		page.locator('xlsx-editor .xg-tx').getByText('Quarter', { exact: true }),
	).toBeVisible();
	await expect(page.getByRole('button', { name: 'Parent document' })).toBeVisible();
	await expect(page.locator('#workspace-error-panel')).toBeHidden();
});

test('a failed Undo removal keeps the same undo available until the file is restored', async ({
	page,
}) => {
	await openDocument(page, 'docx');
	const tab = page.getByRole('tab', { name: /Accessible report\.docx/u });
	await tab.click({ button: 'right' });
	await page.getByRole('menuitem', { name: /^Remove from workspace/u }).click();
	await page
		.getByRole('dialog', { name: 'Remove file' })
		.getByRole('button', { name: 'Remove from workspace', exact: true })
		.click();
	await expect(tab).toHaveCount(0);

	const undo = page.getByRole('button', { name: 'Undo removal', exact: true });
	const errors = page.getByRole('region', { name: 'Office errors' });
	const file = page.locator('#files [data-open]').filter({ hasText: 'Accessible report.docx' });
	for (const failure of ['AbortError', 'QuotaExceededError']) {
		await page.evaluate((failure) => {
			const { transaction } = IDBDatabase.prototype;
			IDBDatabase.prototype.transaction = function (stores, mode, options) {
				if (
					this.name === 'ooxml-suite-documents' &&
					mode === 'readwrite' &&
					Array.isArray(stores) &&
					stores.includes('documents')
				) {
					IDBDatabase.prototype.transaction = transaction;
					throw new DOMException('Private synthetic restore failure', failure);
				}
				return transaction.call(this, stores, mode, options);
			};
		}, failure);
		await undo.press('Enter');
		await expect(errors.getByRole('listitem')).toHaveText(
			'Could not restore the file to this workspace. Try Undo removal again.',
		);
		await expect(undo).toBeFocused();
		await expect(file).toHaveCount(0);
		await expect(page.getByText('Private synthetic restore failure')).toHaveCount(0);
		await errors.getByRole('button', { name: 'Dismiss errors' }).click();
	}

	await undo.press('Enter');
	await expect(undo).toBeHidden();
	await expect(file).toBeVisible();
	await page.reload();
	await expect(file).toHaveCount(1);
	await file.click();
	await expect(page.locator('docx-editor .ProseMirror').first()).toContainText('Annual report');
	await expect(errors).toBeHidden();
});

test('a storage-aborted new document reports the failure and can be created again', async ({
	page,
}) => {
	await openHome(page);
	await page.evaluate(() => {
		const { transaction } = IDBDatabase.prototype;
		IDBDatabase.prototype.transaction = function (stores, mode, options) {
			if (
				this.name === 'ooxml-suite-documents' &&
				mode === 'readwrite' &&
				Array.isArray(stores) &&
				stores.includes('documents')
			) {
				IDBDatabase.prototype.transaction = transaction;
				throw new DOMException('Private synthetic new-document abort', 'AbortError');
			}
			return transaction.call(this, stores, mode, options);
		};
	});
	const create = page.locator('#create-row [data-create="docx"]');
	const errors = page.getByRole('region', { name: 'Office errors' });
	await create.click();
	await expect(errors.getByRole('listitem')).toHaveText(
		'Could not create the new file. Try creating it again.',
	);
	await expect(page.getByText('Private synthetic new-document abort')).toHaveCount(0);
	await expect(page.getByRole('tab', { name: /Document 1\.docx/u })).toHaveCount(0);
	await errors.getByRole('button', { name: 'Dismiss errors' }).click();
	await create.click();
	await expect(page.getByRole('tab', { name: /Document 1\.docx/u })).toBeVisible();
	await expect(errors).toBeHidden();
});

test('a failed name lookup creates nothing and allows the same template to retry', async ({
	page,
}) => {
	await openHome(page);
	await expect(page.locator('html[data-boot]')).toHaveCount(0);
	await page.evaluate(() => {
		const { transaction } = IDBDatabase.prototype;
		IDBDatabase.prototype.transaction = function (stores, mode, options) {
			if (this.name === 'ooxml-suite-documents' && stores === 'info' && !mode) {
				IDBDatabase.prototype.transaction = transaction;
				throw new DOMException('Private name lookup failure', 'AbortError');
			}
			return transaction.call(this, stores, mode, options);
		};
	});
	const starter = page.locator('#featured-templates [data-template-id="project-brief"]');
	await starter.click();
	const errors = page.getByRole('region', { name: 'Office errors' });
	await expect(errors.getByRole('listitem')).toHaveText(
		'Could not create the new file. Try creating it again.',
	);
	await expect(page.locator('#files tr')).toHaveCount(0);
	await errors.getByRole('button', { name: 'Dismiss errors' }).click();
	await starter.click();
	await page.waitForURL(/#\/file\//u);
	await page.locator('#tabs [data-home]').click();
	await expect(page.locator('#files tr')).toHaveCount(1);
	await expect(page.locator('#files')).toContainText('Project brief.docx');
});

test('a new document stays open when the Home list refresh is interrupted', async ({ page }) => {
	await openHome(page);
	// Creation first reads current names. Interrupt only the refresh after the file is written.
	await expect(page.locator('html[data-boot]')).toHaveCount(0);
	await page.evaluate(() => {
		const { transaction } = IDBDatabase.prototype;
		let created = false;
		IDBDatabase.prototype.transaction = function (stores, mode, options) {
			if (created && this.name === 'ooxml-suite-documents' && stores === 'info' && !mode) {
				IDBDatabase.prototype.transaction = transaction;
				throw new DOMException('Private synthetic Home refresh failure', 'AbortError');
			}
			const tx = transaction.call(this, stores, mode, options);
			if (
				this.name === 'ooxml-suite-documents' &&
				mode === 'readwrite' &&
				tx.objectStoreNames.contains('documents')
			)
				tx.addEventListener('complete', () => {
					created = true;
				});
			return tx;
		};
	});
	const errors = page.getByRole('region', { name: 'Office errors' });
	await page.locator('#create-row [data-create="docx"]').click();
	await expect(page.getByRole('tab', { name: /Document 1\.docx/u })).toBeVisible();
	await expect(errors.getByRole('listitem')).toHaveText(
		'The new file is open, but the Home list did not refresh. Save any edits before reloading Office.',
	);
	await expect(page.getByText('Private synthetic Home refresh failure')).toHaveCount(0);
	await page.reload();
	await expect(page.getByText('Document 1.docx', { exact: true }).first()).toBeVisible();
});

test('a storage-aborted rename shows a safe error and keeps edits available for retry', async ({
	page,
}) => {
	await openDocument(page, 'docx');
	const editable = page.locator('docx-editor .ProseMirror').first();
	await editable.focus();
	await page.keyboard.press('Control+End');
	await page.keyboard.type(' Preserved through rename.');

	await page.locator('#actions-more').click();
	await page.getByRole('menuitem', { name: 'Rename', exact: true }).click();
	const dialog = page.getByRole('dialog');
	const name = dialog.getByRole('textbox', { name: 'File name' });
	await name.fill('Renamed report.docx');
	await page.evaluate(() => {
		const { transaction } = IDBDatabase.prototype;
		IDBDatabase.prototype.transaction = function (stores, mode, options) {
			if (
				this.name === 'ooxml-suite-documents' &&
				mode === 'readwrite' &&
				Array.isArray(stores) &&
				stores.includes('documents')
			) {
				IDBDatabase.prototype.transaction = transaction;
				throw new DOMException('Private synthetic rename abort', 'AbortError');
			}
			return transaction.call(this, stores, mode, options);
		};
	});

	const submit = dialog.getByRole('button', { name: 'Rename', exact: true });
	await submit.click();
	await expect(dialog.getByRole('alert')).toHaveText(
		'Could not rename the file. Try again, or reopen the file and retry.',
	);
	await expect(dialog.getByText('Private synthetic rename abort')).toHaveCount(0);
	await expect(name).toHaveValue('Renamed report.docx');
	await expect(page.getByRole('tab', { name: /Accessible report\.docx/u })).toBeVisible();
	await expect(submit).toBeEnabled();

	await submit.click();
	await expect(dialog).toBeHidden();
	await expect(page.getByRole('tab', { name: /Renamed report\.docx/u })).toBeVisible();
	await openHome(page);
	const file = page.locator('#files [data-open]').filter({ hasText: 'Renamed report.docx' });
	await expect(file).toHaveCount(1);
	await file.click();
	await expect(editable).toContainText('Preserved through rename.');
});

for (const [action, errorName] of [
	['Close', 'AbortError'],
	['Close all documents', 'UnknownError'],
] as const) {
	test(`an interrupted revision check keeps saved tabs open for retrying ${action}`, async ({
		page,
	}) => {
		await openDocument(page, 'docx');
		const original = page.getByRole('tab', { name: /Accessible report\.docx/u });
		if (action === 'Close all documents') {
			const report = await wordDocument();
			await page.locator('#file-input').setInputFiles({ ...report, name: 'Second report.docx' });
			await expect(page.getByRole('tab', { name: 'Second report.docx' })).toBeVisible();
		}
		await expect(page.locator('#status')).toHaveText(/^(?:Ready|Local|Saved)/u);
		const target =
			action === 'Close' ? original : page.getByRole('tab', { name: 'Second report.docx' });
		const id = (await target.getAttribute('id'))?.replace(/^tab-/u, '');
		expect(id).toBeTruthy();
		await page.evaluate(
			({ id, errorName }) => {
				const get = IDBObjectStore.prototype.get;
				IDBObjectStore.prototype.get = function (key) {
					if (this.name !== 'documents' || key !== id || this.transaction.mode !== 'readonly')
						return get.call(this, key);
					IDBObjectStore.prototype.get = get;
					if (errorName === 'AbortError') {
						const request = get.call(this, key);
						this.transaction.abort();
						return request;
					}
					throw new DOMException('Transient storage read error', errorName);
				};
			},
			{ id, errorName },
		);
		const close = async () => {
			if (action === 'Close')
				return page
					.getByRole('button', { name: 'Close Accessible report.docx', exact: true })
					.click();
			await target.click({ button: 'right' });
			await page.getByRole('menuitem', { name: action, exact: true }).click();
		};
		await close();
		const errors = page.getByRole('region', { name: 'Office errors' });
		await expect(errors.getByRole('listitem')).toHaveText(
			'Office could not check the saved version on this device. Your document is still open. Try the action again.',
		);
		await expect(original).toBeVisible();
		await expect(target).toBeVisible();
		await errors.getByRole('button', { name: 'Dismiss errors' }).click();
		await close();
		await expect(original).toHaveCount(0);
		await expect(target).toHaveCount(0);
		await expect(
			page.locator('#files [data-open]').filter({ hasText: 'Accessible report.docx' }),
		).toHaveCount(1);
		if (action === 'Close all documents')
			await expect(
				page.locator('#files [data-open]').filter({ hasText: 'Second report.docx' }),
			).toHaveCount(1);
		await expect(errors).toBeHidden();
	});
}

test('a storage-aborted save keeps the tab and edits available when closing a document', async ({
	page,
}) => {
	await openDocument(page, 'docx');
	const editable = page.locator('docx-editor .ProseMirror').first();
	await editable.focus();
	await page.keyboard.press('Control+End');
	await page.keyboard.type(' Saved when closing again.');

	await page.evaluate(() => {
		const { transaction } = IDBDatabase.prototype;
		IDBDatabase.prototype.transaction = function (stores, mode, options) {
			if (
				this.name === 'ooxml-suite-documents' &&
				mode === 'readwrite' &&
				Array.isArray(stores) &&
				stores.includes('documents')
			) {
				IDBDatabase.prototype.transaction = transaction;
				throw new DOMException('Private synthetic document write abort', 'AbortError');
			}
			return transaction.call(this, stores, mode, options);
		};
	});

	const close = page.getByRole('button', { name: 'Close Accessible report.docx', exact: true });
	const tab = page.getByRole('tab', { name: /Accessible report\.docx/u });
	const errors = page.getByRole('region', { name: 'Office errors' });
	await close.click();
	await expect(errors.getByRole('listitem')).toHaveText(
		'Could not save the file. Your edits are still open. Try saving again or download a copy.',
	);
	await expect(tab).toBeVisible();
	await expect(editable).toContainText('Saved when closing again.');
	await expect(page.getByText('Private synthetic document write abort')).toHaveCount(0);

	await errors.getByRole('button', { name: 'Dismiss errors' }).click();
	await close.click();
	await expect(tab).toHaveCount(0);
	await page.reload();
	await page.locator('#files [data-open]').filter({ hasText: 'Accessible report.docx' }).click();
	await expect(editable).toContainText('Saved when closing again.');
	await expect(errors).toBeHidden();
});

for (const errorName of ['AbortError', 'UnknownError']) {
	test(`closed tabs keep saved edits and explain the failed Home refresh (${errorName})`, async ({
		page,
	}) => {
		await openHome(page);
		await expect(page.locator('html[data-boot]')).toHaveCount(0);
		await page.locator('#create-row [data-create="docx"]').click();
		const tab = page.getByRole('tab', { name: /Document 1\.docx/u });
		const editor = page.locator('docx-editor .ProseMirror').first();
		await expect(tab).toBeVisible();
		await expect(page.locator('#status')).toHaveText(/^(?:Ready|Local|Saved)/u);
		await editor.focus();
		await page.keyboard.type('Saved before closing the tab.');
		await expect(editor).toContainText('Saved before closing the tab.');
		const tabId = await tab.getAttribute('id');
		expect(tabId).toMatch(/^tab-/u);
		await page.evaluate(
			({ id, name }) => {
				const getAll = IDBObjectStore.prototype.getAll;
				IDBObjectStore.prototype.getAll = function (query, count) {
					if (
						this.name !== 'info' ||
						this.transaction.mode !== 'readonly' ||
						(id && document.getElementById(id))
					)
						return getAll.call(this, query, count);
					IDBObjectStore.prototype.getAll = getAll;
					document.documentElement.dataset.closeRefreshFailure = name;
					if (name === 'AbortError') {
						const request = getAll.call(this, query, count);
						this.transaction.abort();
						return request;
					}
					throw new DOMException('PRIVATE-CLOSE-REFRESH-DETAIL', name);
				};
			},
			{ id: tabId, name: errorName },
		);

		await page.getByRole('button', { name: 'Close Document 1.docx', exact: true }).click();
		await expect(tab).toHaveCount(0);
		await expect(page.locator('html')).toHaveAttribute('data-close-refresh-failure', errorName);
		const errors = page.getByRole('region', { name: 'Office errors' });
		await expect(errors.getByRole('listitem')).toHaveText(
			'The tabs closed, but the Home list did not refresh. Save any other edits before reloading Office.',
		);
		await expect(errors).not.toContainText('PRIVATE-CLOSE-REFRESH-DETAIL');

		await page.reload();
		await page.locator('#files [data-open]').filter({ hasText: 'Document 1.docx' }).click();
		await expect(editor).toContainText('Saved before closing the tab.');
		await expect(errors).toBeHidden();
	});
}

test('a storage-aborted file import reports the error and allows retrying the same file', async ({
	page,
}) => {
	await openHome(page);
	const workbook = await excelWorkbook();
	const input = page.locator('#file-input');
	const errors = page.getByRole('region', { name: 'Office errors' });
	await page.evaluate(() => {
		const { transaction } = IDBDatabase.prototype;
		IDBDatabase.prototype.transaction = function (stores, mode, options) {
			if (
				this.name === 'ooxml-suite-documents' &&
				mode === 'readwrite' &&
				Array.isArray(stores) &&
				stores.includes('documents')
			) {
				IDBDatabase.prototype.transaction = transaction;
				throw new DOMException('Private synthetic import abort', 'AbortError');
			}
			return transaction.call(this, stores, mode, options);
		};
	});
	await input.setInputFiles(workbook);
	await expect(errors.getByRole('listitem')).toHaveText(
		'Could not save a selected file to this workspace. Open that file again to retry.',
	);
	await expect(errors.getByText('Private synthetic import abort')).toHaveCount(0);
	await expect(page.getByRole('tab', { name: /Accessible sales\.xlsx/u })).toHaveCount(0);

	await errors.getByRole('button', { name: 'Dismiss errors' }).click();
	await input.setInputFiles(workbook);
	await expect(page.locator('xlsx-editor')).toBeVisible();
	await expect(page.getByRole('tab', { name: /Accessible sales\.xlsx/u })).toBeVisible();
	await expect(errors).toBeHidden();
});

test('an interrupted file read reports the error and allows retrying the same file', async ({
	page,
}) => {
	await openHome(page);
	const workbook = await excelWorkbook();
	const input = page.locator('#file-input');
	const errors = page.getByRole('region', { name: 'Office errors' });
	await page.evaluate(() => {
		const { arrayBuffer } = Blob.prototype;
		Blob.prototype.arrayBuffer = function () {
			if (this instanceof File && this.name === 'Accessible sales.xlsx') {
				Blob.prototype.arrayBuffer = arrayBuffer;
				return Promise.reject(new DOMException('Private read diagnostic', 'AbortError'));
			}
			return arrayBuffer.call(this);
		};
	});
	await input.setInputFiles([workbook, await wordDocument()]);
	await expect(page.locator('docx-editor')).toBeVisible();
	await expect(errors.getByRole('listitem')).toHaveText(
		'Could not read a selected file. Choose it again or try a local copy.',
	);
	await expect(errors.getByText('Private read diagnostic')).toHaveCount(0);
	await expect(page.getByRole('tab', { name: /Accessible sales\.xlsx/u })).toHaveCount(0);

	await errors.getByRole('button', { name: 'Dismiss errors' }).click();
	await input.setInputFiles(workbook);
	await expect(page.locator('xlsx-editor')).toBeVisible();
	await expect(errors).toBeHidden();
});

test('an imported document stays open when its Home list refresh is interrupted', async ({
	page,
}) => {
	// Wait for the first Home read so it cannot consume the one-shot import failure.
	await page.addInitScript(() => {
		const { transaction } = IDBDatabase.prototype;
		IDBDatabase.prototype.transaction = function (stores, mode, options) {
			const result = transaction.call(this, stores, mode, options);
			if (this.name === 'ooxml-suite-documents' && stores === 'info' && !mode) {
				IDBDatabase.prototype.transaction = transaction;
				result.addEventListener(
					'complete',
					() => (document.body.dataset.testInitialLibraryLoaded = 'true'),
					{ once: true },
				);
			}
			return result;
		};
	});
	await openHome(page);
	await expect(page.locator('body')).toHaveAttribute('data-test-initial-library-loaded', 'true');
	await page.evaluate(() => {
		const { transaction } = IDBDatabase.prototype;
		IDBDatabase.prototype.transaction = function (stores, mode, options) {
			if (this.name === 'ooxml-suite-documents' && stores === 'info' && !mode) {
				IDBDatabase.prototype.transaction = transaction;
				throw new DOMException('Private synthetic import refresh failure', 'AbortError');
			}
			return transaction.call(this, stores, mode, options);
		};
	});
	const errors = page.getByRole('region', { name: 'Office errors' });
	await page.locator('#file-input').setInputFiles(await wordDocument());
	await expect(page.locator('docx-editor .ProseMirror').first()).toContainText('Annual report');
	await expect(errors.getByRole('listitem')).toHaveText(
		'The Home list did not refresh after importing. Save any open edits before reloading Office.',
	);
	await expect(page.getByText('Private synthetic import refresh failure')).toHaveCount(0);
	await page.reload();
	await expect(page.getByText('Accessible report.docx', { exact: true }).first()).toBeVisible();
});

for (const source of ['keyboard', 'menu']) {
	test(`a ${source} save is confirmed when the Home list refresh is interrupted`, async ({
		page,
	}) => {
		await openDocument(page, 'docx');
		const editable = page.locator('docx-editor .ProseMirror').first();
		await editable.focus();
		await page.keyboard.press('Control+End');
		await page.keyboard.type(' Saved despite a stale Home list.');
		await page.evaluate(() => {
			const { transaction } = IDBDatabase.prototype;
			IDBDatabase.prototype.transaction = function (stores, mode, options) {
				if (this.name === 'ooxml-suite-documents' && stores === 'info' && !mode) {
					IDBDatabase.prototype.transaction = transaction;
					throw new DOMException('Private synthetic save refresh failure', 'AbortError');
				}
				return transaction.call(this, stores, mode, options);
			};
		});
		if (source === 'keyboard') await editable.press('ControlOrMeta+s');
		else {
			await page.locator('#actions-more').click();
			await page.getByRole('menuitem', { name: 'Save', exact: true }).click();
		}
		const errors = page.getByRole('region', { name: 'Office errors' });
		await expect(errors.getByRole('listitem')).toHaveText(
			'The file was saved, but the Home list did not refresh.',
		);
		await expect(page.locator('footer.statusbar #status')).toHaveText('Saved to this device');
		await expect(page.getByText('Private synthetic save refresh failure')).toHaveCount(0);
		await page.reload();
		await expect(editable).toContainText('Saved despite a stale Home list.');
	});
}

test('connected-folder search shows both partial-result warnings and clears them after refresh', async ({
	page,
}) => {
	await openHome(page);
	await page.evaluate(async () => {
		const root = await navigator.storage.getDirectory();
		const folder = await root.getDirectoryHandle('Reports', { create: true });
		Object.defineProperty(window, 'showDirectoryPicker', { value: async () => folder });
		type DirectoryIterator = () => AsyncIterable<FileSystemHandle>;
		const directory = folder.constructor.prototype as {
			values: DirectoryIterator;
		};
		let partial = true;
		const values = directory.values;
		directory.values = async function* (this: FileSystemDirectoryHandle) {
			if (this.name !== 'Reports') {
				yield* values.call(this);
				return;
			}
			if (partial)
				yield {
					kind: 'directory',
					name: 'Private folder',
					values() {
						throw new DOMException('Private search detail', 'NotReadableError');
					},
				} as unknown as FileSystemDirectoryHandle;
			yield await this.getFileHandle('A Summary.xlsx', { create: true });
			if (partial) {
				for (let i = 0; i < 5000; i++)
					yield { kind: 'file', name: `Fixture ${i}.xlsx` } as FileSystemFileHandle;
			}
		};
		document.addEventListener(
			'clean-folder-scan',
			() => {
				partial = false;
			},
			{ once: true },
		);
	});
	const storage = page.locator('#storage-menu');
	const search = page.locator('#disk-search');
	const warning = search.locator('.search-issue');
	const toggle = page.locator('#storage-toggle');
	await toggle.click();
	await storage.locator('[data-connect-folder]').click();
	await expect(storage.getByText('Reports', { exact: true })).toBeVisible();
	await page.keyboard.press('Escape');
	await expect(search.getByText('5000 matches (first 100 shown)')).toBeVisible();
	await expect(search.getByRole('button', { name: /^A Summary\.xlsx/u })).toBeVisible();
	await expect(warning).toContainText('Search limit reached. Connect a smaller folder');
	await expect(warning).toContainText('1 inaccessible folder was skipped.');
	await expect(warning).not.toContainText(/Private folder|Private search detail/u);
	await page.evaluate(() => document.dispatchEvent(new Event('clean-folder-scan')));
	await toggle.click();
	await storage.getByRole('button', { name: 'Refresh folder search' }).click();
	await expect(search.getByText('1 matches', { exact: true })).toBeVisible();
	await expect(search.getByRole('button', { name: /^A Summary\.xlsx/u })).toBeVisible();
	await expect(warning).toHaveCount(0);
});

test('desktop folder search keeps both partial-scan warnings until a complete refresh', async ({
	page,
}) => {
	await page.addInitScript(() => {
		let partial = true;
		document.addEventListener(
			'clean-desktop-folder-scan',
			() => {
				partial = false;
			},
			{ once: true },
		);
		Object.defineProperty(window, '__TAURI_INTERNALS__', {
			value: {
				async invoke(command: string) {
					if (command === 'disk_choose_folder') return 'C:/Synthetic/Reports';
					if (command === 'disk_scan')
						return {
							truncated: partial,
							skipped: partial ? 2 : 0,
							files: [{ name: 'Summary.xlsx', path: 'Summary.xlsx' }],
						};
					throw new Error('Unexpected desktop command in the folder fixture.');
				},
			},
		});
	});
	await openHome(page);
	const storage = page.locator('#storage-menu');
	const search = page.locator('#disk-search');
	const warning = search.locator('.search-issue');
	const toggle = page.locator('#storage-toggle');
	const file = search.getByRole('button', { name: /^Summary\.xlsx/u });

	await toggle.click();
	await storage.getByRole('button', { name: 'Connect folder…' }).click();
	await expect(storage.getByText('Reports', { exact: true })).toBeVisible();
	await page.keyboard.press('Escape');
	await expect(file).toBeVisible();
	await expect(warning).toContainText('Search limit reached. Connect a smaller folder');
	await expect(warning).toContainText('2 inaccessible folders or files were skipped.');
	await expect(warning).not.toContainText('C:/Synthetic/Reports');

	await page.evaluate(() => document.dispatchEvent(new Event('clean-desktop-folder-scan')));
	await toggle.click();
	await storage.getByRole('button', { name: 'Refresh folder search' }).click();
	await expect(file).toBeVisible();
	await expect(warning).toHaveCount(0);
});

for (const surface of ['document tab', 'Home row'] as const) {
	test(`File location reports a failed metadata read from the ${surface}`, async ({ page }) => {
		await openDocument(page, 'docx');
		const tab = page.getByRole('tab', { name: /Accessible report\.docx/u });
		const file = page.getByRole('button', { name: 'File actions: Accessible report.docx' });
		if (surface === 'Home row') await page.locator('#tabs [data-home]').click();
		await page.evaluate((where) => {
			const get = IDBObjectStore.prototype.get;
			IDBObjectStore.prototype.get = function (key) {
				if (this.name !== 'sources' || this.transaction.mode !== 'readonly')
					return get.call(this, key);
				IDBObjectStore.prototype.get = get;
				if (where === 'Home row')
					throw new DOMException('Private location lookup detail', 'UnknownError');
				const request = get.call(this, key);
				this.transaction.abort();
				return request;
			};
		}, surface);
		const showLocation = async () => {
			if (surface === 'Home row') await file.click();
			else await tab.click({ button: 'right' });
			await page.getByRole('menuitem', { name: 'File location', exact: true }).click();
		};
		await showLocation();
		const errors = page.getByRole('region', { name: 'Office errors' });
		const dialog = page.getByRole('dialog', { name: 'File location' });
		await expect(errors.getByRole('listitem')).toHaveText(
			'Could not look up the file location. Choose File location to try again.',
		);
		await expect(errors).not.toContainText('Private location lookup detail');
		await expect(dialog).toBeHidden();
		await expect(tab).toBeVisible();
		await errors.getByRole('button', { name: 'Dismiss errors' }).click();
		await showLocation();
		await expect(dialog).toContainText('This copy is in app storage');
		await page.keyboard.press('Escape');
		await expect(tab).toBeVisible();
		await expect(errors).toBeHidden();
	});
}

test('a generated document stays open when its Home list refresh is interrupted', async ({
	page,
}) => {
	await openDocument(page, 'docx');
	const editor = page.locator('docx-editor');
	await editor.getByRole('tab', { name: 'Mailings', exact: true }).click();
	await editor.getByRole('button', { name: 'Labels', exact: true }).click();
	const labels = editor.locator('.dve-mailings-dialog');
	await labels.getByRole('textbox', { name: 'Label text' }).fill('Synthetic office label');
	await page.evaluate(() => {
		const { transaction } = IDBDatabase.prototype;
		IDBDatabase.prototype.transaction = function (stores, mode, options) {
			if (this.name === 'ooxml-suite-documents' && stores === 'info' && !mode) {
				IDBDatabase.prototype.transaction = transaction;
				document.documentElement.dataset.generatedDocumentRefreshFailed = 'true';
				throw new DOMException('Private synthetic generated-document refresh detail', 'AbortError');
			}
			return transaction.call(this, stores, mode, options);
		};
	});
	await labels.getByRole('button', { name: 'New Document', exact: true }).click();
	const generated = page.getByRole('tab', { name: /labels\.docx/u });
	await expect(generated).toHaveAttribute('aria-selected', 'true');
	await expect(page.locator('html')).toHaveAttribute(
		'data-generated-document-refresh-failed',
		'true',
	);
	await expect(
		page.locator('.document-host:not([hidden]) docx-editor .ProseMirror').first(),
	).toContainText('Synthetic office label');
	const errors = page.getByRole('region', { name: 'Office errors' });
	await expect(errors.getByRole('listitem')).toHaveText(
		'The file is open, but the Home list did not refresh. Save any open edits before reloading Office.',
	);
	await expect(errors).not.toContainText('Private synthetic generated-document refresh detail');
	await errors.getByRole('button', { name: 'Dismiss errors' }).click();
	await expect(generated).toHaveAttribute('aria-selected', 'true');
	await expect(errors).toBeHidden();
});

for (const [entry, errorName] of [
	['#create-row [data-import]', 'NotAllowedError'],
	['#upload', 'AbortError'],
] as const) {
	test(`local file picker reports a failed handoff (${errorName}) and retries`, async ({
		page,
	}) => {
		await openHome(page);
		await expect(page.locator('html[data-boot]')).toHaveCount(0);
		await page.evaluate((name) => {
			const click = HTMLInputElement.prototype.click;
			HTMLInputElement.prototype.click = function () {
				if (this.id === 'file-input') {
					HTMLInputElement.prototype.click = click;
					throw new DOMException('PRIVATE-PICKER-DIAGNOSTIC', name);
				}
				click.call(this);
			};
		}, errorName);
		const openFile = page.locator(entry);
		await openFile.click();
		const errors = page.getByRole('region', { name: 'Office errors' });
		await expect(errors.getByRole('listitem')).toHaveText(
			'The browser could not open the file picker. Try opening a file again.',
		);
		await expect(errors).not.toContainText('PRIVATE-PICKER-DIAGNOSTIC');
		await expect(page.getByRole('tab', { name: /Accessible report\.docx/u })).toHaveCount(0);
		await errors.getByRole('button', { name: 'Dismiss errors' }).click();
		const [picker] = await Promise.all([page.waitForEvent('filechooser'), openFile.click()]);
		await picker.setFiles(await wordDocument());
		await expect(page.getByRole('tab', { name: /Accessible report\.docx/u })).toBeVisible();
		await expect(errors).toBeHidden();
	});
}
