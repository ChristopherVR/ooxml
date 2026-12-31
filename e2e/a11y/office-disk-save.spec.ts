/** Documents that save back to the file on disk they were opened from. */
import JSZip from 'jszip';
import type { Page } from '@playwright/test';
import { axeViolations } from './support/axe';
import {
	pickNext,
	putOnDisk,
	readFromDisk,
	setPermission,
	timesAsked,
	withDisk,
} from './support/disk';
import { wordDocument } from './support/fixtures';
import { expect, openHome, settle, test } from './support/suite';

test.skip(
	({ browserName }) => browserName !== 'chromium',
	'Only Chromium has file handles to save.',
);

const NAME = 'Budget brief.docx';
const editor = (page: Page) =>
	page.locator('.document-host:not([hidden]) docx-editor .ProseMirror').first();
const saveState = (page: Page) => page.locator('#save-state');
const errors = (page: Page) => page.getByRole('region', { name: 'Office errors' });

async function openFromDisk(page: Page, name = NAME) {
	await pickNext(page, name);
	await page.locator('#upload').click();
	await expect(editor(page)).toBeVisible({ timeout: 60_000 });
	await expect(page.locator('#status')).toHaveText('Ready', { timeout: 60_000 });
}
async function start(page: Page, permission?: PermissionState) {
	await withDisk(page, permission);
	await openHome(page);
	await putOnDisk(page, { ...(await wordDocument()), name: NAME });
	await openFromDisk(page);
}
async function type(page: Page, text: string) {
	await editor(page).locator('p').last().click();
	await page.keyboard.type(text);
	await expect(saveState(page)).toHaveText('Unsaved changes');
}
async function menu(page: Page, item: string) {
	await page.getByRole('button', { name: 'More actions' }).click();
	await page.getByRole('menuitem', { name: item, exact: true }).click();
}
async function textOnDisk(page: Page, name = NAME) {
	const zip = await JSZip.loadAsync(await readFromDisk(page, name));
	const xml = await zip.file('word/document.xml')!.async('string');
	return [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)/gu)].map(([, text]) => text).join('');
}
/** Another app changes the file. */
async function changeOnDisk(page: Page, text: string) {
	const zip = await JSZip.loadAsync((await wordDocument()).buffer);
	const xml = await zip.file('word/document.xml')!.async('string');
	zip.file(
		'word/document.xml',
		xml.replace('<w:sectPr', `<w:p><w:r><w:t>${text}</w:t></w:r></w:p><w:sectPr`),
	);
	await putOnDisk(page, { name: NAME, buffer: await zip.generateAsync({ type: 'nodebuffer' }) });
}

test('Save writes the opened file after one permission question, and reopening it reuses the document', async ({
	page,
}) => {
	await start(page, 'prompt');
	await expect(saveState(page)).toHaveText(`Saved to ${NAME} on disk`);
	await type(page, 'Approved by finance');
	expect(await timesAsked(page)).toBe(0);
	await page.keyboard.press('Control+s');
	await expect(saveState(page)).toHaveText(`Saved to ${NAME} on disk`);
	await expect(page.locator('#status')).toHaveText(`Saved to ${NAME} on disk`);
	expect(await timesAsked(page)).toBe(1);
	expect(await textOnDisk(page)).toContain('Approved by finance');

	await page.locator('#tabs [data-home]').click();
	await openFromDisk(page);
	await expect(page.locator('.file-tab')).toHaveCount(1);
	await page.locator('#tabs [data-home]').click();
	await expect(page.locator('#files tr')).toHaveCount(1);

	// The link survives a reload.
	await page.reload();
	await page.locator('#files [data-open]').click();
	await expect(saveState(page)).toHaveText(`Saved to ${NAME} on disk`, { timeout: 60_000 });
});

test('a refused permission keeps the edits in the library and says where they are', async ({
	page,
}) => {
	await start(page, 'prompt');
	await setPermission(page, 'prompt', 'denied');
	await type(page, 'Only in the library');
	await page.keyboard.press('Control+s');
	const state = `File on disk needs your permission; ${NAME} is saved to this device`;
	await expect(saveState(page)).toHaveText(state);
	await expect(page.locator('#status')).toHaveText(state);
	expect(await textOnDisk(page)).not.toContain('Only in the library');
	await setPermission(page, 'prompt', 'granted');
	await menu(page, `Allow saving to ${NAME}`);
	await expect(saveState(page)).toHaveText(`Saved to ${NAME} on disk`);
	expect(await textOnDisk(page)).toContain('Only in the library');
});

test('a file that changed on disk is replaced only after the user says so', async ({ page }) => {
	await start(page);
	await type(page, 'My version');
	await changeOnDisk(page, 'Their version');
	await page.keyboard.press('Control+s');
	const dialog = page.getByRole('dialog', { name: 'The file changed on disk' });
	await expect(dialog.getByRole('button', { name: 'Keep both…' })).toBeFocused();
	await settle(page);
	expect(await axeViolations(page)).toEqual([]);
	await page.keyboard.press('Escape');
	await expect(dialog).toBeHidden();
	await expect(saveState(page)).toHaveText(
		`File on disk was changed; ${NAME} is saved to this device`,
	);
	expect(await textOnDisk(page)).toContain('Their version');

	await menu(page, 'Save');
	await dialog.getByRole('button', { name: 'Open the version on disk' }).click();
	await expect(editor(page)).toContainText('Their version');
	await expect(saveState(page)).toHaveText(`Saved to ${NAME} on disk`);
	await page.locator('#tabs [data-home]').click();
	await expect(page.locator('#files strong').filter({ hasText: '(local edits)' })).toHaveCount(1);

	await page.getByRole('tab', { name: /Budget brief\.docx/u }).click();
	await type(page, 'My second version');
	await changeOnDisk(page, 'Their second version');
	await page.keyboard.press('Control+s');
	await pickNext(page, 'Budget brief (mine).docx');
	await dialog.getByRole('button', { name: 'Keep both…' }).click();
	await expect(saveState(page)).toHaveText('Saved to Budget brief (mine).docx on disk');
	expect(await textOnDisk(page)).toContain('Their second version');
	expect(await textOnDisk(page, 'Budget brief (mine).docx')).toContain('My second version');
	await expect(page.getByRole('tab', { name: /Budget brief \(mine\)\.docx/u })).toBeVisible();
});

test('a failed write keeps the file and the library copy, and says so', async ({ page }) => {
	await start(page);
	await type(page, 'Kept safe');
	await page.evaluate(() => {
		const close = FileSystemWritableFileStream.prototype.close;
		FileSystemWritableFileStream.prototype.close = async function () {
			FileSystemWritableFileStream.prototype.close = close;
			throw new DOMException('Private diagnostic', 'QuotaExceededError');
		};
	});
	await page.keyboard.press('Control+s');
	await expect(errors(page)).toContainText(
		`Office could not write ${NAME} on disk. Your changes are saved in the library.`,
	);
	await expect(errors(page)).not.toContainText('Private diagnostic');
	await expect(saveState(page)).toHaveText(
		`File on disk was not written; ${NAME} is saved to this device`,
	);
	expect(await textOnDisk(page)).not.toContain('Kept safe');
	await menu(page, 'Save');
	await expect(saveState(page)).toHaveText(`Saved to ${NAME} on disk`);
	expect(await textOnDisk(page)).toContain('Kept safe');
});

test('Save as links a new file, and Stop saving keeps later edits in the library', async ({
	page,
}) => {
	await withDisk(page);
	await openHome(page);
	await page.locator('#quick-create [data-create=docx]').click();
	await expect(page.locator('#status')).toHaveText('Ready', { timeout: 60_000 });
	await expect(saveState(page)).toHaveText('Saved to this device');
	await menu(page, 'Save as…');
	await expect(saveState(page)).toHaveText('Saved to this device');
	await pickNext(page, 'Plan.docx');
	await menu(page, 'Save as…');
	await expect(saveState(page)).toHaveText('Saved to Plan.docx on disk');
	await expect(page.getByRole('tab', { name: /Plan\.docx/u })).toBeVisible();
	await menu(page, 'Stop saving to Plan.docx');
	await expect(saveState(page)).toHaveText('Saved to this device');
	await editor(page).click();
	await page.keyboard.type('Library only');
	await page.keyboard.press('Control+s');
	await expect(saveState(page)).toHaveText('Saved to this device');
	expect(await textOnDisk(page, 'Plan.docx')).not.toContain('Library only');
});

test('closing a tab saves the library only and says that the file is behind', async ({ page }) => {
	await start(page);
	await type(page, 'Closed early');
	await page.getByRole('button', { name: `Close ${NAME}` }).click();
	await expect(page.locator('.file-tab')).toHaveCount(0);
	await expect(page.locator('#status')).toContainText(`${NAME} on disk does not have them yet`);
	expect(await textOnDisk(page)).not.toContain('Closed early');
	await page.locator('#files [data-open]').click();
	await expect(saveState(page)).toHaveText(
		`File on disk is behind; ${NAME} is saved to this device`,
		{
			timeout: 60_000,
		},
	);
	await menu(page, 'Save');
	await expect(saveState(page)).toHaveText(`Saved to ${NAME} on disk`);
	expect(await textOnDisk(page)).toContain('Closed early');
});

test('renaming in the library leaves the file on disk and its link alone', async ({ page }) => {
	await start(page);
	await menu(page, 'Rename');
	const dialog = page.getByRole('dialog');
	await expect(dialog).toContainText(`The file on disk stays ${NAME}`);
	await dialog.getByRole('textbox', { name: 'File name' }).fill('Renamed.docx');
	await page.keyboard.press('Enter');
	await expect(page.getByRole('tab', { name: /Renamed\.docx/u })).toBeVisible();
	await expect(saveState(page)).toHaveText(`Saved to ${NAME} on disk`);
});

test('a file found in a connected folder saves back, also after its removal is undone', async ({
	page,
}) => {
	await withDisk(page);
	await openHome(page);
	const { buffer } = await wordDocument();
	await page.evaluate(
		async ({ name, bytes }) => {
			const root = await navigator.storage.getDirectory();
			const folder = await root.getDirectoryHandle('Reports', { create: true });
			const writer = await (await folder.getFileHandle(name, { create: true })).createWritable();
			await writer.write(Uint8Array.from(bytes));
			await writer.close();
			Object.defineProperty(window, 'showDirectoryPicker', { value: async () => folder });
		},
		{ name: NAME, bytes: Array.from(buffer) },
	);
	const size = () =>
		page.evaluate(async (name) => {
			const root = await navigator.storage.getDirectory();
			const folder = await root.getDirectoryHandle('Reports');
			return (await (await folder.getFileHandle(name)).getFile()).size;
		}, NAME);
	await page.locator('#storage-toggle').click();
	await page.locator('#storage-menu').getByRole('button', { name: 'Connect folder…' }).click();
	await expect(page.locator('#storage-menu').getByText('Reports', { exact: true })).toBeVisible();
	await page.keyboard.press('Escape');
	await page.locator('#disk-search [data-disk-open]').click();
	await expect(page.locator('#status')).toHaveText('Ready', { timeout: 60_000 });
	await expect(saveState(page)).toHaveText(`Saved to ${NAME} on disk`);
	await type(page, 'Saved in the folder');
	await page.keyboard.press('Control+s');
	await expect(saveState(page)).toHaveText(`Saved to ${NAME} on disk`);
	const saved = await size();
	expect(saved).not.toBe(buffer.length);

	await page.locator('#tabs [data-home]').click();
	await page.getByRole('button', { name: `File actions: ${NAME}` }).click();
	await page.getByRole('menuitem', { name: 'Remove from workspace…' }).click();
	await page.locator('[data-confirm-remove]').click();
	await expect(page.locator('#files [data-open]')).toHaveCount(0);
	expect(await size()).toBe(saved);
	await page.locator('.file-undo').click();
	await page.locator('#files [data-open]').click();
	await expect(saveState(page)).toHaveText(`Saved to ${NAME} on disk`, { timeout: 60_000 });
});
