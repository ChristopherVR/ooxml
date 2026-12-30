import type { Page } from '@playwright/test';
import { axeViolations } from './support/axe';
import { wordDocument } from './support/fixtures';
import { expect, openHome, settle, test } from './support/suite';

test.use({ layout: 'simple' });

const launcher = (page: Page) => page.getByRole('button', { name: 'Open app launcher' });
const trigger = (page: Page) => page.getByRole('button', { name: 'Find a command', exact: true });
const palette = (page: Page) => page.getByRole('dialog', { name: 'Find a command' });
const field = (page: Page) => palette(page).getByRole('combobox', { name: 'Search commands' });
const command = (page: Page, name: string) =>
	palette(page).getByRole('option', { name, exact: true });

async function search(page: Page, query: string) {
	await page.keyboard.press('Alt+q');
	await expect(field(page)).toBeFocused();
	await field(page).fill(query);
}

test('the launcher loads the dialog on demand, navigates by keyboard and takes focus back', async ({
	page,
}) => {
	const requests: string[] = [];
	page.on('request', (request) => {
		if (/\/commands-[\w-]+\.js$/u.test(request.url())) requests.push(request.url());
	});
	await openHome(page);
	await launcher(page).press('Enter');
	await expect(trigger(page)).toHaveAttribute('aria-keyshortcuts', 'Alt+Q');
	expect(requests).toHaveLength(0);
	await trigger(page).press('Enter');
	await expect(field(page)).toBeFocused();
	expect(requests).toHaveLength(1);
	await field(page).press('ArrowDown');
	await expect(command(page, 'Open file')).toHaveAttribute('aria-selected', 'true');
	await field(page).press('ArrowDown');
	await expect(command(page, 'Browse templates')).toHaveAttribute('aria-selected', 'true');
	await field(page).press('ArrowUp');
	await expect(command(page, 'Open file')).toHaveAttribute('aria-selected', 'true');
	await field(page).fill('not a command');
	await expect(palette(page)).toContainText('No matching commands');
	await field(page).press('Enter');
	await expect(field(page)).toBeFocused();
	await field(page).press('Escape');
	await expect(palette(page)).toBeHidden();
	await expect(launcher(page)).toBeFocused();
});

test('a double click or F2 on a tab renames its file', async ({ page }) => {
	await openHome(page);
	await page.locator('[data-create="docx"]').first().click();
	await page.waitForURL(/#\/file\//u);
	const tab = page.locator('#tabs [data-open]');
	const name = page
		.getByRole('dialog', { name: 'Rename file' })
		.getByRole('textbox', { name: 'File name' });
	await tab.dblclick();
	await name.fill('Minutes.docx');
	await name.press('Enter');
	await expect(tab).toContainText('Minutes.docx');
	await tab.focus();
	await tab.press('F2');
	await expect(name).toHaveValue('Minutes.docx');
	await name.press('Escape');
	await expect(tab).toBeFocused();
});

test('commands create and rename a workbook, and follow the visible editor', async ({ page }) => {
	await openHome(page);
	await search(page, 'blank Excel');
	await field(page).press('Enter');
	await page.waitForURL(/#\/file\//u);
	await search(page, 'rename');
	await field(page).press('Enter');
	const rename = page.getByRole('dialog', { name: 'Rename file' });
	const name = rename.getByRole('textbox', { name: 'File name' });
	await expect(name).toBeFocused();
	await name.press('Alt+q');
	await expect(name).toBeFocused();
	await name.fill('Autumn.xlsx');
	await name.press('Enter');
	await expect(page.locator('#doc-title')).toHaveText(/Autumn.xlsx/u);
	await search(page, '');
	await expect(command(page, 'Save')).toBeVisible();
	await expect(command(page, 'Version history')).toBeVisible();
	await command(page, 'Show ribbon').click();
	await expect(page.locator('body')).toHaveAttribute('data-layout', 'office');
	await page.locator('#tabs [data-home]').click();
	await search(page, '');
	for (const action of ['Save', 'Rename', 'Download a copy', 'Version history', 'Simple view'])
		await expect(command(page, action)).toHaveCount(0);
	await field(page).fill('search files');
	await field(page).press('Enter');
	await expect(page.locator('#search')).toBeFocused();
});

test('a change of active document cannot redirect a pending command', async ({ page }) => {
	await openHome(page);
	await page.locator('#quick-create [data-create=docx]').click();
	await page.waitForURL(/#\/file\//u);
	const first = page.url();
	await page.locator('#tabs [data-home]').click();
	await page.locator('#quick-create [data-create=xlsx]').click();
	await page.waitForURL(/#\/file\//u);
	await search(page, 'rename');
	await page.evaluate((url) => {
		location.hash = new URL(url).hash;
	}, first);
	await expect(page.locator('#doc-title')).toContainText('Document 1.docx');
	await field(page).press('Enter');
	await expect(page.locator('#status')).toHaveText('That command is no longer available.');
	await expect(page.getByRole('dialog')).toHaveCount(0);
	await expect(page.locator('#doc-title')).toContainText('Document 1.docx');
});

test('a standalone app keeps creation scoped and the shortcut respects other input', async ({
	page,
}) => {
	await page.goto('/apps/excel/');
	await expect(launcher(page)).toBeVisible();
	await launcher(page).focus();
	const untouched = await launcher(page).evaluate((button) =>
		[
			{ ctrlKey: true, key: 'k' },
			{ altKey: true, key: 'q', isComposing: true },
		].map((keys) =>
			button.dispatchEvent(
				new KeyboardEvent('keydown', { ...keys, bubbles: true, cancelable: true }),
			),
		),
	);
	expect(untouched).toEqual([true, true]);
	await search(page, 'new');
	await expect(palette(page).getByRole('option')).toHaveCount(1);
	await expect(command(page, 'New workbook')).toBeVisible();
	await field(page).fill('');
	await expect(command(page, 'Projects')).toHaveCount(0);
	await expect(command(page, 'New chat')).toHaveCount(0);
	await field(page).press('Escape');
	await expect(launcher(page)).toBeFocused();
});

test('project commands keep the destination for blank files and imports', async ({ page }) => {
	await openHome(page);
	await search(page, 'projects');
	await field(page).press('Enter');
	const name = page.getByRole('textbox', { name: 'Project name' });
	await name.fill('Garden');
	await name.press('Enter');
	await expect(page.locator('#home-title')).toHaveText('Garden');
	await search(page, 'new document');
	await command(page, 'New document in project').click();
	await page.waitForURL(/#\/file\//u);
	await page.locator('#tabs [data-home]').click();
	await expect(page.locator('#files strong')).toHaveText(['Document 1.docx']);
	await search(page, 'import');
	const picker = page.waitForEvent('filechooser');
	await field(page).press('Enter');
	await (
		await picker
	).setFiles({
		name: 'Seeds.csv',
		mimeType: 'text/csv',
		buffer: Buffer.from('Variety,Quantity\nLettuce,5'),
	});
	await page.getByRole('button', { name: 'Import converted copy' }).click();
	await page.waitForURL(/#\/file\//u);
	await page.locator('#tabs [data-home]').click();
	await expect(page.locator('#files strong')).toHaveText(['Seeds.xlsx', 'Document 1.docx']);
});

test('a command disabled while the dialog is open cannot run', async ({ page }) => {
	await openHome(page);
	await page.locator('#quick-create [data-create=docx]').click();
	await page.waitForURL(/#\/file\//u);
	await search(page, 'rename');
	await expect(command(page, 'Rename')).toBeVisible();
	await page.locator('#rename').evaluate((button) => button.setAttribute('disabled', ''));
	await field(page).press('Enter');
	await expect(page.locator('#status')).toHaveText('That command is no longer available.');
	await search(page, 'rename');
	await expect(command(page, 'Rename')).toHaveCount(0);
	await expect(palette(page)).toContainText('No matching commands');
});

test('opening chat does not submit prompts or clear a draft when returning', async ({ page }) => {
	await openHome(page);
	await expect(page.locator('body')).toHaveAttribute('data-ai', 'on');
	await search(page, 'new chat');
	await field(page).press('Enter');
	const composer = page.locator('#chat-input');
	await expect(composer).toHaveValue('');
	await composer.fill('Unsent draft');
	await page.locator('#tabs [data-home]').click();
	await search(page, 'chat');
	await command(page, 'Open chat').click();
	await expect(composer).toHaveValue('Unsent draft');
	await expect(page.locator('#chat-messages .from-user')).toHaveCount(0);
});

test.describe('editor shortcuts', () => {
	test.use({ layout: 'office' });
	test('the drawing editor keeps its own Alt+Q command search', async ({ page }) => {
		await openHome(page);
		await page.locator('#quick-create [data-create=vsdx]').click();
		await page.waitForURL(/#\/file\//u);
		const viewer = page.locator('visio-viewer');
		await viewer.getByRole('tab', { name: 'Design', exact: true }).press('Alt+q');
		await expect(viewer.locator('.tell-me input')).toBeFocused();
		await expect(palette(page)).toBeHidden();
	});
});

test.describe('dark workspace', () => {
	test.use({ mode: 'dark' });
	test('command search respects disabled chat and remains legible', async ({ page }) => {
		await page.route('**/ai-config.json', (route) => route.fulfill({ json: { enabled: false } }));
		await openHome(page);
		await expect(page.locator('body')).toHaveAttribute('data-ai', 'off');
		await launcher(page).click();
		await trigger(page).click();
		await expect(field(page)).toBeFocused();
		await expect(command(page, 'New chat')).toHaveCount(0);
		await field(page).press('ArrowDown');
		await settle(page);
		expect(await axeViolations(page)).toEqual([]);
	});
});

test.describe('phone command search', () => {
	test.use({ viewport: { width: 320, height: 600 }, hasTouch: true });
	test('the drawer offers touch actions, closes on launch and opens the template gallery', async ({
		page,
	}) => {
		await openHome(page);
		await launcher(page).tap();
		await trigger(page).tap();
		await expect(field(page)).toBeFocused();
		await expect(launcher(page)).toHaveAttribute('aria-expanded', 'false');
		await settle(page);
		await expect(palette(page)).toBeInViewport({ ratio: 0.99 });
		expect(await palette(page).evaluate((dialog) => dialog.scrollWidth <= dialog.clientWidth)).toBe(
			true,
		);
		expect(await axeViolations(page)).toEqual([]);
		await field(page).fill('starter');
		await command(page, 'Browse templates').tap();
		const gallery = page.getByRole('dialog', { name: 'Create a file' });
		await expect(gallery.locator('[data-template-id]')).toHaveCount(8);
	});
});

test('commands appear when the document finishes opening without moving a keyboard selection', async ({
	page,
}) => {
	await openHome(page);
	let release!: () => void;
	const loaded = new Promise<void>((done) => {
		release = done;
	});
	await page.route(/\/editors-[\w-]+\.js$/u, async (route) => {
		await loaded;
		await route.continue();
	});
	try {
		await page.locator('#file-input').setInputFiles(await wordDocument());
		await expect(page.locator('.document-loading')).toBeVisible();
		await page.keyboard.press('Alt+q');
		await expect(field(page)).toBeFocused();
		await expect(command(page, 'Rename')).toHaveCount(0);
		await field(page).press('ArrowDown');
		await expect(command(page, 'Open file')).toHaveAttribute('aria-selected', 'true');
	} finally {
		release();
	}
	await page.waitForURL(/#\/file\//u);
	await expect(command(page, 'Rename')).toBeVisible();
	await expect(command(page, 'Save')).toBeVisible();
	await expect(command(page, 'Open file')).toHaveAttribute('aria-selected', 'true');
	await expect(field(page)).toBeFocused();
	await field(page).fill('rename');
	await field(page).press('Enter');
	await expect(page.getByRole('dialog', { name: 'Rename file' })).toBeVisible();
});
