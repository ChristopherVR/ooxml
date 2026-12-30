import type { Page } from '@playwright/test';
import { axeViolations } from './support/axe';
import { expect, openHome, settle, test } from './support/suite';

const name = 'Budget <team> & notes';
async function newProject(page: Page) {
	await openHome(page);
	await page.locator('#rail [data-library=project]').click();
	const field = page.getByRole('textbox', { name: 'Project name' });
	await field.fill(name);
	await field.press('Enter');
	await expect(page.locator('#home-title')).toHaveText(name);
	await expect(page).toHaveURL(/#\/project\/[\w-]+$/u);
	return page.url();
}

async function projectImport(page: Page) {
	await page.locator('#project-create').click();
	const picking = page.waitForEvent('filechooser');
	await page.getByRole('button', { name: 'Import a file' }).click();
	await (
		await picking
	).setFiles({
		name: 'Workshop.csv',
		mimeType: 'text/csv',
		buffer: Buffer.from('Item,Cost\nLunch,50'),
	});
	const accept = page.getByRole('button', { name: 'Import converted copy' });
	await expect(accept).toBeVisible();
	return accept;
}

test('a project bookmark survives a reload and holds new files, templates and imports', async ({
	page,
}) => {
	const link = await newProject(page);
	await page.setViewportSize({ width: 360, height: 820 });
	const create = page.getByRole('button', { name: 'Create in project' });
	await create.press('Enter');
	const dialog = page.getByRole('dialog', { name: 'Create in project' });
	await expect(dialog).toContainText(name);
	await settle(page);
	expect(await dialog.evaluate((e) => e.scrollWidth <= e.clientWidth)).toBe(true);
	expect(await axeViolations(page)).toEqual([]);
	await dialog.locator('[data-create=docx]').press('Enter');
	await page.waitForURL(/#\/file\//u);
	const home = page.locator('#tabs [data-home]');
	await expect(home).toBeInViewport();
	await home.click();
	await expect(page).toHaveURL(link);
	await expect(page.locator('#home-title')).toHaveText(name);
	await page.setViewportSize({ width: 1280, height: 860 });
	await create.click();
	await dialog.locator('[data-template-id=meeting-notes]').click();
	await page.waitForURL(/#\/file\//u);
	await home.click();
	await expect(page.locator('#files strong')).toHaveText(['Meeting notes.docx', 'Document 1.docx']);
	await (await projectImport(page)).click();
	await page.waitForURL(/#\/file\//u);
	await home.click();
	await page.getByRole('searchbox', { name: 'Search files' }).fill('Workshop');
	await expect(page.locator('#files strong')).toHaveText(['Workshop.xlsx']);
	await expect(page).toHaveURL(link);
	await page.reload();
	await expect(page.locator('#home-title')).toHaveText(name);
	await expect(page.locator('#files strong')).toHaveText([
		'Workshop.xlsx',
		'Meeting notes.docx',
		'Document 1.docx',
	]);
	await expect(page.getByRole('searchbox', { name: 'Search files' })).toHaveValue('');
	await page.locator('#rail [data-library=files]').click();
	await expect(page).toHaveURL(/#\/$/u);
	await page.goto(link);
	await expect(page.locator('#home-title')).toHaveText(name);
	await expect(page.getByRole('region', { name: 'Office errors' })).toBeHidden();
});

test('a lone phone tab can return to search results without a project', async ({ page }) => {
	await page.setViewportSize({ width: 360, height: 820 });
	await openHome(page);
	await page.locator('#quick-create [data-create=docx]').click();
	await page.waitForURL(/#\/file\//u);
	await expect(page.locator('#tabs')).toBeHidden();
	await page.locator('#mobile-search-toggle').click();
	const now = Date.now();
	await page.clock.install({ time: now });
	await page.clock.pauseAt(now + 60000);
	const search = page.locator('#search');
	await search.fill('Document');
	await search.press('Escape');
	await expect(page.locator('#library-title')).toContainText('Document');
	// Returning from the editor already refreshed the list. A queued search must
	// not replace the visible target between pressing and releasing it.
	await page.locator('#files [data-open]').hover();
	await page.mouse.down();
	await page.clock.fastForward(500);
	await page.mouse.up();
	await page.clock.resume();
	await expect(page).toHaveURL(/#\/file\//u);
	await page.locator('#tabs [data-home]').click();
	await expect(search).toHaveValue('Document');
	await expect(page.locator('#files strong')).toHaveText('Document 1.docx');
});

test('a deleted destination cannot revive a project or lose an import waiting on approval', async ({
	page,
	context,
}) => {
	const link = await newProject(page);
	const other = await context.newPage();
	await other.goto(link);
	await expect(other.locator('#home-title')).toHaveText(name);
	const approve = await projectImport(page);
	await other.locator('#project-manage').click();
	const remove = other.getByRole('button', { name: 'Delete project' });
	await remove.click();
	await remove.click();
	await expect(page.locator('#home-title')).toHaveText('My files');
	await approve.click();
	await page.waitForURL(/#\/file\//u);
	const errors = page.getByRole('region', { name: 'Office errors' });
	await expect(errors).toContainText('saved in My files');
	await page.locator('#tabs [data-home]').click();
	await expect(page.locator('#files strong')).toHaveText(['Workshop.xlsx']);
	await page.goto(link);
	await expect(page).toHaveURL(/#\/$/u);
	await expect(page.locator('#home-title')).toHaveText('My files');
	await expect(page.locator('#files strong')).toHaveText(['Workshop.xlsx']);
	await page.locator('#rail [data-library=project]').click();
	await expect(page.getByRole('dialog', { name: 'New project' })).toBeVisible();
});

test('a project drop keeps its destination through a batch and plain Home keeps later imports separate', async ({
	page,
}) => {
	await newProject(page);
	const transfer = await page.evaluateHandle(() => {
		const files = new DataTransfer();
		for (const letter of ['A', 'B'])
			files.items.add(new File(['Date,Quantity\nMarch,4'], letter + '.csv', { type: 'text/csv' }));
		return files;
	});
	await page.locator('#home').dispatchEvent('drop', { dataTransfer: transfer });
	const dialog = page.getByRole('dialog', { name: 'Convert Excel file' });
	for (const letter of ['A', 'B']) {
		await expect(dialog).toContainText(letter + '.xlsx');
		await dialog.getByRole('button', { name: 'Import converted copy' }).click();
	}
	await page.waitForURL(/#\/file\//u);
	await expect(page.locator('#tabs .file-tab')).toHaveCount(2);
	await page.locator('#tabs [data-home]').click();
	await expect(page.locator('#files strong')).toHaveText(['B.xlsx', 'A.xlsx']);
	await page.locator('#rail [data-home]').click();
	await page.locator('#quick-create [data-create=docx]').click();
	await page.waitForURL(/#\/file\//u);
	await page.locator('#tabs [data-home]').click();
	await expect(page.locator('#files strong')).toHaveCount(3);
	await page.locator('#rail [data-library=project]').click();
	await page.getByRole('button', { name: /Budget.*2 files/u }).click();
	await expect(page.locator('#files strong')).toHaveText(['B.xlsx', 'A.xlsx']);
});
