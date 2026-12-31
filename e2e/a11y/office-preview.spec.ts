import { expect, openHome, test } from './support/suite';
import { axeViolations } from './support/axe';

test.use({ serviceWorkers: 'block', layout: 'simple' });

test('a keyboard preview moves between saved copies, then opens only the chosen cell', async ({
	page,
	context,
}) => {
	await openHome(page);
	for (const id of ['project-brief', 'budget']) {
		await page.getByRole('button', { name: 'Create', exact: true }).click();
		await page.getByRole('dialog').locator(`[data-template-id="${id}"]`).click();
		await page.waitForURL(/#\/file\//u);
		await page.locator('#tabs [data-home]').click();
	}
	await page.reload();
	const files = page.locator('#files');
	await expect(files.locator('tr')).toHaveCount(2);
	const editors = page.locator('.document-host');
	await expect(editors).toHaveCount(0);
	const origin = new URL(page.url()).origin;
	const unexpected: string[] = [];
	const note = (r: import('@playwright/test').Request) => {
		const url = new URL(r.url());
		if (url.origin !== origin || url.search || r.method() !== 'GET') unexpected.push(url.href);
	};
	context.on('request', note);
	const trigger = page.getByRole('button', { name: 'Preview saved file: Project brief.docx' });
	await trigger.press('Enter');
	const dialog = page.getByRole('dialog', { name: 'Saved file preview' });
	const rows = dialog.locator('.preview-lines');
	await expect(rows).toContainText('household item', { timeout: 25000 });
	await expect(dialog.getByRole('heading', { name: 'Project brief.docx' })).toBeVisible();
	await expect(editors).toHaveCount(0);
	await page.keyboard.press('ArrowRight');
	await expect(dialog.getByRole('heading', { name: 'Monthly budget.xlsx' })).toBeVisible();
	await expect(rows).toContainText('Groceries', { timeout: 25000 });
	await expect(editors).toHaveCount(0);
	await page.keyboard.press('Escape');
	await expect(trigger).toBeFocused();
	await page.getByRole('button', { name: 'Grid view' }).click();
	await page.setViewportSize({ width: 390, height: 800 });
	await page.getByRole('button', { name: 'Preview saved file: Monthly budget.xlsx' }).click();
	await expect(rows).toContainText('Groceries', { timeout: 25000 });
	expect(await dialog.evaluate((d) => d.scrollWidth <= d.clientWidth)).toBe(true);
	await rows.getByRole('button').last().focus();
	await expect(dialog.getByRole('heading', { name: 'Monthly budget.xlsx' })).toBeInViewport();
	await expect(dialog.getByRole('button', { name: 'Open file', exact: true })).toBeInViewport();
	expect(await axeViolations(page)).toEqual([]);
	context.off('request', note);
	expect(unexpected).toEqual([]);
	await rows.getByRole('button', { name: /Groceries/u }).press('Enter');
	await expect(dialog).toBeHidden();
	await page.waitForURL(/#\/file\//u);
	await expect(editors).toHaveCount(1);
	await expect
		.poll(() =>
			page
				.locator('xlsx-editor')
				.evaluate(
					(e) =>
						(e as HTMLElement & { getToolbarProps(): { activeCell: string } }).getToolbarProps()
							.activeCell,
				),
		)
		.toBe('A6');
	await expect(page.locator('#tabs')).not.toContainText('•');
});

test('a failed preview still offers the editor and keeps the library unchanged', async ({
	page,
	context,
}) => {
	await openHome(page);
	await page.locator('#quick-create [data-create=docx]').click();
	await page.waitForURL(/#\/file\//u);
	await page.locator('#tabs [data-home]').click();
	await page.reload();
	await context.route(/\/suite-assets\/content-search-worker-[\w-]+\.js$/u, (route) =>
		route.abort(),
	);
	await page.setViewportSize({ width: 355, height: 740 });
	await page.getByRole('button', { name: 'File actions: Document 1.docx' }).press('Enter');
	await page.getByRole('menuitem', { name: 'Preview saved file' }).press('Enter');
	const dialog = page.getByRole('dialog', { name: 'Saved file preview' });
	await expect(dialog.getByRole('status')).toHaveText(/unavailable/u, { timeout: 25000 });
	await expect(dialog.getByRole('button', { name: 'Next file' })).toBeHidden();
	await expect(page.locator('#files tr')).toHaveCount(1);
	await dialog.getByRole('button', { name: 'Open file' }).press('Enter');
	await expect(page.locator('docx-editor .ProseMirror').first()).toBeVisible();
});
