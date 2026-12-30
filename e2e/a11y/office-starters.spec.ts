import { expect, openHome, test } from './support/suite';

const apps = [
	{ app: 'Word', blank: 'Document', featured: 'Project brief', other: 'Meeting notes' },
	{ app: 'Excel', blank: 'Workbook', featured: 'Monthly budget', other: 'Invoice' },
	{ app: 'PowerPoint', blank: 'Presentation', featured: 'Project update', other: 'Pitch deck' },
	{ app: 'Visio', blank: 'Drawing', featured: 'Swimlane flowchart', other: 'Organisation chart' },
];

test('the blank file target stays in place from opening Home through pointing at it', async ({
	page,
}) => {
	await page.setViewportSize({ width: 390, height: 700 });
	await page.emulateMedia({ reducedMotion: 'no-preference' });
	await openHome(page);
	const create = page.locator('#quick-create [data-create="docx"]');
	await expect(create).toBeInViewport();
	const initial = await create.boundingBox();
	await create.hover();
	await create.evaluate(async (button) => {
		await Promise.allSettled(button.getAnimations().map((animation) => animation.finished));
	});
	expect(await create.boundingBox()).toEqual(initial);
});

test('Home names a starter from each app and the gallery handles keyboard use on a phone', async ({
	page,
}) => {
	await page.setViewportSize({ width: 390, height: 700 });
	await openHome(page);
	const featured = page.getByRole('region', { name: 'Start from a template' });
	for (const item of apps)
		await expect(
			featured.getByRole('button', { name: `${item.featured} ${item.app}`, exact: true }),
		).toBeVisible();
	const all = featured.getByRole('button', { name: 'All templates' });
	await all.press('Enter');

	const dialog = page.getByRole('dialog', { name: 'Create a file' });
	await expect(dialog.getByRole('heading', { name: 'Templates' })).toBeVisible();
	await expect(dialog.getByRole('button', { name: 'Close dialog' })).toBeFocused();
	expect(await dialog.evaluate((element) => element.scrollWidth <= element.clientWidth)).toBe(true);
	for (const item of apps)
		for (const title of [item.featured, item.other])
			await expect(dialog.getByRole('button', { name: `${title} ${item.app}` })).toBeVisible();
	await dialog.getByRole('button', { name: 'Drawing Visio' }).focus();
	await page.keyboard.press('Tab');
	await expect(dialog.getByRole('button', { name: 'Try a sample project' })).toBeFocused();
	await page.keyboard.press('Tab');
	await expect(dialog.getByRole('button', { name: 'Project brief Word' })).toBeFocused();
	await page.keyboard.press('Escape');
	await expect(dialog).toBeHidden();
	await expect(all).toBeFocused();
});

test('choosing an app scopes both Home and the template gallery to that app', async ({ page }) => {
	await openHome(page);
	const rail = page.getByRole('navigation', { name: 'Workspace navigation' });
	const featured = page.getByRole('region', { name: 'Start from a template' });
	const dialog = page.getByRole('dialog', { name: 'Create a file' });
	for (const { app, blank, featured: first, other } of apps) {
		await rail.getByRole('button', { name: app }).click();
		await expect(featured.locator('[data-template-id]')).toHaveCount(2);
		for (const title of [first, other])
			await expect(featured.getByRole('button', { name: `${title} ${app}` })).toBeVisible();
		await featured.getByRole('button', { name: `${app} templates`, exact: true }).press('Enter');
		await expect(dialog.locator('[data-template-id]')).toHaveCount(2);
		await expect(dialog.getByRole('button', { name: 'Try a sample project' })).toHaveCount(0);
		await expect(dialog.locator('[data-create]')).toHaveCount(1);
		await expect(dialog.getByRole('button', { name: `${blank} ${app}` })).toBeVisible();
		for (const title of [first, other])
			await expect(dialog.getByRole('button', { name: `${title} ${app}` })).toBeVisible();
		await page.keyboard.press('Escape');
		await expect(dialog).toBeHidden();
	}
});

test('a double-click creates one Word file and the next use makes a separately named copy', async ({
	page,
}) => {
	await openHome(page);
	const featured = page.getByRole('region', { name: 'Start from a template' });
	const dialog = page.getByRole('dialog', { name: 'Create a file' });
	const names = ['Project brief.docx', 'Project brief 2.docx'];
	for (const [index, name] of names.entries()) {
		if (index === 0) {
			await featured.getByRole('button', { name: 'Project brief Word' }).dblclick();
		} else {
			await page.getByRole('button', { name: 'Templates', exact: true }).press('Enter');
			await dialog.getByRole('button', { name: 'Project brief Word' }).press('Enter');
		}
		const file = page.getByRole('region', { name, exact: true });
		await expect(file.getByRole('cell', { name: 'Confirm venue and tool list' })).toBeVisible({
			timeout: 60_000,
		});
		await page.locator('#tabs').getByRole('tab', { name: 'Home', exact: true }).click();
		await expect(page.getByRole('button', { name: `Download ${name}` })).toBeVisible();
	}
	await page.reload();
	await expect(page.getByRole('button', { name: /^Download Project brief/u })).toHaveCount(2);
	for (const name of names)
		await expect(page.getByRole('button', { name: `Download ${name}` })).toBeVisible();
});

test('an Excel invoice opens with populated cells', async ({ page }) => {
	await openHome(page);
	await page.getByRole('button', { name: 'Create', exact: true }).press('Enter');
	const gallery = page.getByRole('dialog', { name: 'Create a file' });
	await gallery.getByRole('button', { name: 'Invoice Excel' }).press('Enter');
	const file = page.getByRole('region', { name: 'Invoice.xlsx', exact: true });
	await expect(file.getByRole('gridcell', { name: 'INV-0001' })).toBeVisible({ timeout: 60_000 });
	await expect(file.getByRole('textbox', { name: 'Formula Bar' })).toHaveValue('Invoice');
});

test('the PowerPoint pitch opens on a populated cover with four slides', async ({ page }) => {
	await openHome(page);
	await page.getByRole('button', { name: 'Templates', exact: true }).press('Enter');
	const gallery = page.getByRole('dialog', { name: 'Create a file' });
	await gallery.getByRole('button', { name: 'Pitch deck PowerPoint' }).press('Enter');
	const file = page.getByRole('region', { name: 'Pitch deck.pptx', exact: true });
	await expect(file.getByRole('group', { name: 'Daybreak' })).toBeVisible({ timeout: 60_000 });
	await expect(file.getByRole('button', { name: /^Go to slide /u })).toHaveCount(4);
});

test('the Visio flowchart opens with named lanes and process steps', async ({ page }) => {
	await openHome(page);
	await page.getByRole('button', { name: 'Swimlane flowchart Visio' }).press('Enter');
	const file = page.getByRole('region', { name: 'Swimlane flowchart.vsdx', exact: true });
	const chart = file.getByRole('group', { name: 'Cross-Functional Flowchart' });
	await expect(chart.getByRole('button', { name: 'Customer' })).toBeVisible({ timeout: 60_000 });
	await expect(chart.getByRole('button', { name: 'Place order' })).toBeVisible();
});
