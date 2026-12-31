import { expect, test } from '@playwright/test';

test.beforeEach(async ({ context }) => {
	await context.route(
		(url) => /^https?:$/u.test(url.protocol) && url.hostname !== '127.0.0.1',
		(route) => route.abort(),
	);
	// A test can answer the page's file input, but not the browser's own picker.
	await context.addInitScript(() => Reflect.deleteProperty(globalThis, 'showOpenFilePicker'));
});

test('the product chooser contains keyboard focus and returns it to the launcher', async ({
	page,
}) => {
	await page.goto('/?suite');
	await expect(page.locator('[data-create="docx"]')).toBeVisible();
	const launcher = page.getByRole('button', { name: 'Open app launcher' });
	const chooseSites = page.getByRole('button', { name: 'Product sites and demos' });
	const chooser = page.getByRole('dialog', { name: /Your office, in your browser/u });
	const office = chooser.getByRole('button', { name: 'Open workspace' });
	const first = chooser.getByRole('link', { name: 'Documentation' });
	const last = chooser.getByRole('link', { name: /Teams/u });

	await launcher.press('Enter');
	await chooseSites.press('Enter');
	await expect(office).toBeFocused();
	expect(await chooser.boundingBox()).toEqual({ x: 0, y: 0, ...page.viewportSize() });

	await last.focus();
	await page.keyboard.press('Tab');
	await expect(first).toBeFocused();
	await page.keyboard.press('Shift+Tab');
	await expect(last).toBeFocused();
	await page.locator('#launcher-toggle').evaluate((opener) => opener.focus());
	await expect(last).toBeFocused();
	await page.keyboard.press('Escape');
	await expect(chooser).toBeHidden();
	await expect(launcher).toBeFocused();
	await expect(chooseSites).toBeHidden();

	await page.keyboard.press('Enter');
	await chooseSites.press('Enter');
	await chooser.getByRole('button', { name: 'Close', exact: true }).press('Enter');
	await expect(chooser).toBeHidden();
	await expect(launcher).toBeFocused();
	await expect(page.locator('[data-create="docx"]')).toBeVisible();
});

test('the narrow initial chooser still requires picking a destination', async ({ page }) => {
	await page.setViewportSize({ width: 390, height: 680 });
	await page.goto('/');
	const chooser = page.getByRole('dialog', { name: /Your office, in your browser/u });
	const office = chooser.getByRole('button', { name: 'Open workspace' });
	await expect(office).toBeFocused();
	expect(await chooser.boundingBox()).toEqual({ x: 0, y: 0, ...page.viewportSize() });
	await expect(chooser.getByRole('button', { name: 'Close', exact: true })).toHaveCount(0);
	await page.keyboard.press('Escape');
	await expect(chooser).toBeVisible();
	const theme = chooser.getByRole('button', { name: /^Switch to .* mode$/u });
	const before = await theme.getAttribute('aria-label');
	await theme.press('Enter');
	await expect(theme).not.toHaveAttribute('aria-label', before ?? '');
	await office.press('Enter');
	await expect(chooser).toBeHidden();
	await expect(page.locator('[data-create="docx"]')).toBeVisible();
});

test('the start screen opens local files through the usual conversion prompt', async ({ page }) => {
	await page.goto('/');
	const chooser = page.getByRole('dialog', { name: /Your office, in your browser/u });
	const pick = page.waitForEvent('filechooser');
	await chooser.getByRole('button', { name: 'Open file', exact: true }).press('Enter');
	const input = await pick;
	expect(await input.element().getAttribute('accept')).toContain('.tsv');
	await input.setFiles({
		name: 'Expenses.tsv',
		mimeType: 'text/tab-separated-values',
		buffer: Buffer.from('Dept\tAmount\nTravel\t345'),
	});
	await expect(chooser).toBeHidden();
	const conversion = page.getByRole('dialog', { name: 'Convert Excel file' });
	await expect(conversion.getByRole('button', { name: 'Cancel' })).toBeFocused();
	await conversion.getByRole('button', { name: 'Import converted copy' }).press('Enter');
	await expect(page.getByRole('tab', { name: /Expenses\.xlsx/u })).toBeVisible({ timeout: 60000 });
	await expect(page.locator('xlsx-editor')).toBeVisible();
	await page.getByRole('tab', { name: 'Home', exact: true }).click();
	await expect(page.locator('#files tr')).toHaveCount(1);
});

test('retrying the workspace layout keeps the file picked on the start screen', async ({
	page,
}) => {
	let attempts = 0;
	await page.route('**/panels-*.css', (route) =>
		++attempts === 1 ? route.abort() : route.continue(),
	);
	await page.goto('/');
	const start = page.getByRole('dialog', { name: /Your office, in your browser/u });
	await expect(start).toBeVisible();
	expect(attempts).toBe(0);
	const pick = page.waitForEvent('filechooser');
	await start.getByRole('button', { name: 'Open file' }).press('Enter');
	await (
		await pick
	).setFiles({
		name: 'Workshop.tsv',
		mimeType: 'text/tab-separated-values',
		buffer: Buffer.from('Item\tCost\nGloves\t75'),
	});
	const retry = page.getByRole('button', { name: 'Try again', exact: true });
	await expect(retry).toBeFocused();
	await expect(page.locator('#quick-create')).toBeHidden();
	const conversion = page.getByRole('dialog', { name: 'Convert Excel file' });
	await expect(conversion).toBeHidden();
	await retry.press('Enter');
	await expect(conversion).toContainText('Workshop.tsv');
	await expect(retry).toBeHidden();
	expect(attempts).toBe(2);
	await conversion.getByRole('button', { name: 'Cancel' }).click();
	await expect(page.locator('#quick-create')).toBeVisible();
	await expect(page.locator('#files [data-open]')).toHaveCount(0);
});

test('refreshing a project or file goes straight back to it with the start screen enabled', async ({
	page,
}) => {
	await page.goto('/');
	const start = page.getByRole('dialog', { name: /Your office, in your browser/u });
	await start.getByRole('button', { name: 'Open workspace' }).press('Enter');
	await page.locator('#rail [data-library=project]').click();
	const name = page.getByRole('textbox', { name: 'Project name' });
	await name.fill('Work plan');
	await name.press('Enter');
	await expect(page.locator('#home-title')).toHaveText('Work plan');
	const project = page.url();
	await page.locator('#project-create').click();
	await page.locator('#dialog [data-template-id="meeting-notes"]').click();
	await page.waitForURL(/#\/file\//u);
	const file = page.url();
	await page.locator('#tabs [data-home]').click();
	await expect(page).toHaveURL(project);
	await page.reload();
	await expect(page.locator('#home-title')).toHaveText('Work plan');
	await expect(start).toBeHidden();
	await expect(page.locator('#files strong')).toHaveText(['Meeting notes.docx']);
	await page.locator('#files [data-open]').click();
	await expect(page).toHaveURL(file);
	await page.reload();
	await expect(page.getByRole('tab', { name: /Meeting notes\.docx/u })).toBeVisible();
	await expect(start).toBeHidden();
	await page.goto('/');
	await expect(start).toBeVisible();
});

test('the start screen can be skipped without losing its launcher entry', async ({ page }) => {
	await page.addInitScript(() =>
		localStorage.setItem('ooxml-suite-settings', JSON.stringify({ showStart: false })),
	);
	await page.goto('/');
	await expect(page.locator('#quick-create')).toBeVisible();
	await page.reload();
	await expect(page.locator('#quick-create')).toBeVisible();
	await expect(page.locator('#start-screen')).toHaveCount(0);
	await page.locator('#launcher-toggle').click();
	await page.getByRole('button', { name: 'Product sites and demos' }).click();
	await expect(page.locator('#start-screen')).toBeVisible();
});

test('the app launcher switches between its desktop popup and mobile drawer on resize', async ({
	page,
}) => {
	await page.setViewportSize({ width: 1000, height: 800 });
	await page.goto('/?suite');
	const launcher = page.getByRole('button', { name: 'Open app launcher' });
	const popup = page.locator('#app-launcher');
	const rail = page.locator('#rail');
	await launcher.press('Enter');
	await expect(popup).toBeVisible();

	// The same button now controls the drawer, not the still-open desktop popover.
	await page.setViewportSize({ width: 390, height: 680 });
	await expect(launcher).toHaveAttribute('aria-expanded', 'false');
	await expect(popup).toBeHidden();
	await launcher.press('Enter');
	await expect(launcher).toHaveAttribute('aria-expanded', 'true');
	await expect(rail.locator('[data-home]')).toBeFocused();

	// Restore the native popover relationship. A stale drawer state masks its real state.
	await page.setViewportSize({ width: 1000, height: 800 });
	await expect(launcher).toHaveAttribute('popovertarget', 'app-launcher');
	await expect(launcher).not.toHaveAttribute('aria-expanded', /.+/u);
	await expect(popup).toBeHidden();
	await launcher.press('Enter');
	await expect(popup).toBeVisible();
	await page.keyboard.press('Escape');
	await expect(popup).toBeHidden();
});

test('leaving the mobile navigation drawer with Tab uncovers the focused destination', async ({
	page,
}) => {
	await page.setViewportSize({ width: 390, height: 680 });
	await page.goto('/?suite');
	const launcher = page.getByRole('button', { name: 'Open app launcher' });
	const sidebar = page.locator('.workspace-sidebar');
	const scrim = page.locator('#drawer-scrim');
	const storage = sidebar.getByRole('button', { name: 'Storage and folders' });
	const switcher = sidebar.locator('.workspace-switch');

	for (const [last, key] of [
		[storage, 'Tab'],
		[switcher, 'Shift+Tab'],
	] as const) {
		await launcher.press('Enter');
		await expect(scrim).toBeVisible();
		await last.focus();
		await page.keyboard.press(key);
		await expect(sidebar.locator(':focus')).toHaveCount(0);
		expect(await page.evaluate(() => document.activeElement !== document.body)).toBe(true);
		await expect(scrim).toBeHidden();
		await expect(launcher).toHaveAttribute('aria-expanded', 'false');
		await expect(launcher).not.toBeFocused();
	}
});

for (const [label, triggerId, popupId] of [
	['storage', '#storage-toggle', '#storage-menu'],
	['workspace', '.workspace-switch', '#workspace-menu'],
] as const) {
	test(`Tab into the mobile drawer's ${label} popup keeps the drawer open and Escape dismisses one layer at a time`, async ({
		page,
	}) => {
		await page.setViewportSize({ width: 390, height: 680 });
		await page.goto('/?suite');
		const launcher = page.getByRole('button', { name: 'Open app launcher' });
		const trigger = page.locator(triggerId);
		const popup = page.locator(popupId);
		await launcher.press('Enter');
		await trigger.press('Enter');
		await expect(popup).toBeVisible();
		await page.keyboard.press('Tab');
		await expect(popup.getByRole('button').first()).toBeFocused();
		await expect(launcher).toHaveAttribute('aria-expanded', 'true');

		// Escape dismisses the topmost popup first, not the navigation underneath it.
		await page.keyboard.press('Escape');
		await expect(popup).toBeHidden();
		await expect(trigger).toBeFocused();
		await expect(launcher).toHaveAttribute('aria-expanded', 'true');
		await page.keyboard.press('Escape');
		await expect(launcher).toHaveAttribute('aria-expanded', 'false');
		await expect(launcher).toBeFocused();
	});
}
