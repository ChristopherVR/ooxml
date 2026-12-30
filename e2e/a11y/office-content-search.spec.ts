import { expect, openHome, settle, test } from './support/suite';
import { axeViolations } from './support/axe';

// Keep worker requests observable even if an installable version of the suite is available.
test.use({ serviceWorkers: 'block' });

const starters = [
	['project-brief', 'Project brief.docx'],
	['budget', 'Monthly budget.xlsx'],
	['project-update', 'Project update.pptx'],
	['cross-functional-flowchart', 'Swimlane flowchart.vsdx'],
] as const;

test('Home searches saved files only on request and keeps the latest query and keyboard focus', async ({
	page,
	context,
}) => {
	test.setTimeout(180_000);
	await openHome(page);
	for (const [id, name] of starters) {
		await page.getByRole('button', { name: 'Create', exact: true }).click();
		await page.getByRole('dialog').locator(`[data-template-id="${id}"]`).click();
		await expect(page.getByRole('tab', { name })).toHaveAttribute('aria-selected', 'true', {
			timeout: 60_000,
		});
		await page.waitForURL(/#\/file\//u);
		await page.locator('#tabs [data-home]').click();
		await expect(page.locator('#files .file-name strong', { hasText: name })).toBeVisible();
	}

	// Search a fresh library with no mounted editors or in-memory copies from creation.
	await page.reload();
	const files = page.locator('#files');
	const names = files.locator('.file-name strong');
	await expect(names).toHaveCount(4);
	await expect(page.locator('#tabs .file-tab')).toHaveCount(0);
	const search = page.getByRole('searchbox', { name: 'Search files' });
	const inside = page.getByRole('checkbox', { name: 'Search inside saved files' });
	const progress = page.locator('#content-progress');
	const origin = new URL(page.url()).origin;
	const unexpected: string[] = [];
	const worker = /\/suite-assets\/content-search-worker-[\w-]+\.js$/u;
	let loads = 0;
	page.on('websocket', (socket) => unexpected.push(socket.url()));
	context.on('request', (request) => {
		const url = new URL(request.url());
		if (worker.test(url.pathname)) loads++;
		if (url.origin !== origin || request.method() !== 'GET' || url.search)
			unexpected.push(request.method() + ' ' + url.href);
	});

	await search.fill('household');
	await expect(page.locator('#empty-title')).toHaveText('No matching files');
	await expect(inside).not.toBeChecked();
	await expect(progress).toBeEmpty();
	expect(loads).toBe(0);

	// Hold the first worker request until another query takes its place. No sleeps or mock results.
	let release!: () => void;
	const held = new Promise<void>((resolve) => {
		release = resolve;
	});
	await context.route(
		worker,
		async (route) => {
			await held;
			await route.continue();
		},
		{ times: 1 },
	);
	try {
		await inside.press('Space');
		await expect.poll(() => loads).toBe(1);
		await expect(files).toHaveAttribute('aria-busy', 'true');
		await expect(progress).toHaveAttribute('role', 'status');
		await expect(progress).toContainText('Searching saved copies');
		await search.fill('gRoCeRiEs');
		await expect(page.locator('#library-title')).toContainText('gRoCeRiEs');
	} finally {
		release();
	}

	async function expectHit(name: string, location: string, term: string, snippet = term) {
		await expect(files).toHaveAttribute('aria-busy', 'false', { timeout: 30_000 });
		await expect(progress).toHaveText('4 saved files checked');
		await expect(names).toHaveText([name]);
		await expect(files.locator('.match-location')).toHaveText(location);
		await expect(files.locator('.match-excerpt')).toBeVisible();
		await expect(files.locator('.match-excerpt')).toContainText(snippet);
		await expect(files.locator('.match-excerpt mark')).toHaveText(term);
		await expect(search).toBeFocused();
	}
	await expectHit('Monthly budget.xlsx', 'Budget!A6', 'Groceries');
	await search.fill('household');
	await expectHit('Project brief.docx', 'Document text', 'household', 'broken household item');
	await search.fill('reporting date');
	await expectHit('Project update.pptx', 'Slide 1 notes', 'reporting date', 'the reporting date');
	await search.fill('In stock?');
	await expectHit('Swimlane flowchart.vsdx', 'Cross-Functional Flowchart', 'In stock?');

	await search.fill('Maya Chen');
	await expect(files.locator('.match-excerpt mark')).toHaveText(['Maya Chen', 'Maya Chen']);
	await expect(files).toHaveAttribute('aria-busy', 'false');
	const checked = files.locator('[data-select]').first();
	const star = files.locator('[data-favourite]').first();
	await checked.check();
	await star.press('Enter');
	await expect(star).toHaveAttribute('aria-pressed', 'true');
	await expect(star).toBeFocused();
	await expect(checked).toBeChecked();
	await expect(page.locator('#selected-count')).toHaveText('1 selected');

	// A rename refreshes the listing. Only the other checked copy still has the same revision.
	await page.locator('#select-files').check();
	const retained = await names.last().innerText();
	await files.locator('[data-file-menu]').first().click();
	await page.getByRole('menuitem', { name: 'Rename' }).click();
	const name = page.getByRole('textbox', { name: 'File name' });
	const renamed = 'Updated ' + (await name.inputValue());
	await name.fill(renamed);
	await name.press('Enter');
	await expect(files).toContainText(renamed);
	await expect(files).toHaveAttribute('aria-busy', 'false');
	await expect(files.locator('tr:has([data-select]:checked) strong')).toHaveText([retained]);
	await expect(page.locator('#selected-count')).toHaveText('1 selected');

	// A new term can still match the same file. Its actions must not inherit an old selection.
	await search.fill('Maya');
	await expect(page.locator('#file-selection')).toBeHidden();
	await expect(files).toHaveAttribute('aria-busy', 'false');
	await expect(files.locator('[data-select]:checked')).toHaveCount(0);
	await page.getByRole('button', { name: 'Clear search' }).press('Enter');
	await expect(search).toBeFocused();
	await expect(search).toHaveValue('');
	await expect(inside).toBeHidden();
	await expect(names).toHaveCount(4);
	await expect(files.locator('mark')).toHaveCount(0);

	const previousLoads = loads;
	await search.fill('household');
	await expect(page.locator('#empty-title')).toHaveText('No matching files');
	await expect(inside).not.toBeChecked();
	await expect(progress).toBeEmpty();
	expect(loads).toBe(previousLoads);
	expect(unexpected).toEqual([]);
});

test.describe('opening a saved search result', () => {
	test.use({ layout: 'simple' });
	test('the keyboard can choose a later match without opening editors to preview the others', async ({
		page,
	}) => {
		await openHome(page);
		await page.locator('#featured-templates [data-template-id=project-update]').click();
		await page.waitForURL(/#\/file\//u);
		await page.locator('#tabs [data-home]').click();
		await page.reload();
		await page.locator('#search').fill('wOrkShop');
		await page.locator('#search-content').check();
		const matches = page.locator('#files [data-show-matches]');
		await expect(matches).toBeVisible({ timeout: 30_000 });
		await page.setViewportSize({ width: 360, height: 780 });
		await matches.press('Enter');
		const dialog = page.getByRole('dialog', { name: 'Saved file preview' });
		const list = dialog.locator('.preview-lines');
		await expect(list.locator('mark')).toHaveText(['workshop', 'Workshop']);
		await expect(list).toContainText('Repair workshop');
		await expect(list).toContainText('Workshop supplies');
		await settle(page);
		expect(await axeViolations(page)).toEqual([]);
		expect(await dialog.evaluate((d) => d.scrollWidth <= d.clientWidth)).toBe(true);
		await dialog.getByRole('button', { name: 'File overview' }).press('Enter');
		await expect(list).toContainText('Ready to open bookings', { timeout: 25000 });
		await expect(list.locator('mark')).toHaveCount(0);
		await dialog.getByRole('button', { name: 'Search matches' }).press('Enter');
		await expect(list.locator('mark')).toHaveText(['workshop', 'Workshop']);
		await expect(page.locator('#tabs .file-tab')).toHaveCount(0);
		await list.getByRole('button', { name: /Slide 3.*Workshop supplies/u }).press('Enter');
		await page.waitForURL(/#\/file\//u);
		await expect(page.locator('#doc-position')).toHaveText('Slide 3 / 4');
		await expect(page.locator('#tabs .file-tab')).not.toContainText('•');
	});

	for (const [id, name, term] of [
		['project-brief', 'Project brief.docx', 'Confirm venue and tool list'],
		['budget', 'Monthly budget.xlsx', 'Groceries'],
		['project-update', 'Project update.pptx', 'Workshop supplies'],
		['cross-functional-flowchart', 'Swimlane flowchart.vsdx', 'In stock?'],
	] as const) {
		test(`${name} opens at the first match without changing the file`, async ({ page }) => {
			if (id === 'project-brief') await page.setViewportSize({ width: 1200, height: 530 });
			await openHome(page);
			await page.locator(`#featured-templates [data-template-id="${id}"]`).click();
			await page.waitForURL(/#\/file\//u);
			const home = page.locator('#tabs [data-home]');
			await home.click();
			await page.reload();
			await page.locator('#search').fill(term);
			await page.locator('#search-content').check();
			const hit = page.locator('#files .file-name').filter({ hasText: term });
			await hit.press('Enter', { timeout: 30000 });
			await page.waitForURL(/#\/file\//u);
			const tab = page.getByRole('tab', { name });
			await expect(tab).toHaveAttribute('aria-selected', 'true');
			await expect(tab).not.toContainText('•');
			if (id === 'project-brief') {
				await expect(page.getByRole('cell', { name: term })).toBeInViewport();
			} else if (id === 'budget') {
				const sheet = page.locator('xlsx-editor');
				const activeCell = () =>
					sheet.evaluate(
						(e) =>
							(e as HTMLElement & { getToolbarProps(): { activeCell: string } }).getToolbarProps()
								.activeCell,
					);
				await expect.poll(activeCell).toBe('A6');
				await sheet.evaluate((e) =>
					(e as HTMLElement & { select(address: string): void }).select('D20'),
				);
				await page.locator('#doc-format [data-format=bold]').click();
				await expect(tab).toContainText('•');
				await home.click();
				await hit.click();
				await expect(tab).toHaveAttribute('aria-selected', 'true');
				await expect.poll(activeCell).toBe('D20');
			} else if (id === 'project-update') {
				await expect(page.locator('#doc-position')).toHaveText('Slide 3 / 4');
			} else {
				await expect
					.poll(() =>
						page
							.locator('visio-viewer')
							.evaluate((e) =>
								(
									e as HTMLElement & { controller: { state: { selectedShapes: { id: string }[] } } }
								).controller.state.selectedShapes.map((item) => item.id),
							),
					)
					.toEqual(['3']);
			}
		});
	}
});
