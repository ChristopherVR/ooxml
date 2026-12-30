import { expect, openHome, test } from './support/suite';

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
