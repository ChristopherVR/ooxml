import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import type { VisioViewerElement } from 'ooxml-ui/visio';
import { openDemo } from './demo-page';

test('Developer > Show ShapeSheet lists the cells and types over one', async ({ page }) => {
	const errors: string[] = [];
	page.on('pageerror', (error) => errors.push(error.message));
	await page.setViewportSize({ width: 1600, height: 1000 });
	// Options > Customize Ribbon keeps the Developer tab off until it is chosen, as Visio does.
	await page.addInitScript(() =>
		localStorage.setItem('ooxml-visio-options', JSON.stringify({ 'tab-developer': true })),
	);
	await openDemo(page);
	const viewer = page.locator('visio-viewer');
	const width = () =>
		viewer.evaluate((element) => {
			const { document, pageIndex } = (element as VisioViewerElement).controller.state;
			return document!.pages[pageIndex]!.shapes[0]!.width;
		});
	await viewer.evaluate((element) => {
		const { controller } = element as VisioViewerElement;
		const shape = controller.state.document!.pages[controller.state.pageIndex]!.shapes[0]!;
		controller.selectShape({ id: shape.id, name: shape.name });
	});
	const before = await width();
	await viewer.getByRole('tab', { name: 'Developer', exact: true }).click();
	const pane = viewer.locator('.shape-sheet-pane');
	await expect(pane).toHaveCount(0);
	await viewer.locator('[data-menu="shape-sheet"] button').first().click();
	const cell = pane.locator('input[data-cell="Width"]');
	await expect(cell).toBeVisible();

	// A bare number is refused with the reason, and the cell goes back.
	await cell.fill('3');
	await cell.press('Enter');
	await expect(pane.locator('.shape-sheet-message')).toHaveText(/^Width: .*unit/);
	await cell.fill(`${before * 2} in`);
	await cell.press('Enter');
	await expect.poll(width).toBeCloseTo(before * 2, 6);
	await expect(cell).toHaveValue(/ in$/);

	await pane.locator('.shape-sheet-view').selectOption('values');
	await expect(cell).toHaveAttribute('readonly', '');
	await pane.locator('.pane-close').click();
	await expect(pane).toBeHidden();
	expect(errors).toEqual([]);
});

test('The Developer tab is off until Options shows it', async ({ page }) => {
	await openDemo(page);
	const viewer = page.locator('visio-viewer');
	await expect(viewer.getByRole('tab', { name: 'View', exact: true })).toBeVisible();
	await expect(viewer.getByRole('tab', { name: 'Developer', exact: true })).toHaveCount(0);
});

test('A part that fails to load says so in the interface language and loads on the next try', async ({
	page,
}) => {
	await page.setViewportSize({ width: 1600, height: 1000 });
	await page.addInitScript(() =>
		localStorage.setItem('ooxml-visio-options', JSON.stringify({ 'tab-developer': true })),
	);
	await openDemo(page);
	const viewer = page.locator('visio-viewer');
	await viewer.evaluate((element) => {
		const { controller } = element as VisioViewerElement;
		element.setAttribute('locale', 'de');
		const shape = controller.state.document!.pages[controller.state.pageIndex]!.shapes[0]!;
		controller.selectShape({ id: shape.id, name: shape.name });
	});
	await viewer.getByRole('tab', { name: 'Entwicklertools', exact: true }).click();
	// The connection drops, first for the window, then for the reader the window asks for.
	let allowed = 0;
	const asked: string[] = [];
	await page.route(/\.js(?:\?|$)/, (route) => {
		asked.push(route.request().url());
		return allowed-- > 0 ? route.continue() : route.abort();
	});
	const show = viewer.locator('[data-menu="shape-sheet"] button').first();
	const sentence =
		'Ein Teil der App konnte nicht geladen werden. Überprüfen Sie die Verbindung, und versuchen Sie es erneut, oder speichern Sie Ihre Arbeit, und laden Sie die Seite neu.';
	await show.click();
	await expect(viewer.locator('footer, .status').getByText(sentence).first()).toBeAttached();
	expect(asked.length).toBeGreaterThan(0);

	const before = asked.length;
	allowed = Number.POSITIVE_INFINITY;
	await show.click();
	await expect(viewer.locator('.shape-sheet-pane input[data-cell="Width"]')).toBeVisible();
	expect(asked.length).toBeGreaterThan(before);
});

test('Rows can be added, traced and deleted, by keyboard alone', async ({ page }) => {
	await page.setViewportSize({ width: 1600, height: 1000 });
	await page.addInitScript(() =>
		localStorage.setItem('ooxml-visio-options', JSON.stringify({ 'tab-developer': true })),
	);
	await openDemo(page);
	await page.locator('#file').setInputFiles({
		name: 'cells.vsdx',
		mimeType: 'application/vnd.ms-visio.drawing',
		buffer: readFileSync(
			new URL('../../src/core/visio/__fixtures__/sheet-values-original.vsdx', import.meta.url),
		),
	});
	const viewer = page.locator('visio-viewer');
	await expect(page.locator('#file-name')).toHaveText('cells.vsdx');
	await viewer.evaluate((element) => {
		const { controller } = element as VisioViewerElement;
		controller.selectShape({ id: '2', name: 'Shape 2' });
	});
	await viewer.getByRole('tab', { name: 'Developer', exact: true }).click();
	await viewer.locator('[data-menu="shape-sheet"] button').first().click();
	const pane = viewer.locator('.shape-sheet-pane');
	await pane.getByLabel('Name of the new row').fill('Paint');
	await page.keyboard.press('Enter');
	const paint = pane.locator('input[data-cell="User.Paint"]');
	await expect(paint).toBeFocused();
	await paint.fill('IF(Width>2 in,RGB(255,200,0),RGB(0,200,255))');
	await page.keyboard.press('Enter');
	await expect(viewer.locator('.shape-sheet-pane [aria-busy]')).toHaveCount(0);
	await expect(paint).toHaveJSProperty('defaultValue', await paint.inputValue());
	const fill = pane.locator('input[data-cell="FillForegnd"]');
	await fill.fill('User.Paint');
	await page.keyboard.press('Enter');
	const color = () =>
		viewer.evaluate(
			(element) =>
				(element as VisioViewerElement).document!.pages[0]!.shapes.find(({ id }) => id === '2')!
					.style.fill,
		);
	await expect.poll(color).toBe('#ffc800');
	await pane.locator('input[data-cell="Width"]').fill('1.5 in');
	await page.keyboard.press('Enter');
	await expect.poll(color).toBe('#00c8ff');

	await paint.focus();
	await pane.getByRole('button', { name: 'Trace cell' }).press('Enter');
	await expect(pane.locator('.shape-sheet-trace')).toContainText('User.Paint reads: Width');
	await expect(pane.locator('.shape-sheet-trace')).toContainText('by: FillForegnd');
	await expect(fill).toHaveAttribute('data-trace', 'reader');
	await page.screenshot({ path: test.info().outputPath('trace.png') });
	// The fill reads the row, so it stays.
	await pane.getByRole('button', { name: 'Delete row' }).press('Enter');
	await expect(pane.locator('.shape-sheet-message')).toHaveText(/A formula reads this row/);
	await expect(paint).toBeVisible();
});
