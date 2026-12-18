import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import { parseVsdx } from 'ooxml-core/visio';
import type { VisioViewerElement } from 'ooxml-ui/visio';
import { openDemo } from './demo-page';

/** Drawings Visio 16 saved, with two rule sets of their own. */
const drawing = (name: string) =>
	readFileSync(
		new URL(`../../src/core/visio/__fixtures__/validation-${name}.vsdx`, import.meta.url),
	);

test("Check Diagram runs a drawing's own rules, ignores and imports rule sets, and saves", async ({
	page,
}) => {
	const errors: string[] = [];
	page.on('pageerror', (error) => errors.push(error.message));
	await page.setViewportSize({ width: 1600, height: 1000 });
	await openDemo(page);
	const viewer = page.locator('visio-viewer');
	await page.locator('#file').setInputFiles({
		name: 'Rules.vsdx',
		mimeType: 'application/vnd.ms-visio.drawing',
		buffer: drawing('import-before'),
	});
	await expect(page.locator('#file-name')).toHaveText('Rules.vsdx');
	const worker = page.waitForEvent('worker', (item) => /rules-worker/.test(item.url()));
	await viewer.getByRole('tab', { name: 'Process', exact: true }).click();
	await viewer.locator('[command="check-diagram"] button').first().click();
	await worker;
	const own = viewer.locator('.issues-pane [data-issue-id^="stored:"]');
	const summary = viewer.locator('.issues-summary');
	await expect(summary).toHaveText(/issues?\.$/);
	await expect(own).toHaveCount(2);
	await expect(own.first()).not.toContainText('Saved earlier');

	// Ignore an issue from the keyboard; it stays ignored in the file.
	await own.first().focus();
	await page.keyboard.press('Enter');
	const ignore = viewer.locator('.issues-ignore-issue');
	await expect(ignore).toBeEnabled();
	await ignore.focus();
	await page.keyboard.press('Enter');
	await expect(own).toHaveCount(1);
	await expect(summary).toHaveText(/1 ignored\.$/);

	// Import Rules From: the set with the same name is replaced, and the drawing is checked again.
	await viewer.locator('[data-menu="check-diagram"] button').nth(1).click();
	const chooser = page.waitForEvent('filechooser');
	await viewer.locator('[command="import-rules"] button').click();
	await (
		await chooser
	).setFiles({
		name: 'House.vsdx',
		mimeType: 'application/vnd.ms-visio.drawing',
		buffer: drawing('ignore-checked'),
	});
	// The viewer refuses to export while the import or the check after it is being applied.
	await expect(async () => {
		const bytes = await viewer.evaluate((element) => [
			...(element as VisioViewerElement).controller.exportVsdx().bytes,
		]);
		const { validation } = await parseVsdx(Uint8Array.from(bytes));
		expect(validation!.ruleSets!.map((set) => set.nameU)).toEqual(['Keep', 'One', 'Two']);
	}).toPass({ timeout: 10_000 });
	expect(errors).toEqual([]);
});

test('A shape Visio flagged can be deleted, and its issues go and come back with it', async ({
	page,
}) => {
	await openDemo(page);
	const viewer = page.locator('visio-viewer');
	await page.locator('#file').setInputFiles({
		name: 'Flagged.vsdx',
		mimeType: 'application/vnd.ms-visio.drawing',
		buffer: drawing('import-before'),
	});
	await expect(page.locator('#file-name')).toHaveText('Flagged.vsdx');
	const saved = async () => {
		const bytes = await viewer.evaluate((element) => [
			...(element as VisioViewerElement).controller.exportVsdx().bytes,
		]);
		const { pages, validation } = await parseVsdx(Uint8Array.from(bytes));
		return [pages[0]!.shapes.length, validation!.issues?.length ?? 0];
	};
	expect(await saved()).toEqual([1, 2]);
	await viewer.evaluate((element) =>
		(element as VisioViewerElement).controller.selectShape({ id: '1', name: '' }),
	);
	await viewer.locator('.viewport').focus();
	await page.keyboard.press('Delete');
	await expect(async () => expect(await saved()).toEqual([0, 0])).toPass({ timeout: 10_000 });
	await page.keyboard.press('Control+z');
	await expect(async () => expect(await saved()).toEqual([1, 2])).toPass({ timeout: 10_000 });
});
