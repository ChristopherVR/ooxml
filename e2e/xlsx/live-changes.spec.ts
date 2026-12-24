// Live changes of a OneDrive workbook in the demo: what somebody else stores appears under the
// user's hands, and the user's edits are saved without a command.
import { expect, test, type Page } from '@playwright/test';
import { getCell, loadXlsx } from 'ooxml-core/xlsx';
import {
	editor,
	editorProperty,
	goToCell,
	newWorkbook,
	pageErrors,
	typeInActiveCell,
} from './helpers';
import { graphDouble, openCloudPlace, signIn } from './support/onedrive-graph';

/** The file is asked for every 15 seconds without a notification channel. */
const ARRIVES = { timeout: 40_000 };

async function openPlan(page: Page) {
	const graph = await graphDouble(page);
	await newWorkbook(page);
	await openCloudPlace(page);
	await signIn(page);
	await editor(page).locator('office-ui-cloud-files [data-view="files"]').click();
	await editor(page)
		.locator('office-ui-cloud-files [data-entry]', { hasText: 'Plan.xlsx' })
		.click();
	await expect.poll(() => editorProperty<string>(page, 'fileName')).toBe('Plan.xlsx');
	await expect(autosave(page)).toHaveAttribute('aria-checked', 'true');
	return graph;
}
const autosave = (page: Page) => editor(page).locator('office-ui-title-bar').getByRole('switch');
const cell = (page: Page, row: number, col: number) =>
	page.evaluate(
		([r, c]) => {
			const element = document.querySelector('xlsx-editor')!;
			return element.workbook!.sheets[0]!.rows.get(r!)?.get(c!)?.value ?? null;
		},
		[row, col],
	);
const stored = async (bytes: Uint8Array, row: number, col: number) =>
	getCell((await loadXlsx(bytes)).sheets[0]!, row, col)?.value ?? null;

test('changes of somebody else arrive while a cell is selected, and edits save by themselves', async ({
	page,
}) => {
	test.setTimeout(150_000);
	const errors = pageErrors(page);
	const graph = await openPlan(page);
	await goToCell(page, 'C4');
	await typeInActiveCell(page, 'mine');
	await expect.poll(() => graph.uploads.length, ARRIVES).toBe(1);
	await expect.poll(() => editorProperty<boolean>(page, 'dirty')).toBe(false);
	expect(await stored(graph.uploads[0]!.bytes, 3, 2)).toBe('mine');

	await goToCell(page, 'C4');
	const address = () => page.evaluate(() => document.querySelector('xlsx-editor')!.getSelection());
	await graph.changeRemotely('item-plan', (session) => {
		session.insertRows(0, 1, 2);
		session.setCellInput(0, 1, 0, 'theirs');
	});
	await expect.poll(() => cell(page, 1, 0), ARRIVES).toBe('theirs');
	// The selection went two rows down with its cell, and so did the undo step.
	expect(await address()).toBe('C6');
	expect(await cell(page, 5, 2)).toBe('mine');
	expect(await editorProperty<boolean>(page, 'dirty')).toBe(false);
	await expect(editor(page).locator('[data-live-updates]')).not.toBeEmpty();
	await page.keyboard.press('Control+z');
	await expect.poll(() => cell(page, 5, 2)).toBe(null);
	expect(await cell(page, 1, 0)).toBe('theirs');

	// The undo is an edit too: it is stored with the change of the others.
	await expect.poll(() => graph.uploads.length, ARRIVES).toBe(2);
	expect(await stored(graph.uploads[1]!.bytes, 1, 0)).toBe('theirs');
	expect(await stored(graph.uploads[1]!.bytes, 5, 2)).toBe(null);

	// Scrolled down, the rows on screen stay where they are when rows are inserted above them.
	await goToCell(page, 'C90');
	const scrollTop = () =>
		editor(page)
			.locator('.xg-scroller')
			.evaluate(({ scrollTop }) => Math.round(scrollTop));
	const before = await scrollTop();
	expect(before).toBeGreaterThan(500);
	await graph.changeRemotely('item-plan', (session) => {
		session.insertRows(0, 0, 3);
		session.setCellInput(0, 0, 0, 'again');
	});
	await expect.poll(() => cell(page, 0, 0), ARRIVES).toBe('again');
	expect(await address()).toBe('C93');
	expect((await scrollTop()) - before).toBeGreaterThanOrEqual(3 * 18);
	expect(errors).toEqual([]);
});

test('a locked file keeps the edit unsaved until it is free, and AutoSave can be turned off', async ({
	page,
}) => {
	test.setTimeout(150_000);
	const graph = await openPlan(page);
	graph.isLocked = true;
	await goToCell(page, 'B2');
	await typeInActiveCell(page, '42');
	const notice = editor(page).locator('[data-live-notice] > *');
	await expect(notice).toBeVisible(ARRIVES);
	expect(await editorProperty<boolean>(page, 'dirty')).toBe(true);
	expect(graph.uploads).toHaveLength(0);
	graph.isLocked = false;
	await expect.poll(() => graph.uploads.length, { timeout: 90_000 }).toBe(1);
	await expect(notice).toHaveCount(0);
	expect(await stored(graph.uploads[0]!.bytes, 1, 1)).toBe(42);

	await autosave(page).focus();
	await page.keyboard.press('Space');
	await expect(autosave(page)).toHaveAttribute('aria-checked', 'false');
	await goToCell(page, 'B3');
	await typeInActiveCell(page, '7');
	await page.waitForTimeout(5000);
	expect(graph.uploads).toHaveLength(1);
	expect(await editorProperty<boolean>(page, 'dirty')).toBe(true);
});
