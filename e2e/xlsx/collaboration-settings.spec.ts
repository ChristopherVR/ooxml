import { expect, test, type Page } from '@playwright/test';
import {
	clickRibbonControl,
	editor,
	goToCell,
	grid,
	newWorkbook,
	openSample,
	pageErrors,
	part,
	ribbon,
} from './helpers';

/** Shares the open workbook over a BroadcastChannel room, as collaboration.spec.ts does. */
async function startSharing(page: Page, name: string, room: string) {
	await editor(page).evaluate((node, author) => {
		(node as unknown as { authorName: string }).authorName = author;
	}, name);
	await part(page, 'ribbon').locator('office-ui-ribbon-actions [part="share"]').click();
	const dialog = editor(page).locator('office-ui-share-dialog');
	await dialog.getByLabel('Session name').fill(room);
	await dialog.getByRole('button', { name: 'Start sharing', exact: true }).click();
	await expect(dialog.getByRole('button', { name: 'Stop sharing', exact: true })).toBeVisible();
	await dialog.locator('.actions').getByRole('button', { name: 'Close', exact: true }).click();
}

interface View {
	freeze?: { rows: number; cols: number };
	showGridLines: boolean;
}

const view = (page: Page) =>
	editor(page).evaluate(
		(node) =>
			(node as unknown as { workbook: { sheets: { view: View }[]; activeSheet: number } }).workbook
				.sheets[0]!.view,
	);

const people = (page: Page) =>
	editor(page).evaluate(
		(node) =>
			(node as unknown as { collaborationState: { people: unknown[] } }).collaborationState.people
				.length,
	);

async function command(page: Page, tab: string, id: string) {
	await ribbon(page).getByRole('tab', { name: tab, exact: true }).click();
	// A command can sit on more than one tab; take the one the open tab shows.
	await clickRibbonControl(page, ribbon(page).locator(`[data-command="${id}"]:visible`).first());
}

for (const [host, guest] of [
	['react', 'vanilla'],
	['vue', 'svelte'],
] as const)
	test(`${host} and ${guest} share frozen panes and gridlines, undo stays per user`, async ({
		context,
	}) => {
		const room = `e2e-settings-${host}-${Date.now().toString(36)}`;
		const ada = await context.newPage();
		const bob = await context.newPage();
		const errors = [pageErrors(ada), pageErrors(bob)];
		await openSample(ada, host);
		await startSharing(ada, 'Ada', room);
		await newWorkbook(bob, guest);
		await startSharing(bob, 'Bob', room);
		await expect.poll(() => people(ada)).toBe(2);
		await expect.poll(() => people(bob)).toBe(2);
		await expect(part(bob, 'sheet-tabs')).toContainText('Sales');

		// The sample's own frozen panes reached Bob with the workbook.
		const original = (await view(ada)).freeze;
		await expect.poll(async () => (await view(bob)).freeze).toEqual(original);

		// Ada freezes the first column; Bob hides the gridlines at the same time.
		await goToCell(ada, 'B2');
		await ribbon(ada).getByRole('tab', { name: 'View', exact: true }).click();
		await ribbon(ada).getByRole('button', { name: 'Freeze Panes', exact: true }).click();
		await editor(ada).getByRole('menuitem', { name: 'Freeze First Column', exact: true }).click();
		await command(bob, 'View', 'page.gridlines-view');
		for (const page of [ada, bob]) {
			await expect.poll(async () => (await view(page)).freeze).toEqual({ rows: 0, cols: 1 });
			await expect.poll(async () => (await view(page)).showGridLines).toBe(false);
			await expect(editor(page).locator('.xg-freeze-v')).toBeVisible();
		}

		// Ada's undo restores the sample's panes for both; Bob's gridlines stay hidden.
		await grid(ada).focus();
		await ada.keyboard.press('Control+Z');
		for (const page of [ada, bob]) {
			await expect.poll(async () => (await view(page)).freeze).toEqual(original);
			expect((await view(page)).showGridLines).toBe(false);
		}
		expect(errors.flat()).toEqual([]);
	});
