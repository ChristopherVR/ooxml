/**
 * The keyboard contract in the suite, for Word, Excel, PowerPoint, Visio and Teams: Tab goes round
 * the page without a trap, F6 reaches every region, dialogs contain focus and give it back, and
 * saving leaves focus where it was. Tab order only exists in a real browser, so it is proved here.
 */
import { SUITE, type SuiteProduct } from './support/contracts';
import { dialogRun, focusStop, regionCycle, tabCycle } from './support/keyboard';
import { gate } from './support/known';
import { axTree, nodes } from './support/tree';
import { expect, openHome, openSurface, test } from './support/suite';

test.use({ viewport: { width: 1440, height: 900 } });

test.describe('Office popup keyboard exit', () => {
	test.beforeEach(async ({ page }) => {
		await openHome(page);
		await expect(page.locator('html[data-boot]')).toHaveCount(0);
		await page.locator('#create-row [data-create="docx"]').click();
		await expect(page.getByRole('tab', { name: /Document 1\.docx/u })).toBeVisible();
		await expect(page.locator('#status')).toHaveText(/^(?:Ready|Local|Saved)/u);
	});

	test('More actions exposes its open state and a second click dismisses it', async ({ page }) => {
		const trigger = page.getByRole('button', { name: 'More actions', exact: true });
		const menu = page.getByRole('menu', { name: 'More actions' });
		const expanded = async () =>
			nodes(await axTree(page), 'button', 'More actions')[0]?.properties.expanded;
		await trigger.click();
		await expect(menu).toBeVisible();
		await expect(menu.getByRole('menuitem').first()).toBeFocused();
		await trigger.click();
		await expect(menu).toBeHidden();
		await expect(trigger).toBeFocused();
		await expect.poll(expanded).toBe(false);
		await trigger.press('Enter');
		await expect(menu).toBeVisible();
		await expect.poll(expanded).toBe(true);
		await page.keyboard.press('Escape');
		await expect(menu).toBeHidden();
		await expect(trigger).toBeFocused();
		await expect.poll(expanded).toBe(false);
	});

	test('Tab closes document More actions and advances outside the popup', async ({ page }) => {
		const trigger = page.getByRole('button', { name: 'More actions', exact: true });
		const menu = page.locator('#actions-menu');
		await trigger.focus();
		const here = await focusStop(page, SUITE.docx);
		await page.keyboard.press('Tab');
		const next = await focusStop(page, SUITE.docx);
		expect(next.key).not.toBe(here.key);

		await trigger.focus();
		await page.keyboard.press('Enter');
		const items = menu.locator('button:not(:disabled)');
		await expect(items.first()).toBeFocused();
		await page.keyboard.press('ArrowDown');
		await expect(items.nth(1)).toBeFocused();

		await page.keyboard.press('Tab');
		await expect(menu).toBeHidden();
		await expect.poll(async () => (await focusStop(page, SUITE.docx)).key).toBe(next.key);
	});

	test('Shift+F10 opens the focused document tab menu and Escape returns to the tab', async ({
		page,
	}) => {
		const tab = page.getByRole('tab', { name: /Document 1\.docx/u });
		await expect(tab).toHaveAttribute('aria-haspopup', 'menu');
		await expect(
			page.locator('#tabs').getByRole('tab', { name: 'Home', exact: true }),
		).not.toHaveAttribute('aria-haspopup', 'menu');
		await tab.focus();
		await page.keyboard.press('Shift+F10');
		const menu = page.locator('.workspace-context-menu');
		await expect(menu.getByRole('menuitem', { name: 'Close', exact: true })).toBeFocused();
		await page.keyboard.press('Escape');
		await expect(menu).toHaveCount(0);
		await expect(tab).toBeFocused();
	});

	test('typing an initial cycles through enabled file commands without running them', async ({
		page,
	}) => {
		const tab = page.getByRole('tab', { name: /Document 1\.docx/u });
		await tab.click({ button: 'right' });
		const menu = page.locator('.workspace-context-menu');
		const close = menu.getByRole('menuitem', { name: 'Close', exact: true });
		const closeAll = menu.getByRole('menuitem', { name: 'Close all documents' });
		await expect(close).toBeFocused();
		await expect(menu.getByRole('menuitem', { name: 'Close others' })).toBeDisabled();
		await page.keyboard.press('c');
		await expect(closeAll).toBeFocused();
		await page.keyboard.press('Shift+C');
		await expect(close).toBeFocused();
		await page.keyboard.press('v');
		const versions = menu.getByRole('menuitem', { name: 'Version history' });
		await expect(versions).toBeFocused();
		await page.keyboard.press('z');
		await expect(versions).toBeFocused();
		await page.keyboard.press('Escape');
		await expect(menu).toBeHidden();
		await expect(tab).toBeVisible();
	});

	test('clicking Search outside a Home file popup keeps typing in Search', async ({ page }) => {
		await page.locator('#tabs').getByRole('tab', { name: 'Home', exact: true }).click();
		const trigger = page.getByRole('button', { name: 'File actions: Document 1.docx' });
		const menu = page.locator('.workspace-context-menu');
		const search = page.getByRole('searchbox', { name: 'Search files' });
		await trigger.click();
		await expect(menu.getByRole('menuitem').first()).toBeFocused();
		await search.click();
		await expect(menu).toHaveCount(0);
		await expect(search).toBeFocused();
		await page.keyboard.type('Document');
		await expect(search).toHaveValue('Document');
	});

	test('Shift+Tab closes a Home file popup and backs up outside the menu', async ({ page }) => {
		await page.locator('#tabs').getByRole('tab', { name: 'Home', exact: true }).click();
		const trigger = page.getByRole('button', { name: 'File actions: Document 1.docx' });
		const menu = page.locator('.workspace-context-menu');
		await trigger.focus();
		await page.keyboard.press('Enter');
		const items = menu.locator('button:not(:disabled)');
		await expect(items.first()).toBeFocused();
		await page.keyboard.press('ArrowDown');
		await expect(items.nth(1)).toBeFocused();

		await page.keyboard.press('Shift+Tab');
		await expect(menu).toBeHidden();
		await expect(
			page.getByRole('button', { name: 'Download Document 1.docx', exact: true }),
		).toBeFocused();
		await expect(page.getByRole('tab', { name: /Document 1\.docx/u })).toBeVisible();

		await trigger.focus();
		await page.keyboard.press('Enter');
		await expect(items.first()).toBeFocused();
		await page.keyboard.press('Escape');
		await expect(menu).toBeHidden();
		await expect(trigger).toBeFocused();
	});
});

test('Teams announces its tab menu and Escape returns without closing the tab', async ({
	page,
}) => {
	await openSurface(page, 'teams');
	const tab = page.locator('#tabs').getByRole('tab', { name: 'Teams', exact: true });
	await expect(tab).toHaveAttribute('aria-haspopup', 'menu');
	await tab.focus();
	await page.keyboard.press('Shift+F10');
	const menu = page.locator('.workspace-context-menu');
	await expect(menu.getByRole('menuitem', { name: 'Close', exact: true })).toBeFocused();
	await page.keyboard.press('Escape');
	await expect(menu).toHaveCount(0);
	await expect(tab).toBeFocused();
});

const unsaved = (page: import('@playwright/test').Page) =>
	page.evaluate(() =>
		Boolean(
			document
				.querySelector('#tabs [role="tab"][aria-selected="true"]')
				?.textContent?.includes('•'),
		),
	);

for (const [product, contract] of Object.entries(SUITE) as [
	SuiteProduct,
	(typeof SUITE)[SuiteProduct],
][]) {
	test.describe(`${contract.title} keyboard contract`, () => {
		test.beforeEach(async ({ page }) => {
			await openSurface(page, product);
		});

		test('Tab goes round the page without a trap and through every region', async ({ page }) => {
			await gate(`keyboard/${product}/tab`, async () => {
				const cycle = await tabCycle(page, contract);
				const trail = cycle.trail.slice(-12).join('\n');
				expect(cycle.trap, `Tab stuck on ${cycle.trap}\n${trail}`).toBeUndefined();
				expect(cycle.closed, `Tab never came back to the first stop\n${trail}`).toBe(true);
				expect([...cycle.regions].sort()).toEqual(
					expect.arrayContaining([...contract.tabRegions].sort()),
				);
			});
		});

		test('F6 and Shift+F6 reach every region and come back to the document', async ({ page }) => {
			await gate(`keyboard/${product}/f6`, async () => {
				for (const key of ['F6', 'Shift+F6'] as const) {
					const cycle = await regionCycle(page, contract, key);
					const trail = cycle.trail.join(' | ');
					expect(
						cycle.returned,
						`${key} never came back to the ${contract.document}: ${trail}`,
					).toBe(true);
					expect(cycle.order, `${key}: ${trail}`).toEqual(
						expect.arrayContaining([...contract.f6Regions]),
					);
				}
			});
		});

		test('a dialog keeps focus inside, closes on Escape and gives focus back', async ({ page }) => {
			await gate(`keyboard/${product}/dialog`, async () => {
				const run = await dialogRun(page, contract, contract.dialog);
				expect(run.focusMovedIn, 'opening the dialog moves focus into it').toBe(true);
				expect(run.escapes, 'Tab and Shift+Tab stay inside the dialog').toEqual([]);
				expect(run.closedByEscape, 'Escape closes the dialog').toBe(true);
				if (contract.dialog.returnsTo === 'opener')
					expect(run.after.id, `focus returns to ${run.before.label}, not ${run.after.label}`).toBe(
						run.before.id,
					);
				else
					expect(run.after.region, `focus returns to the ${contract.document}`).toBe(
						contract.document,
					);
			});
		});

		if (contract.edit) {
			const edit = contract.edit;
			test('saving an edit keeps keyboard focus where it was', async ({ page }) => {
				await gate(`keyboard/${product}/save`, async () => {
					await edit(page);
					await expect.poll(() => unsaved(page), 'the edit marks the document unsaved').toBe(true);
					const before = await focusStop(page, contract);
					expect(before.region).toBe(contract.document);
					// Straight away: a save asked for while the edit is still being written waits for it.
					await page.keyboard.press('Control+s');
					await expect(
						page.locator('footer.statusbar #status'),
						'Ctrl+S saves the document',
					).toHaveText('Saved to this device');
					await expect.poll(() => unsaved(page), 'the tab shows the document saved').toBe(false);
					await expect(page.locator('.document-host[aria-busy]'), 'the save is done').toHaveCount(
						0,
					);
					const after = await focusStop(page, contract);
					expect(after.key, `focus stays on ${before.label}, not ${after.label}`).toBe(before.key);
				});
			});
		}
	});
}
