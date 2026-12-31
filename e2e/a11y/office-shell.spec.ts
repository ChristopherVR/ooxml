/**
 * The workspace around an open document: the sidebar is a rail of icons with the document's width,
 * the editor's status bar is the only footer, and the title bar holds the one way into the
 * assistant (Home has its ask box and Chat is the assistant itself).
 */
import type { Page } from '@playwright/test';
import { axeViolations } from './support/axe';
import {
	expect,
	openDocument,
	openHome,
	openSurface,
	settle,
	test,
	type Mode,
	type Product,
} from './support/suite';

const sidebar = (page: Page) => page.locator('.workspace-sidebar');
const toggle = (page: Page) => page.getByRole('button', { name: 'Workspace sidebar', exact: true });
const tip = (page: Page) => page.locator('.sidebar-tip');
const assistant = (page: Page) => page.locator('#assistant-toggle');
const width = async (page: Page, selector: string) =>
	(await page.locator(selector).first().boundingBox())!.width;
const RAIL = 60;

const RIBBONS: Record<Product, string> = {
	docx: 'docx-editor office-ui-ribbon',
	xlsx: 'xlsx-editor office-ui-ribbon',
	pptx: '.document-host .pptxv-ribbon',
	vsdx: 'visio-viewer office-ui-ribbon',
};

test.describe('the sidebar beside a document', () => {
	test.use({ viewport: { width: 1440, height: 900 } });

	for (const product of ['docx', 'xlsx', 'pptx', 'vsdx'] as const)
		test(`is a rail of icons in ${product}, and expanding it refits the editor`, async ({
			page,
		}) => {
			await openHome(page);
			await expect(toggle(page)).toBeHidden();
			const full = await width(page, '.workspace-sidebar');
			expect(full).toBeGreaterThan(200);
			await openDocument(page, product);
			expect(await width(page, '.workspace-sidebar')).toBe(RAIL);
			await expect(toggle(page)).toHaveAttribute('aria-expanded', 'false');
			const host = page.locator('.document-host:not([hidden])');
			await host.evaluate((node) => {
				(node as HTMLElement & { kept?: boolean }).kept = true;
				(globalThis as { resizes?: number }).resizes = 0;
				addEventListener('resize', () => (globalThis as { resizes?: number }).resizes!++);
			});
			await toggle(page).click();
			await expect(toggle(page)).toHaveAttribute('aria-expanded', 'true');
			expect(await width(page, '.workspace-sidebar')).toBe(full);
			// The ribbon takes the new width, in the same editor, and window listeners hear of it.
			await expect.poll(() => width(page, RIBBONS[product])).toBeLessThanOrEqual(1440 - full);
			await expect
				.poll(() => page.evaluate(() => (globalThis as { resizes?: number }).resizes))
				.toBe(1);
			await toggle(page).click();
			await expect.poll(() => width(page, RIBBONS[product])).toBeGreaterThan(1440 - RAIL - 40);
			expect(await host.evaluate((node) => (node as HTMLElement & { kept?: boolean }).kept)).toBe(
				true,
			);
		});

	test('keeps every name, marks the open app and leaves Home, Chat and Teams in full', async ({
		page,
	}) => {
		await openHome(page);
		await expect(sidebar(page)).toBeVisible();
		const names = () =>
			sidebar(page)
				.locator('button:not(#sidebar-toggle):visible, a:visible')
				.evaluateAll((items) =>
					items.map((item) => item.textContent!.replace(/\s+/gu, ' ').trim()),
				);
		const before = await names();
		const places = () =>
			sidebar(page)
				.locator('#rail :is(.ui-icon, .app-badge)')
				.evaluateAll((icons) =>
					icons.map((icon) => {
						const { x, y } = icon.getBoundingClientRect();
						return [Math.round(x), Math.round(y)];
					}),
				);
		const icons = await places();
		await page.locator('#quick-create [data-create=docx]').click();
		await expect(page.locator('docx-editor .ProseMirror').first()).toBeVisible({ timeout: 60_000 });
		expect(await width(page, '.workspace-sidebar')).toBe(RAIL);
		expect(await names()).toEqual(before);
		// The icons stay where the full sidebar has them.
		expect(await places()).toEqual(icons);
		for (const name of ['Home', 'Chat', 'Favourites', 'Templates', 'Excel', 'Documentation'])
			await expect(
				sidebar(page)
					.getByRole('button', { name, exact: true })
					.or(sidebar(page).getByRole('link', { name, exact: true })),
			).toBeInViewport();
		await expect(page.locator('#rail [aria-current=true]')).toHaveAccessibleName('Word');
		for (const selector of ['#rail [data-chat]', '#rail [data-teams]', '#rail [data-home]']) {
			await page.locator(selector).click();
			await expect.poll(() => width(page, '.workspace-sidebar')).toBeGreaterThan(200);
			await expect(toggle(page)).toBeHidden();
			await expect(page.locator(selector)).toHaveAttribute('aria-current', 'true');
			await page.getByRole('tab', { name: /Document 1\.docx/u }).click();
			await expect.poll(() => width(page, '.workspace-sidebar')).toBe(RAIL);
		}
	});

	test('keeps the choice for the profile across a reload, and only beside documents', async ({
		page,
	}) => {
		await openHome(page);
		await page.locator('#quick-create [data-create=xlsx]').click();
		await expect(page.locator('xlsx-editor')).toBeVisible({ timeout: 60_000 });
		await toggle(page).press('Enter');
		await expect(toggle(page)).toBeFocused();
		await expect(toggle(page)).toHaveAttribute('aria-expanded', 'true');
		expect(await page.evaluate(() => localStorage.getItem('ooxml-suite-sidebar-default'))).toBe(
			'full',
		);
		await page.reload();
		await expect(page.locator('xlsx-editor')).toBeVisible({ timeout: 60_000 });
		await expect(toggle(page)).toHaveAttribute('aria-expanded', 'true');
		expect(await width(page, '.workspace-sidebar')).toBeGreaterThan(200);
		// Another profile starts with the rail.
		await page.evaluate(() => {
			const key = 'ooxml-suite-profiles-v1';
			const state = JSON.parse(localStorage.getItem(key)!);
			state.profiles.push({ ...state.profiles[0], id: 'second', name: 'Second' });
			state.active = 'second';
			localStorage.setItem(key, JSON.stringify(state));
		});
		await openHome(page);
		await page.reload();
		await page.locator('#quick-create [data-create=xlsx]').click();
		await expect(page.locator('xlsx-editor')).toBeVisible({ timeout: 60_000 });
		await expect(toggle(page)).toHaveAttribute('aria-expanded', 'false');
	});

	test('works from the keyboard: tooltips on focus, menus and a way out', async ({ page }) => {
		await openHome(page);
		await page.locator('#quick-create [data-create=docx]').click();
		await expect(page.locator('docx-editor .ProseMirror').first()).toBeVisible({ timeout: 60_000 });
		const switcher = sidebar(page).locator('.workspace-switch');
		await page.locator('.suite-header #profile-toggle').focus();
		await page.keyboard.press('Tab');
		await expect(switcher).toBeFocused();
		await expect(tip(page)).toHaveText('Switch workspace: Personal workspace');
		await page.keyboard.press('Tab');
		await expect(page.locator('#rail [data-home]')).toBeFocused();
		await expect(tip(page)).toHaveText('Home');
		await page.keyboard.press('Escape');
		await expect(tip(page)).toBeHidden();
		await page.locator('#rail [data-teams]').focus();
		await page.keyboard.press('Shift+Tab');
		await page.keyboard.press('Tab');
		await expect(tip(page)).toHaveText('Teams · Beta');
		for (const [button, menu, label] of [
			['.workspace-switch', '#workspace-menu', 'Switch workspace: Personal workspace'],
			['#storage-toggle', '#storage-menu', 'Storage and folders'],
		] as const) {
			await page.locator(button).hover();
			await expect(tip(page)).toHaveText(label);
			await page.locator(button).press('Enter');
			await expect(tip(page)).toBeHidden();
			await expect(page.locator(menu)).toBeInViewport({ ratio: 1 });
			expect((await page.locator(menu).boundingBox())!.x).toBeGreaterThan(RAIL);
			await page.keyboard.press('Escape');
			await expect(page.locator(button)).toBeFocused();
		}
		await toggle(page).hover();
		await expect(tip(page)).toHaveText('Expand the sidebar');
	});

	test('does not appear in a standalone app or in the phone drawer', async ({ page }) => {
		await page.goto('/apps/word/');
		await page.locator('#quick-create [data-create=docx]').click();
		await expect(page.locator('docx-editor .ProseMirror').first()).toBeVisible({ timeout: 60_000 });
		await expect(sidebar(page)).toBeHidden();
		await openDocument(page, 'docx');
		await page.setViewportSize({ width: 390, height: 844 });
		await page.locator('#launcher-toggle').click();
		await expect.poll(() => width(page, '.workspace-sidebar')).toBeGreaterThan(200);
		await expect(sidebar(page).getByText('Favourites')).toBeInViewport();
		await expect(toggle(page)).toBeHidden();
	});
});

test.describe('the status line in a document', () => {
	const status = (page: Page) => page.locator('footer.statusbar #status');
	const box = (page: Page) => status(page).boundingBox();

	test('leaves the editor the only footer, and says what the document bar does not', async ({
		page,
	}) => {
		await openHome(page);
		await expect(page.locator('#workspace-status')).toBeVisible();
		await openDocument(page, 'docx');
		await expect(page.locator('#workspace-status')).toBeHidden();
		const editor = (await page.locator('docx-editor').boundingBox())!;
		expect(Math.round(editor.y + editor.height)).toBe(page.viewportSize()!.height);
		// Announced, one pixel large.
		await expect(status(page)).toHaveRole('status');
		await expect(status(page)).toHaveText(/^(?:Ready|Local)/u);
		expect((await box(page))!.width).toBeLessThanOrEqual(1);
		await expect(page.locator('#save-state')).toHaveText('Saved to this device');
		await page.locator('docx-editor .ProseMirror').first().click();
		await page.keyboard.type('Q');
		await expect(page.locator('#save-state')).toHaveText('Unsaved changes');
		await page.keyboard.press('Control+s');
		await expect(status(page)).toHaveText('Saved to this device');
		await expect(page.locator('#save-state')).toHaveText('Saved to this device');
		expect((await box(page))!.width, 'the bar shows it already').toBeLessThanOrEqual(1);

		// A command that went away under the finder: only the status line says so.
		await page.keyboard.press('Alt+q');
		await page.getByRole('combobox', { name: 'Search commands' }).fill('rename');
		await page.evaluate(
			() => ((document.getElementById('rename') as HTMLButtonElement).hidden = true),
		);
		await page.keyboard.press('Enter');
		await expect(status(page)).toHaveText('That command is no longer available.');
		await expect(status(page)).toHaveAttribute('data-notice', 'message');
		await expect(status(page)).toBeInViewport({ ratio: 1 });
		expect((await box(page))!.width).toBeGreaterThan(150);
		await expect(status(page)).not.toHaveAttribute('data-notice', /.+/u, { timeout: 15_000 });
		await expect(status(page)).toHaveText('That command is no longer available.');
	});

	test('a failed save stays on screen with the unsaved state', async ({ page }) => {
		await openDocument(page, 'docx');
		await page.locator('docx-editor .ProseMirror').first().click();
		await page.keyboard.type('Q');
		await page.evaluate(() => {
			IDBObjectStore.prototype.put = () => {
				throw new DOMException('Full', 'QuotaExceededError');
			};
		});
		await page.keyboard.press('Control+s');
		await expect(page.locator('#workspace-errors li').first()).toBeInViewport({ ratio: 1 });
		await expect(page.locator('#save-state')).toHaveText('Unsaved changes');
		await expect(page.locator('#save-state')).toBeInViewport({ ratio: 1 });
	});

	for (const [size, viewport] of Object.entries({
		tablet: { width: 768, height: 1024 },
		phone: { width: 320, height: 740 },
	}))
		for (const layout of ['simple', 'office'] as const)
			test.describe(`${layout} layout on a ${size}`, () => {
				test.use({ viewport, layout, hasTouch: true });
				for (const product of ['docx', 'pptx'] as const)
					test(`${product} shows its save state on the document bar`, async ({ page }) => {
						await openDocument(page, product);
						const state = page.locator('#save-state');
						await expect(state).toHaveText('Saved to this device');
						await expect(state).toBeInViewport({ ratio: 1 });
						expect((await state.boundingBox())!.width).toBeGreaterThan(60);
						const bar = (await page.locator('.document-commandbar').boundingBox())!;
						expect(bar.x + bar.width).toBeLessThanOrEqual(viewport.width);
						await expect(page.locator('#actions-more')).toBeInViewport({ ratio: 1 });
					});
			});
});

test.describe('the way into the assistant', () => {
	test('is the title bar in a document, the ask box at Home and the page in Chat', async ({
		page,
	}) => {
		await openHome(page);
		await expect(assistant(page)).toBeHidden();
		await expect(page.locator('#home-ask-input')).toBeVisible();
		// A collection has no ask box, so it keeps the button.
		await page.locator('#rail [data-library=files]').click();
		await expect(page.locator('#home-ask')).toBeHidden();
		await expect(assistant(page)).toBeVisible();
		await openSurface(page, 'chat');
		await expect(assistant(page)).toBeHidden();

		await openDocument(page, 'docx');
		await expect(
			page.locator('.document-commandbar').getByRole('button', { name: /Ask|Assist/u }),
		).toHaveCount(0);
		await assistant(page).click();
		await expect(page.locator('#ai-input')).toBeFocused();
		await expect(assistant(page)).toHaveAttribute('aria-expanded', 'true');
		await page.locator('#ai-close').click();
		await expect(page.locator('#assistant')).toBeHidden();
		await expect(assistant(page)).toBeFocused();

		// The pane stays open on the way Home, with the button that closes it.
		await assistant(page).click();
		await page.locator('#tabs [data-home]').click();
		await expect(assistant(page)).toBeVisible();
		await page.locator('#ai-close').press('Enter');
		await expect(assistant(page)).toBeHidden();
		await expect(page.locator('#home-ask-input')).toBeFocused();
	});

	test('the command finder opens it and closing it returns to the document', async ({ page }) => {
		await openDocument(page, 'docx');
		await page.locator('docx-editor .ProseMirror').first().click();
		await page.keyboard.press('Alt+q');
		await page.getByRole('combobox', { name: 'Search commands' }).fill('assistant');
		await expect(page.getByRole('option', { name: 'Assistant', exact: true })).toHaveAttribute(
			'aria-selected',
			'true',
		);
		await page.keyboard.press('Enter');
		await expect(page.locator('#ai-input')).toBeFocused();
		await page.locator('#ai-close').press('Enter');
		await expect(page.locator('docx-editor .ProseMirror').first()).toBeFocused();
	});

	test('focus mode, whose title bar is gone, has it in the More menu', async ({ page }) => {
		await openDocument(page, 'docx');
		await page.locator('#layout-toggle').click();
		await page.locator('#actions-more').click();
		await expect(page.getByRole('menuitem', { name: 'Assistant' })).toHaveCount(0);
		await page.keyboard.press('Escape');
		await page.locator('#focus-toggle').click();
		await expect(assistant(page)).toBeHidden();
		await page.locator('#actions-more').click();
		await page.getByRole('menuitem', { name: 'Assistant' }).click();
		await expect(page.locator('#ai-input')).toBeFocused();
		await page.locator('#ai-close').press('Enter');
		await expect(page.locator('#actions-more')).toBeFocused();
	});

	test.describe('on a phone', () => {
		test.use({ viewport: { width: 320, height: 740 }, hasTouch: true, layout: 'simple' });
		test('stays in the title bar, and More has the view buttons a deck leaves no room for', async ({
			page,
		}) => {
			await openHome(page);
			await expect(assistant(page)).toBeHidden();
			await openDocument(page, 'pptx');
			await expect(assistant(page)).toBeInViewport({ ratio: 1 });
			await page.locator('#actions-more').tap();
			const menu = page.locator('#actions-menu');
			for (const name of ['Show ribbon', 'Focus on the document'])
				await expect(menu.getByRole('menuitem', { name, exact: true })).toBeVisible();
			await menu.getByRole('menuitem', { name: 'Focus on the document' }).tap();
			await expect(page.locator('.suite-header')).toBeHidden();
			await page.locator('#actions-more').tap();
			await menu.getByRole('menuitem', { name: 'Show the workspace again' }).tap();
			await expect(page.locator('.suite-header')).toBeVisible();
		});
	});
});

for (const mode of ['light', 'dark'] as Mode[])
	test.describe(`axe, ${mode}`, () => {
		test.use({ mode, layout: 'simple' });
		test('the rail, its tooltip, a notice and the open sidebar have no violations', async ({
			page,
		}) => {
			await openDocument(page, 'docx');
			await page.locator('#rail [data-home]').hover();
			await expect(tip(page)).toBeVisible();
			await page.evaluate(() => {
				const status = document.getElementById('status')!;
				status.textContent = 'Connected to OneDrive. Save updates the original file.';
				status.dataset.notice = 'message';
			});
			await settle(page);
			expect(await axeViolations(page)).toEqual([]);
			await toggle(page).click();
			await assistant(page).click();
			await expect(page.locator('#ai-input')).toBeVisible();
			await settle(page);
			expect(await axeViolations(page)).toEqual([]);
		});
	});
