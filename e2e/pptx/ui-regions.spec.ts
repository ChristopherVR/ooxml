/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec, `test`/`expect` come from @playwright/test */
/**
 * Host-supplied regions and capabilities, end to end.
 *
 * `customization.regions` hands a built-in region (the inspector, the Options
 * dialog body, a File tab page, ...) to the host as an empty container, and
 * `capabilities` switch whole abilities off. The decisions and the mount
 * lifecycle are shared (`render/customization/customization-regions.ts`); this
 * spec catches the failure the unit suites cannot see, a binding that never
 * renders the host container in the region's place.
 *
 * Renderers are functions, which a URL cannot carry, so each test installs
 * them through the live component handle every demo exposes as
 * `window.__pptxViewer` (`setRegion`, `addBackstagePage`, `setCapability`).
 *
 * Run: PPTX_E2E_PORT_OFFSET=600 bunx playwright test ui-regions --project=react
 */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import {
	loadDeck,
	openRibbonTab,
	ribbon,
	SAMPLE_DECK,
	selectElement,
	slideElements,
} from './support/deck';
import { openOptionsDialog, optionsAction, optionsCategory } from './support/settings-dialog';

test.use({ viewport: { width: 1440, height: 900 } });

type RegionContext = {
	region: string;
	canEdit: boolean;
	selectedElementIds: readonly string[];
	setOption?: unknown;
};
type HandleWindow = {
	__pptxViewer?: Record<string, (...args: unknown[]) => void>;
};

async function handleReady(page: Page): Promise<void> {
	await page.waitForFunction(
		() => typeof (window as HandleWindow).__pptxViewer?.setRegion === 'function',
	);
}

/**
 * Replace `region` with a mount function that prints its context into the
 * container, so the test reads what the binding delivered.
 */
async function replaceWithProbe(page: Page, region: string): Promise<void> {
	await handleReady(page);
	await page.evaluate((id) => {
		const print = (el: HTMLElement, ctx: RegionContext) => {
			el.dataset.testRegion = ctx.region;
			el.dataset.testCanEdit = String(ctx.canEdit);
			el.dataset.testSelected = String(ctx.selectedElementIds.length);
			el.dataset.testHasSetOption = String(typeof ctx.setOption === 'function');
			el.textContent = `Host ${ctx.region}`;
		};
		(window as HandleWindow).__pptxViewer?.setRegion?.(
			id,
			(container: HTMLElement, context: RegionContext) => {
				const probe = document.createElement('div');
				probe.className = 'test-region-probe';
				container.append(probe);
				print(probe, context);
				return { update: (next: RegionContext) => print(probe, next) };
			},
		);
	}, region);
}

const probe = (page: Page, region: string) =>
	page.locator(`.test-region-probe[data-test-region="${region}"]`);

test.describe('UI regions and capabilities', () => {
	test('a host Settings view replaces the Options body inside the dialog frame', async ({
		page,
	}) => {
		await loadDeck(page, SAMPLE_DECK);
		await replaceWithProbe(page, 'dialog.options');
		const dialog = await openOptionsDialog(page, ['Options']);
		// The host body is slotted into the shared dialog, so it is not inside the role=dialog box.
		const host = page.locator('pptx-ui-options-dialog .test-region-probe');
		await expect(host).toHaveText('Host dialog.options');
		await expect(host).toBeVisible();
		await expect(host).toHaveAttribute('data-test-has-set-option', 'true');
		await expect(optionsCategory(dialog, 'General')).toHaveCount(0);
		await expect(optionsAction(dialog, 'OK')).toHaveCount(0);
		await page.keyboard.press('Escape');
		await expect(dialog).toBeHidden();
	});

	test('a host inspector fills the inspector slot and follows the selection', async ({ page }) => {
		await loadDeck(page, SAMPLE_DECK);
		await replaceWithProbe(page, 'inspector');
		const host = probe(page, 'inspector');
		await expect(host).toBeVisible();
		await expect(host).toHaveAttribute('data-test-selected', '0');
		await selectElement(page, slideElements(page).first());
		await expect(host).toHaveAttribute('data-test-selected', '1');
		await page.evaluate(() => (window as HandleWindow).__pptxViewer?.setRegion?.('inspector'));
		await expect(host).toHaveCount(0);
	});

	test('a host control takes the place of Bold and runs the built-in', async ({ page }) => {
		await loadDeck(page, SAMPLE_DECK);
		await handleReady(page);
		await page.evaluate(() => {
			(window as HandleWindow).__pptxViewer?.updateCustomization?.({
				ribbon: {
					controls: {
						'home.font.bold': (
							container: HTMLElement,
							context: { pressed: boolean; run(): boolean },
						) => {
							const button = document.createElement('button');
							button.className = 'test-host-bold';
							const show = (next: { pressed: boolean }) =>
								(button.textContent = `Host bold ${next.pressed ? 'on' : 'off'}`);
							button.onclick = () => context.run();
							container.append(button);
							show(context);
							return { update: show };
						},
					},
				},
			});
		});
		await openRibbonTab(page, 'Home');
		const host = ribbon(page).locator('.test-host-bold');
		await expect(host).toBeVisible();
		await expect(ribbon(page).locator('[data-ribbon-control="home.font.bold"]')).toBeHidden();
		await selectElement(page, slideElements(page).first());
		const before = (await host.textContent()) ?? '';
		await host.click();
		await expect(host).not.toHaveText(before);
		await page.evaluate(() =>
			(window as HandleWindow).__pptxViewer?.updateCustomization?.({
				ribbon: { controls: undefined },
			}),
		);
		await expect(host).toHaveCount(0);
		await expect(ribbon(page).locator('[data-ribbon-control="home.font.bold"]')).toBeVisible();
	});

	test('a dialog hook refuses a link with its own message', async ({ page }) => {
		await loadDeck(page, SAMPLE_DECK);
		await handleReady(page);
		await page.evaluate(() => {
			(window as HandleWindow).__pptxViewer?.updateCustomization?.({
				dialogHooks: {
					hyperlink: {
						draft: () => ({ url: 'http://outside.test' }),
						validate: () => 'Only company links',
					},
				},
			});
		});
		await selectElement(page, slideElements(page).first());
		await page.keyboard.press('Control+k');
		const dialog = page.getByRole('dialog').last();
		await expect(dialog.locator('input').first()).toHaveValue('http://outside.test');
		await dialog.getByRole('button', { name: /^(apply|ok)$/iu }).click();
		await expect(dialog.getByRole('alert')).toHaveText('Only company links');
	});

	test('a host File tab page appears in the nav and mounts its body', async ({ page }) => {
		await loadDeck(page, SAMPLE_DECK);
		await handleReady(page);
		await page.evaluate(() =>
			(window as HandleWindow).__pptxViewer?.addBackstagePage?.({
				id: 'policies',
				label: 'Policies',
				render: (container: HTMLElement) => {
					container.textContent = 'Acme policies';
				},
			}),
		);
		await ribbon(page).getByRole('tab', { name: 'File', exact: true }).click();
		const backstage = page.locator('[role="dialog"][aria-label="File"]');
		await backstage.getByRole('button', { name: 'Policies', exact: true }).click();
		await expect(backstage.locator('[data-pptx-region="backstage.host.policies"]')).toHaveText(
			'Acme policies',
		);
	});

	test('capabilities.edit false makes the deck read-only, live', async ({ page }) => {
		await loadDeck(page, SAMPLE_DECK);
		await replaceWithProbe(page, 'statusBar');
		const host = probe(page, 'statusBar');
		await expect(host).toHaveAttribute('data-test-can-edit', 'true');
		await page.evaluate(() =>
			(window as HandleWindow).__pptxViewer?.setCapability?.('edit', false),
		);
		await expect(host).toHaveAttribute('data-test-can-edit', 'false');
		await page.evaluate(() =>
			(window as HandleWindow).__pptxViewer?.setCapability?.('edit', undefined),
		);
		await expect(host).toHaveAttribute('data-test-can-edit', 'true');
	});

	test('hiding a panel removes the ribbon controls that open it', async ({ page }) => {
		await loadDeck(page, SAMPLE_DECK);
		await openRibbonTab(page, 'View');
		const toggle = ribbon(page).locator('[data-ribbon-control="view.show.selectionPane"]');
		await expect(toggle).toBeVisible();
		await page.evaluate(() =>
			(window as HandleWindow).__pptxViewer?.setPanelVisible?.('selectionPane', false),
		);
		await expect(toggle).toBeHidden();
	});
});
