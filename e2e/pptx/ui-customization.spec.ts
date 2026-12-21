/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec, `test`/`expect` come from @playwright/test */
/**
 * The shared UI customisation model (`ViewerCustomization`), end to end.
 *
 * Every binding takes the same object through its `customization` prop /
 * input / option and exposes the same imperative helpers on its handle; the
 * decisions are made once in `packages/shared/src/render/customization`. The
 * unit suites pin the decision functions and each binding's wiring, but the
 * failure this spec exists for is the one those suites cannot see: a binding
 * whose template simply never consults the resolved customisation, so every
 * test is green and the tab is still on screen.
 *
 * The demos read `?customization=<json>` (see `demos/shared/demo-customization.ts`)
 * and expose the live component handle as `window.__pptxViewer`, so
 * the same steps run unchanged against all five demos.
 *
 * Run: PPTX_E2E_PORT_OFFSET=600 bunx playwright test ui-customization --project=react
 */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { openMenuOn, stageElements } from './support/context-menu';
import {
	elementsOfType,
	fixture,
	loadDeck,
	ribbonTab,
	SAMPLE_DECK,
	selectElement,
	thumbnail,
} from './support/deck';
import { openOptionsDialog, optionsCategory } from './support/settings-dialog';

test.use({ viewport: { width: 1440, height: 900 } });

const OPTIONS_TITLES = ['Options'];

function withCustomization(customization: object): string {
	return `/?customization=${encodeURIComponent(JSON.stringify(customization))}`;
}

type CustomizationCall = [method: string, ...args: unknown[]];

type HandleWindow = { __pptxViewer?: Record<string, (...args: unknown[]) => void> };

/**
 * Call one customisation helper on the live component handle every demo
 * exposes as `window.__pptxViewer` in development.
 */
async function callCustomization(page: Page, ...call: CustomizationCall): Promise<void> {
	await page.waitForFunction(
		(method) => typeof (window as HandleWindow).__pptxViewer?.[method] === 'function',
		call[0],
	);
	await page.evaluate(([method, ...args]) => {
		(window as HandleWindow).__pptxViewer?.[method as string]?.(...args);
	}, call);
}

test.describe('UI customization', () => {
	test('slide thumbnails offer edit commands only while editing is allowed (#1165)', async ({
		page,
	}) => {
		await loadDeck(page, SAMPLE_DECK, withCustomization({ capabilities: { edit: false } }));
		const slide = thumbnail(page, 2);
		const menu = page.locator('[data-pptx-slide-pane-context-menu]');
		const footer = page.locator('[data-pptx-chrome="slide-footer"]');
		await expect(footer).toBeHidden();
		await slide.click();
		const thumbnails = page.getByRole('button', { name: /^Go to slide \d+$/iu });
		const count = await thumbnails.count();
		await slide.press('Enter');
		await expect(thumbnails).toHaveCount(count);
		await slide.click({ button: 'right' });
		await expect(menu).toHaveCount(0);
		await slide.press('Shift+F10');
		await expect(menu).toHaveCount(0);

		await callCustomization(page, 'setCapability', 'edit', true);
		await expect(footer).toBeVisible();
		await slide.click({ button: 'right' });
		await expect(menu.getByRole('menuitem', { name: /^Duplicate/u })).toBeVisible();
		await callCustomization(page, 'setCapability', 'edit', false);
		await expect(footer).toBeHidden();
		await expect(menu).toHaveCount(0);
	});

	test('hidden Slide Show groups also apply to Present and Presenter View (#1166)', async ({
		page,
	}) => {
		await loadDeck(
			page,
			SAMPLE_DECK,
			withCustomization({
				capabilities: { edit: false },
				ribbon: { hiddenGroups: ['slideShow.setUp', 'slideShow.captions'] },
			}),
		);
		const options = page.getByRole('button', { name: 'Presentation options', exact: true });
		await options.click();
		const presenter = page.getByText('Presenter View', { exact: true }).filter({ visible: true });
		await expect(presenter).toBeVisible();
		for (const label of [
			'Rehearse Timings',
			'Set Up Slide Show',
			'Subtitles',
			'Show subtitles / captions',
		]) {
			await expect(page.getByText(label, { exact: true }).filter({ visible: true })).toHaveCount(0);
		}
		await presenter.click();
		const end = page.locator('[data-pptx-presenter-control="end"]');
		const captions = page.locator('[data-pptx-presenter-control="captions"]');
		await expect(end).toBeVisible();
		await expect(captions).toHaveCount(0);

		await callCustomization(page, 'showRibbonGroup', 'slideShow.captions');
		await expect(captions).toBeVisible();
		await callCustomization(page, 'hideRibbonControl', 'slideShow.captions.subtitles');
		await expect(captions).toHaveCount(0);
		await end.click();
		await expect(end).toHaveCount(0);
		await options.click();
		await expect(presenter).toBeVisible();
		await expect(
			page.getByText('Subtitles', { exact: true }).filter({ visible: true }),
		).toHaveCount(0);
	});

	test('the inspector can start closed and be opened on demand (#61)', async ({ page }) => {
		await loadDeck(page, SAMPLE_DECK, '/?inspectorInitiallyOpen=0');
		const deck = page.locator('[data-pptx-chrome="deck-properties"]');
		await expect(deck).not.toBeVisible();
		await page
			.getByRole('button', { name: /toggle.*inspector|show.*inspector|properties pane/i })
			.first()
			.click();
		await expect(deck).toBeVisible();
	});
	test('inspector cards can be hidden and restored through customization (#61)', async ({
		page,
	}) => {
		await loadDeck(
			page,
			SAMPLE_DECK,
			withCustomization({
				inspector: { hiddenCards: ['presentation', 'theme', 'themeOverride', 'slideSize'] },
			}),
		);
		const card = (id: string) =>
			page
				.locator(`[data-pptx-chrome="deck-properties"] [data-pptx-inspector-card="${id}"]`)
				.first();
		for (const id of ['presentation', 'theme', 'themeOverride', 'slideSize'])
			await expect(card(id)).not.toBeVisible();
		await expect(card('document')).toBeVisible();
		await callCustomization(page, 'updateCustomization', { inspector: { hiddenCards: [] } });
		await expect(card('presentation')).toBeVisible();
		await expect(card('theme')).toBeVisible();
		await expect(card('slideSize')).toBeVisible();
	});
	test('File > Options checkboxes toggle with the Space key and persist on OK', async ({
		page,
	}) => {
		await loadDeck(page);
		let dialog = await openOptionsDialog(page, OPTIONS_TITLES);
		// The shared options dialog draws its rows in its shadow tree.
		const host = page.locator('pptx-ui-options-dialog');
		await optionsCategory(dialog, 'General').click();
		let checkbox = host.getByRole('checkbox', { name: 'Show Mini Toolbar on selection' });
		await expect(checkbox).toBeVisible();
		await expect(checkbox).toBeChecked();
		await checkbox.focus();
		await page.keyboard.press('Space');
		await expect(checkbox).not.toBeChecked();

		await host.getByRole('button', { name: 'OK', exact: true }).click();
		await expect(dialog).not.toBeVisible();
		dialog = await openOptionsDialog(page, OPTIONS_TITLES);
		await optionsCategory(dialog, 'General').click();
		checkbox = host.getByRole('checkbox', { name: 'Show Mini Toolbar on selection' });
		await expect(checkbox).not.toBeChecked();
	});

	test('a ribbon tab hidden through the customization prop never renders', async ({ page }) => {
		await loadDeck(page, SAMPLE_DECK, withCustomization({ ribbon: { hiddenTabs: ['draw'] } }));
		await expect(ribbonTab(page, 'Insert')).toBeVisible();
		await expect(ribbonTab(page, 'Draw')).toHaveCount(0);
	});

	test('the imperative API hides and restores a ribbon tab live', async ({ page }) => {
		await loadDeck(page, SAMPLE_DECK);
		await expect(ribbonTab(page, 'Insert')).toBeVisible();
		await callCustomization(page, 'hideRibbonTab', 'insert');
		await expect(ribbonTab(page, 'Insert')).toHaveCount(0);
		await callCustomization(page, 'showRibbonTab', 'insert');
		await expect(ribbonTab(page, 'Insert')).toBeVisible();
	});

	test('SmartArt Arrange controls can be hidden independently of Home', async ({ page }) => {
		await page.setViewportSize({ width: 2600, height: 1080 });
		await loadDeck(page, fixture('smartart-build-reveal.pptx'));
		await selectElement(page, elementsOfType(page, 'diagram').first());
		await page.locator('[data-ribbon-contextual-tab="smartArtFormat"]').click();
		const bringForward = '[data-ribbon-control="home.arrange.bringForward"]';
		const contextual = page
			.locator('[data-ribbon-group="smartArtFormat.arrange"]')
			.locator(bringForward);
		await expect(contextual).toBeVisible();
		await callCustomization(page, 'hideRibbonControl', 'smartArtFormat.arrange.bringForward');
		await expect(contextual).toBeHidden();
		await ribbonTab(page, 'Home').click();
		await page.locator('[data-ribbon-control="home.drawing.arrange"] button').click();
		await expect(page.getByRole('menuitem', { name: 'Bring Forward', exact: true })).toBeVisible();
	});

	test('File > Options drops a hidden page and renders a locked setting read-only', async ({
		page,
	}) => {
		await loadDeck(
			page,
			SAMPLE_DECK,
			withCustomization({
				options: { hiddenPages: ['trust'], locked: { 'general.userName': 'Kiosk User' } },
			}),
		);
		const dialog = await openOptionsDialog(page, OPTIONS_TITLES);
		await expect(optionsCategory(dialog, 'General')).toBeVisible();
		await expect(optionsCategory(dialog, 'Trust Center')).toHaveCount(0);
		const userName = page
			.locator('pptx-ui-options-dialog')
			.getByLabel('User name', { exact: true });
		await expect(userName).toBeDisabled();
		await expect(userName).toHaveValue('Kiosk User');
	});

	test('a hidden element context-menu command is not offered', async ({ page }) => {
		await loadDeck(
			page,
			SAMPLE_DECK,
			withCustomization({ contextMenu: { hiddenElementCommands: ['delete', 'duplicate'] } }),
		);
		const menu = await openMenuOn(page, stageElements(page).first());
		expect(menu.present).toBeTruthy();
		expect(menu.labels).toContain('copy');
		expect(menu.labels).not.toContain('delete');
		expect(menu.labels).not.toContain('duplicate');
	});
});
