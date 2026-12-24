/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec, `test`/`expect` come from @playwright/test */
/**
 * A forced colours mode (a Windows contrast theme) adapts the editor and leaves the slides alone:
 * their backgrounds, fills, text, tables, charts and diagrams are the author's content.
 *
 * Every surface that shows a slide is checked in a real screenshot for the two fills of the deck,
 * which no contrast theme uses, and the canvas and rail element by element: each computed paint is
 * the one the slide has without forced colours.
 *
 * Run: bunx playwright test forced-colors-slides
 */
import { expect, test } from '@playwright/test';
import type { Locator, Page } from '@playwright/test';

import {
	BACKGROUND_RGB,
	EDITED_TEXT,
	SHAPE_RGB,
	writeAuthorColorsDeck,
} from './support/author-colors-deck';
import { colourShares } from './support/colour-shares';
import { fixture, loadDeck, openRibbonTab, ribbon, slideStage, thumbnail } from './support/deck';
import { nextPaint } from './support/render-ready';
import { SHOW_STAGE, waitForShowSettled } from './support/show';

test.use({ viewport: { width: 1440, height: 900 }, colorScheme: 'dark' });

/** Well under what a slide covers with each fill, and far more than stray pixels. */
const SHAPE_SHARE = 0.05;
const BACKGROUND_SHARE = 0.2;

/** White: the default background, and a colour the dark theme of this file paints no area with. */
const PAPER = [255, 255, 255] as const;

async function force(page: Page): Promise<void> {
	await page.emulateMedia({ forcedColors: 'active', colorScheme: 'dark' });
	await nextPaint(page);
}

/** The deck's own fills are on screen: the slide background and the large shape. */
async function expectAuthorColours(surface: Locator, name: string): Promise<void> {
	await expect(surface, name).toBeVisible();
	await expect
		.poll(
			async () => {
				const [background, shape] = await colourShares(surface, [BACKGROUND_RGB, SHAPE_RGB], 24);
				return background! > BACKGROUND_SHARE && shape! > SHAPE_SHARE;
			},
			{ message: `${name} shows the colours of the slide` },
		)
		.toBe(true);
}

/** Every computed paint inside the slides on screen, shadow roots included. */
async function slidePaints(page: Page): Promise<string[]> {
	return page.evaluate(() => {
		const properties = [
			'color',
			'background-color',
			'background-image',
			'border-top-color',
			'border-left-color',
			'fill',
			'stroke',
			'stop-color',
			'box-shadow',
			'text-shadow',
			'text-decoration-color',
			'-webkit-text-fill-color',
			'caret-color',
		];
		const paints: string[] = [];
		const walk = (element: Element, path: string): void => {
			const style = getComputedStyle(element);
			// A gradient's generated id changes with each render; what it paints is in its stops.
			const values = properties.map((name) =>
				style.getPropertyValue(name).replace(/url\([^)]*\)/gu, 'url()'),
			);
			paints.push(`${path} ${values.join(' | ')}`);
			for (const child of [...element.children, ...(element.shadowRoot?.children ?? [])]) {
				walk(child, `${path}>${child.localName}`);
			}
		};
		for (const stage of document.querySelectorAll('[style*="--pptx-device-px:"]')) {
			if (stage.checkVisibility()) walk(stage, 'slide');
		}
		return paints;
	});
}

/** Open View, or another tab, and press one of its commands. */
async function command(page: Page, tab: string, name: string): Promise<void> {
	await openRibbonTab(page, tab);
	await page.getByRole('button', { name, exact: true }).first().click();
}

test.describe('slides in a forced colours mode', () => {
	let deck = '';
	test.beforeEach(async ({ page }, testInfo) => {
		deck = await writeAuthorColorsDeck(testInfo.outputPath('author-colors.pptx'));
		await loadDeck(page, deck);
	});

	test('every paint on the canvas and in the rail stays', async ({ page }) => {
		for (const file of [deck, fixture('three-d-parity/three-d-smartart.pptx')]) {
			if (file !== deck) {
				await page.emulateMedia({ forcedColors: 'none', colorScheme: 'dark' });
				await loadDeck(page, file, '/?smartArt3D=0');
			}
			// Wait until charts, diagrams and thumbnails have drawn themselves.
			let before: string[] = [];
			await expect(async () => {
				before = await slidePaints(page);
				await page.waitForTimeout(400);
				expect(await slidePaints(page)).toStrictEqual(before);
			}).toPass();
			expect(before.length).toBeGreaterThan(50);
			await force(page);
			await expect.poll(() => slidePaints(page)).toStrictEqual(before);
		}
	});

	test('the canvas, thumbnails and sorter show the slide, the chrome the theme', async ({
		page,
	}) => {
		await force(page);
		await expectAuthorColours(slideStage(page), 'canvas');
		await expectAuthorColours(thumbnail(page, 1), 'current thumbnail');
		await expectAuthorColours(thumbnail(page, 2), 'thumbnail');
		// The ribbon beside them is drawn on the theme's own black.
		expect((await colourShares(ribbon(page), [[0, 0, 0]], 4))[0]).toBeGreaterThan(0.5);

		await page
			.getByRole('button', { name: /slide sorter/iu })
			.last()
			.click();
		const tiles = page.locator('[data-pptx-chrome="sorter-tile"]');
		await expect(tiles).toHaveCount(3);
		await tiles.nth(1).click();
		await expectAuthorColours(tiles.nth(0), 'sorter tile');
		await expectAuthorColours(tiles.nth(1), 'selected sorter tile');
	});

	test('reading view, the notes page and the slide master show the slide', async ({ page }) => {
		await force(page);
		await command(page, 'View', 'Reading View');
		await expectAuthorColours(
			page.getByRole('region', { name: 'Reading View', exact: true }),
			'reading view',
		);
		await page.keyboard.press('Escape');

		await openRibbonTab(page, 'View');
		await page
			.locator('[data-ribbon-control="view.presentationViews.notesPage"]')
			.getByRole('button')
			.click();
		const notes = page.locator('pptx-ui-notes-page');
		await expectAuthorColours(notes.locator('.slide'), 'notes page');
		// The page itself is paper: white, with text the reader can see.
		expect((await colourShares(notes, [PAPER], 4))[0]).toBeGreaterThan(0.1);
		await notes.locator('[data-action="close"]').click();

		await command(page, 'View', 'Slide Master');
		await expect(page.getByRole('tab', { name: 'Handout', exact: true })).toBeVisible();
		const master = page.locator('[aria-roledescription="slide"]:visible').first();
		await expect.poll(async () => (await colourShares(master, [PAPER], 4))[0]).toBeGreaterThan(0.5);
	});

	test('the slide show and presenter view show the slide', async ({ page }) => {
		await force(page);
		await page
			.getByRole('button', { name: /^present$|slide show/iu })
			.first()
			.click({ force: true });
		await waitForShowSettled(page);
		await expectAuthorColours(page.locator(SHOW_STAGE).first(), 'slide show');

		await page.mouse.move(720, 860);
		await page.mouse.move(721, 858);
		const presenter = page.locator('[data-pptx-present-control="presenter-view"]').first();
		await presenter.waitFor();
		await waitForShowSettled(page);
		await presenter.click({ force: true });
		await page.locator('[data-pptx-presenter-control]').first().waitFor();
		await expectAuthorColours(page.locator('[data-pptx-presenter-slide]').first(), 'current slide');
		await expectAuthorColours(
			page.locator('[data-pptx-presenter-next-preview]').first(),
			'next slide',
		);
	});

	test('text is edited in its own colour, with a visible caret and selection', async ({ page }) => {
		await force(page);
		const text = page
			.locator('[data-pptx-viewport] [data-pptx-element="true"]')
			.filter({ hasText: EDITED_TEXT })
			.first();
		const plain = (await slideStage(page).screenshot()).toString('base64');
		await text.click();
		await expect
			.poll(async () => (await slideStage(page).screenshot()).toString('base64') !== plain, {
				message: 'a selected shape is marked',
			})
			.toBe(true);

		await text.dblclick();
		const editor = page.locator('[data-inline-editor]');
		await expect(editor).toBeVisible();
		await page.keyboard.press('End');
		await page.keyboard.type(' now');
		await expect(editor).toContainText(`${EDITED_TEXT} now`);
		const paint = await editor.evaluate((element) => {
			const walker = document.createTreeWalker(element, NodeFilter.SHOW_TEXT);
			const parent = walker.nextNode()!.parentElement!;
			const style = getComputedStyle(parent);
			return { color: style.color, caret: style.caretColor };
		});
		expect(paint).toStrictEqual({ color: 'rgb(255, 224, 178)', caret: 'rgb(255, 224, 178)' });

		// Selected text is told from the rest by the highlight behind it.
		const unselected = (await editor.screenshot({ caret: 'hide' })).toString('base64');
		await page.keyboard.press('ControlOrMeta+A');
		await expect
			.poll(
				async () => (await editor.screenshot({ caret: 'hide' })).toString('base64') !== unselected,
				{ message: 'selected text is highlighted' },
			)
			.toBe(true);
	});

	test('the slide templates are drawn on paper', async ({ page }) => {
		await force(page);
		await openRibbonTab(page, 'Home');
		await page
			.locator('[data-ribbon-control="home.slides.newSlide"] [data-pptx-chrome="split-caret"]')
			.click();
		await page.getByRole('button', { name: 'Slide Templates...' }).click();
		const dialog = page.getByRole('dialog', { name: /Slide Templates/iu });
		await expect(dialog).toBeVisible();
		await expect.poll(async () => (await colourShares(dialog, [PAPER], 4))[0]).toBeGreaterThan(0.1);
	});
});
