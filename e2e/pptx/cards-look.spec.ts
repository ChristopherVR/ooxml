/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec, `test`/`expect` come from @playwright/test */
/**
 * The opt-in cards look (`data-office-look="cards"` next to `data-office-theme`
 * on the page root): the thumbnail rail, canvas, notes and side pane float as
 * rounded, shadowed cards 12px apart on a workspace background, the side pane
 * is 320px and the Format pane headings are 36px tall. Every row of the Format
 * pane shares one caption column and one control column, whatever markup the
 * binding writes it in. Light and dark use the card shadows of the shared token contract. No pixel baselines: the computed
 * styles are asserted and the screenshots attached for review.
 *
 * Run: bunx playwright test cards-look
 */
import { expect, test } from '@playwright/test';
import type { Locator, Page } from '@playwright/test';

import {
	elementsOfType,
	fixture,
	inspector,
	loadDeck,
	ribbon,
	selectElement,
	slideElements,
	thumbnail,
} from './support/deck';
import { formatSection } from './support/format-pane';

test.use({ viewport: { width: 1440, height: 900 } });

const chrome = (page: Page, region: string): Locator =>
	page.locator(`[data-pptx-chrome="${region}"]`).first();

async function computed(target: Locator, property: string): Promise<string> {
	return target.evaluate((el, name) => getComputedStyle(el).getPropertyValue(name), property);
}

async function setLook(page: Page, theme: 'light' | 'dark', look: 'cards' | null): Promise<void> {
	await page.evaluate(
		([mode, value]) => {
			const root = document.documentElement;
			root.setAttribute('data-office-theme', mode!);
			if (value) root.setAttribute('data-office-look', value);
			else root.removeAttribute('data-office-look');
		},
		[theme, look] as const,
	);
}

for (const theme of ['light', 'dark'] as const) {
	test(`the cards look floats the editor chrome (${theme})`, async ({ page }, testInfo) => {
		await loadDeck(page);
		await setLook(page, theme, null);
		const slides = chrome(page, 'slides');
		const flatRadius = await computed(slides, 'border-top-left-radius');

		await setLook(page, theme, 'cards');
		for (const region of ['slides', 'inspector', 'notes'])
			await expect
				.poll(() => computed(chrome(page, region), 'border-top-left-radius'))
				.toBe('14px');
		await expect
			.poll(() => computed(page.locator('[data-pptx-viewport]').first(), 'border-top-left-radius'))
			.toBe('14px');
		expect(flatRadius).not.toBe('14px');
		const shadow = await computed(slides, 'box-shadow');
		expect(shadow).toContain(theme === 'dark' ? 'rgba(0, 0, 0, 0.4)' : 'rgba(60, 64, 67, 0.2)');
		expect(await computed(chrome(page, 'body'), 'column-gap')).toBe('12px');

		// 12px between the rail and the canvas, whatever splitter sits between them.
		const rail = (await slides.boundingBox())!;
		const canvas = (await page.locator('[data-pptx-viewport]').first().boundingBox())!;
		expect(Math.round(canvas.x - (rail.x + rail.width))).toBe(12);
		expect(Math.round(rail.x)).toBe(12);
		expect((await inspector(page).boundingBox())!.width).toBeGreaterThanOrEqual(320);

		await selectElement(page, slideElements(page).filter({ hasText: 'Product Overview' }).first());
		const section = formatSection(page, 'font').or(formatSection(page, 'fill')).first();
		await section.waitFor();
		const heading = section.locator('summary[part="heading"]');
		await expect.poll(() => computed(heading, 'min-height')).toBe('36px');
		expect(await computed(heading, 'font-size')).toBe('13px');
		await testInfo.attach(`cards-${theme}`, {
			body: await page.screenshot(),
			contentType: 'image/png',
		});

		// Switching the look back keeps the editor and its selection.
		await setLook(page, theme, null);
		await expect.poll(() => computed(slides, 'border-top-left-radius')).toBe(flatRadius);
		await expect(section).toBeVisible();
	});
}

/** Where the controls of each field row in the open sections start and end, and how tall they are. */
async function fieldRows(page: Page) {
	return inspector(page).evaluate((pane) =>
		[...pane.querySelectorAll('[data-pptx-format-section] [data-pptx-field-row="field"]')]
			.filter((row) => row.getBoundingClientRect().height > 0)
			.map((row) => {
				const box = row.getBoundingClientRect();
				const control = row.querySelector('[data-pptx-field="control"]')!;
				const last =
					[...row.querySelectorAll(':scope > [data-pptx-field="more"]')].at(-1) ?? control;
				const start = control.getBoundingClientRect();
				return {
					caption: row.textContent!.trim().slice(0, 24),
					left: Math.round(box.left),
					control: Math.round(start.left),
					end: Math.round(last.getBoundingClientRect().right),
					height: control.matches('input:not([type="range"])') ? Math.round(start.height) : 32,
				};
			}),
	);
}

async function openAllSections(page: Page): Promise<void> {
	const closed = inspector(page).locator(
		'[data-pptx-format-section]:not([open]) summary[part="heading"]:visible',
	);
	while ((await closed.count()) > 0) await closed.first().click();
}

async function expectEvenRows(page: Page, atLeast: number): Promise<void> {
	await openAllSections(page);
	await expect.poll(async () => (await fieldRows(page)).length).toBeGreaterThanOrEqual(atLeast);
	const rows = await fieldRows(page);
	for (const key of ['left', 'control', 'end', 'height'] as const) {
		const values = rows.map((row) => row[key]);
		expect(
			Math.max(...values) - Math.min(...values),
			`${key} of ${JSON.stringify(rows)}`,
		).toBeLessThanOrEqual(1);
	}
}

for (const [kind, deck, slide, atLeast] of [
	['shape', 'sample-deck.pptx', 4, 12],
	['data table', 'sample-deck.pptx', 5, 6],
	['image', 'accessibility-images.pptx', 1, 8],
	['chart', 'chart-gallery.pptx', 1, 6],
] as const) {
	test(`the Format pane of a ${kind} has two even columns`, async ({ page }, testInfo) => {
		await loadDeck(page, fixture(deck));
		await setLook(page, 'light', 'cards');
		if (slide > 1) await thumbnail(page, slide).click();
		await selectElement(
			page,
			kind === 'shape'
				? slideElements(page).filter({ hasText: 'Client Apps' }).first()
				: elementsOfType(page, kind).first(),
		);
		await expectEvenRows(page, atLeast);
		await testInfo.attach(`format-pane-${kind}`, {
			body: await inspector(page).screenshot(),
			contentType: 'image/png',
		});
		// What holds the rows has no card border of its own.
		const edges = await inspector(page)
			.locator('[data-pptx-format-section] [data-pptx-field-rows]')
			.evaluateAll((cards) => cards.map((card) => getComputedStyle(card).borderInlineStartWidth));
		expect(edges.every((edge) => edge === '0px')).toBe(true);
	});
}

test('the Comments pane is a card and gives the place back', async ({ page }) => {
	await loadDeck(page);
	await setLook(page, 'light', 'cards');
	await ribbon(page).getByRole('button', { name: 'Comments', exact: true }).first().click();
	const pane = page.locator('[data-pptx-body-slot~="pane"]');
	await expect(pane).toBeVisible();
	expect(await computed(pane, 'border-top-left-radius')).toBe('14px');
	const box = (await pane.boundingBox())!;
	expect(Math.round(1440 - box.x - box.width)).toBe(12);
});

test('a narrow window keeps the flat chrome', async ({ page }) => {
	await page.setViewportSize({ width: 760, height: 900 });
	await loadDeck(page);
	await setLook(page, 'light', 'cards');
	expect(await computed(page.locator('[data-pptx-viewport]').first(), 'box-shadow')).toBe('none');
	expect(await computed(chrome(page, 'body'), 'column-gap')).not.toBe('12px');
});
