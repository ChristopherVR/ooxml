/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec, `test`/`expect` come from @playwright/test */
/**
 * A host's file card: one slide drawn from the file's bytes through the binding's
 * `loadSlideThumbnail` and `SlideThumbnail`, without opening the deck. The building-blocks page
 * (`?blocks=1`) draws it with `&fileThumbnail=N` beside the slides pane, which draws the same
 * slide from the opened deck (`demos/pptx/shared/host-file-thumbnail.ts`), and the two must look
 * the same. The page opens its sample deck, so each case serves its own deck in its place.
 *
 * Run: bunx playwright test slide-thumbnail-file
 */
import { expect, test } from '@playwright/test';
import type { Locator, Page } from '@playwright/test';

import { requireBuildingBlocks } from './support/building-blocks';
import { fixture, thumbnail } from './support/deck';

test.beforeEach(() => requireBuildingBlocks());

/** Layout artwork, a slide number field past slide 1, and pictures with an embedded font. */
const CASES = [
	{ deck: 'sample-deck.pptx', slideIndex: 0, slideCount: 7 },
	{ deck: 'field-substitution.pptx', slideIndex: 2, slideCount: 4 },
	{ deck: 'Japanese_10_Slides_1_8_MB_bbd4090b55.pptx', slideIndex: 4, slideCount: 10 },
];

const card = (page: Page): Locator =>
	page.getByRole('figure', { name: 'File thumbnail', exact: true });

/** One drawn item: text, a picture or a vector shape, with its box as % of the slide drawing. */
type Drawn = [kind: string, detail: string, x: number, y: number, width: number, height: number];

/**
 * What `root` draws, independent of its scale: every text run, picture and vector shape of its
 * slide stage (the largest node in layout size: the slide laid out at full size, then scaled
 * down), each with its box as a percentage of the stage. The same slide gives the same list at
 * any thumbnail width.
 */
function drawnItems(root: Locator): Promise<Drawn[]> {
	return root.evaluate((node) => {
		let stage: HTMLElement | undefined;
		for (const element of node.querySelectorAll('*')) {
			if (
				element instanceof HTMLElement &&
				element.offsetWidth * element.offsetHeight >
					(stage ? stage.offsetWidth * stage.offsetHeight : 0)
			) {
				stage = element;
			}
		}
		if (!stage) throw new Error('no slide stage found');
		const box = stage.getBoundingClientRect();
		const pct = (value: number, basis: number) => Math.round((value / basis) * 200) / 2;
		const items: [string, string, number, number, number, number][] = [];
		for (const element of stage.querySelectorAll('*')) {
			const rect = element.getBoundingClientRect();
			if (rect.width === 0 || rect.height === 0) continue;
			const own = [...element.childNodes]
				.filter((child) => child.nodeType === Node.TEXT_NODE)
				.map((child) => child.textContent ?? '')
				.join('')
				.trim();
			const kind =
				element instanceof HTMLImageElement || element.localName === 'image'
					? 'picture'
					: own
						? 'text'
						: element.localName === 'path'
							? 'shape'
							: '';
			if (!kind) continue;
			const detail =
				kind === 'text'
					? `${own} ${getComputedStyle(element).font}`
					: kind === 'picture'
						? String(!(element instanceof HTMLImageElement) || element.naturalWidth > 0)
						: (element.getAttribute('fill') ?? getComputedStyle(element).fill);
			items.push([
				kind,
				detail,
				pct(rect.x - box.x, box.width),
				pct(rect.y - box.y, box.height),
				pct(rect.width, box.width),
				pct(rect.height, box.height),
			]);
		}
		return items;
	});
}

/** Every picture under `root` has finished loading. */
async function picturesLoaded(root: Locator): Promise<boolean> {
	return root.evaluate((node) =>
		[...node.querySelectorAll('img')].every((img) => img.complete && img.naturalWidth > 0),
	);
}

test.describe('file thumbnail', () => {
	for (const { deck, slideIndex, slideCount } of CASES) {
		test(`draws slide ${slideIndex + 1} of ${deck} as the slides pane does`, async ({ page }) => {
			await page.route('**/sample-deck.pptx', (route) => route.fulfill({ path: fixture(deck) }));
			// The viewer requests webfonts for the families the deck names and repaints when they
			// arrive; the card, like any host outside a viewer, does not. Without them both draw with
			// the same local faces.
			await page.route('**/fonts.googleapis.com/**', (route) => route.abort());
			await page.goto(`/?blocks=1&fileThumbnail=${slideIndex}`);
			const rail = thumbnail(page, slideIndex + 1);
			await expect(rail).toBeVisible({ timeout: 30_000 });
			await expect(card(page)).toHaveAttribute('data-slide-count', String(slideCount), {
				timeout: 30_000,
			});
			await page.waitForFunction(() => document.fonts.status === 'loaded');
			await expect.poll(() => picturesLoaded(card(page))).toBe(true);
			await expect.poll(() => picturesLoaded(rail)).toBe(true);
			const drawn = await drawnItems(card(page));
			expect(drawn.length).toBeGreaterThan(0);
			expect(drawn).toEqual(await drawnItems(rail));
		});
	}
});
