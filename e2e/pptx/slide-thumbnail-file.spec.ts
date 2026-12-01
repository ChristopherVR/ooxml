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

/** Each picture's decoded size and the CSS px box it is laid out in on the full-size slide. */
function pictureSizes(root: Locator): Promise<number[][]> {
	return root.evaluate((node) =>
		[...node.querySelectorAll('img')].map((img) => [
			img.naturalWidth,
			img.naturalHeight,
			img.offsetWidth,
			img.offsetHeight,
		]),
	);
}

/**
 * A screenshot of the slide stage under `root` (found as `drawnItems` finds it) and nothing
 * around it, whose pixels can vary from one page load to the next.
 */
async function stageShot(page: Page, root: Locator): Promise<Buffer> {
	const { x, y, width, height } = await root.evaluate((node) => {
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
		return { x: box.x, y: box.y, width: box.width, height: box.height };
	});
	return page.screenshot({
		clip: {
			x: Math.ceil(x),
			y: Math.ceil(y),
			width: Math.floor(width),
			height: Math.floor(height),
		},
	});
}

/** The mean difference of two same-sized PNG screenshots per channel, 0 to 255. */
function meanDifference(page: Page, a: Buffer, b: Buffer): Promise<number> {
	return page.evaluate(
		async ([first, second]) => {
			const pixels = await Promise.all(
				[first, second].map(async (base64) => {
					const bitmap = await createImageBitmap(
						await (await fetch(`data:image/png;base64,${base64}`)).blob(),
					);
					const context = new OffscreenCanvas(bitmap.width, bitmap.height).getContext('2d')!;
					context.drawImage(bitmap, 0, 0);
					return context.getImageData(0, 0, bitmap.width, bitmap.height).data;
				}),
			);
			const [x, y] = pixels as [Uint8ClampedArray, Uint8ClampedArray];
			if (x.length !== y.length) return Infinity;
			let sum = 0;
			for (let index = 0; index < x.length; index++) sum += Math.abs(x[index]! - y[index]!);
			return sum / x.length;
		},
		[a.toString('base64'), b.toString('base64')],
	);
}

test.describe('file thumbnail', () => {
	test('resamples its pictures to the ppi asked for and still draws the same slide', async ({
		page,
	}) => {
		// Three cropped photos of up to 2048 px on a 10 in slide, and their `a:srcRect` (l, t, r, b).
		const crops = [
			[0.07841, 0.06121, 0.1536, 0],
			[0, 0.44737, 0.23283, 0.08377],
			[0.22047, 0.10907, 0.25286, 0.31867],
		];
		const deck = 'Image_JPG_PNG_Audio_M4_A_Video_MP_4_12_Slides_36_8_MB_ff1095731b.pptx';
		await page.route('**/sample-deck.pptx', (route) => route.fulfill({ path: fixture(deck) }));
		await page.route('**/fonts.googleapis.com/**', (route) => route.abort());
		const draw = async (query: string) => {
			await page.goto(`/?blocks=1&fileThumbnail=5${query}`);
			await expect(card(page)).toHaveAttribute('data-slide-count', '12', { timeout: 60_000 });
			await expect.poll(() => picturesLoaded(card(page))).toBe(true);
			await page.waitForFunction(() => document.fonts.status === 'loaded');
			return { sizes: await pictureSizes(card(page)), shot: await stageShot(page, card(page)) };
		};
		const full = await draw('');
		const ppi = 48;
		const resampled = await draw(`&fileThumbnailPpi=${ppi}`);
		expect(full.sizes).toHaveLength(3);
		// `ppi` pixels per inch of the frame for the pixels behind its visible region, never more.
		const expected = full.sizes.map(([width, height, frameWidth, frameHeight], index) => {
			const [left, top, right, bottom] = crops[index]!;
			const scale = Math.min(
				1,
				Math.max(
					(frameWidth! * ppi) / (96 * width! * (1 - left! - right!)),
					(frameHeight! * ppi) / (96 * height! * (1 - top! - bottom!)),
				),
			);
			return [Math.round(width! * scale), Math.round(height! * scale), frameWidth, frameHeight];
		});
		for (const [index, size] of resampled.sizes.entries()) {
			const [width, height, ...box] = expected[index]!;
			expect(box).toEqual(size.slice(2));
			expect(Math.abs(size[0]! - width!)).toBeLessThanOrEqual(1);
			expect(Math.abs(size[1]! - height!)).toBeLessThanOrEqual(1);
			expect(size[0]! * size[1]!).toBeLessThan(
				(full.sizes[index]![0]! * full.sizes[index]![1]!) / 10,
			);
		}
		// At the card's size the slide looks the same: measured 1.3 of 255 in every binding, from
		// scaling each photo down twice and encoding it again as JPEG.
		expect(await meanDifference(page, full.shot, resampled.shot)).toBeLessThan(2);
	});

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
