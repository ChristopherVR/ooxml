import { writeFile } from 'node:fs/promises';

/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { savePptxViaBackstage } from './save-pptx';
import { croppedBackgroundDeck } from './support/cropped-background-deck';
import { loadDeck } from './support/deck';

type SamplePoint = readonly [x: number, y: number];
const sourceSamples: readonly SamplePoint[] = [
	[0.12, 0.18],
	[0.77, 0.18],
	[0.12, 0.65],
	[0.77, 0.65],
];
const destinationSamples: readonly SamplePoint[] = [
	[0.12, 0.18],
	[0.42, 0.18],
	[0.77, 0.18],
	[0.42, 0.65],
	[0.77, 0.65],
	[0.77, 0.93],
];

async function sampleSlideBackground(
	page: Page,
	points: readonly SamplePoint[],
): Promise<number[][]> {
	const stage = page.locator('[data-pptx-viewport] [aria-roledescription="slide"]').first();
	await expect(stage).toBeVisible();
	const screenshot = await stage.screenshot();
	return page.evaluate(
		async ({ base64, points }) => {
			const response = await fetch(`data:image/png;base64,${base64}`);
			const bitmap = await createImageBitmap(await response.blob());
			const canvas = new OffscreenCanvas(bitmap.width, bitmap.height);
			const context = canvas.getContext('2d');
			if (!context) throw new Error('No canvas to read slide colours');
			context.drawImage(bitmap, 0, 0);
			return points.map(([x, y]) =>
				Array.from(
					context.getImageData(Math.floor(x * bitmap.width), Math.floor(y * bitmap.height), 1, 1)
						.data,
				),
			);
		},
		{ base64: screenshot.toString('base64'), points },
	);
}

test('stretched slide background matches native PowerPoint srcRect on open and after save', async ({
	page,
}, info) => {
	const source = info.outputPath('asymmetric-background.pptx');
	await writeFile(source, await croppedBackgroundDeck());
	await loadDeck(page, source);
	// PowerPoint 16 PNG samples for this synthetic test, including a left-inset
	// crop and symmetric vertical crop. The sample points are not on band edges.
	const native = [
		[80, 80, 180, 255],
		[200, 80, 180, 255],
		[80, 140, 180, 255],
		[200, 140, 180, 255],
	];
	await expect.poll(() => sampleSlideBackground(page, sourceSamples)).toEqual(native);

	const saved = info.outputPath('saved-asymmetric-background.pptx');
	await (await savePptxViaBackstage(page)).saveAs(saved);
	await loadDeck(page, saved);
	await expect.poll(() => sampleSlideBackground(page, sourceSamples)).toEqual(native);
});

test('stretched slide background matches native PowerPoint fillRect on open and after save', async ({
	page,
}, info) => {
	const source = info.outputPath('signed-picture-destination.pptx');
	await writeFile(source, await croppedBackgroundDeck('destination'));
	await loadDeck(page, source);
	// Desktop PowerPoint keeps the uncovered margins white instead of stretching the bitmap over them.
	const native = [
		[255, 255, 255, 255],
		[80, 80, 180, 255],
		[200, 80, 180, 255],
		[80, 200, 180, 255],
		[200, 200, 180, 255],
		[255, 255, 255, 255],
	];
	await expect.poll(() => sampleSlideBackground(page, destinationSamples)).toEqual(native);

	const saved = info.outputPath('saved-signed-picture-destination.pptx');
	await (await savePptxViaBackstage(page)).saveAs(saved);
	await loadDeck(page, saved);
	await expect.poll(() => sampleSlideBackground(page, destinationSamples)).toEqual(native);
});

test('stretched slide background keeps native source outsets on open and after save', async ({
	page,
}, info) => {
	const source = info.outputPath('outset-picture-source.pptx');
	await writeFile(source, await croppedBackgroundDeck('outset'));
	await loadDeck(page, source);
	// PowerPoint 16 leaves the outsets unpainted without losing the opposite crop.
	const native = [
		[255, 255, 255, 255],
		[255, 255, 255, 255],
		[255, 255, 255, 255],
		[80, 80, 180, 255],
		[200, 80, 180, 255],
		[200, 140, 180, 255],
	];
	await expect.poll(() => sampleSlideBackground(page, destinationSamples)).toEqual(native);

	const saved = info.outputPath('saved-outset-picture-source.pptx');
	await (await savePptxViaBackstage(page)).saveAs(saved);
	const reopened = await page.context().newPage();
	await page.close();
	await loadDeck(reopened, saved);
	await expect.poll(() => sampleSlideBackground(reopened, destinationSamples)).toEqual(native);
});

test('stretched background combines native source crop and destination outsets on open and after save', async ({
	page,
}, info) => {
	const source = info.outputPath('combined-crop-and-outset.pptx');
	await writeFile(source, await croppedBackgroundDeck('combined-outset'));
	await loadDeck(page, source);
	// PowerPoint 16 retains both rectangles when saving the deck and paints these six points.
	const native = [
		[80, 80, 180, 255],
		[140, 80, 180, 255],
		[200, 80, 180, 255],
		[140, 140, 180, 255],
		[200, 140, 180, 255],
		[200, 140, 180, 255],
	];
	await expect.poll(() => sampleSlideBackground(page, destinationSamples)).toEqual(native);

	const saved = info.outputPath('saved-combined-crop-and-outset.pptx');
	await (await savePptxViaBackstage(page)).saveAs(saved);
	const reopened = await page.context().newPage();
	await page.close();
	await loadDeck(reopened, saved);
	await expect.poll(() => sampleSlideBackground(reopened, destinationSamples)).toEqual(native);
});

test('full-size picture background matches native PowerPoint offset on open and after save', async ({
	page,
}, info) => {
	const points: readonly SamplePoint[] = [
		[0.12, 0.42],
		[0.42, 0.18],
		[0.42, 0.42],
		[0.65, 0.6],
		[0.875, 0.875],
		[0.875, 0.42],
	];
	const native = [
		[255, 255, 255, 255],
		[255, 255, 255, 255],
		[20, 20, 180, 255],
		[80, 80, 180, 255],
		[140, 140, 180, 255],
		[140, 20, 180, 255],
	];
	const source = info.outputPath('offset-picture-destination.pptx');
	await writeFile(source, await croppedBackgroundDeck('offset'));
	await loadDeck(page, source);
	await expect.poll(() => sampleSlideBackground(page, points)).toEqual(native);

	const saved = info.outputPath('saved-offset-picture-destination.pptx');
	await (await savePptxViaBackstage(page)).saveAs(saved);
	await loadDeck(page, saved);
	await expect.poll(() => sampleSlideBackground(page, points)).toEqual(native);
});

test('fixed picture-background opacity multiplies the source alpha after open and save', async ({
	page,
}, info) => {
	const points: readonly SamplePoint[] = [
		[0.12, 0.18], // Fully transparent source stays transparent.
		[0.37, 0.18], // 128/255 source opacity becomes 64/255.
		[0.64, 0.18], // Opaque source becomes half opaque.
		[0.37, 0.305], // The foreground shape is not faded with the background.
	];
	const expected = [
		[255, 255, 255, 255],
		[211, 196, 236, 255],
		[198, 138, 218, 255],
		[238, 204, 0, 255],
	];
	// ISO/IEC 29500-1 §20.1.8.6: alphaModFix scales source alpha, not the RGB.
	// Allow one rounding level for the browser's premultiplied compositing.
	async function checkPixels(target: Page) {
		await expect
			.poll(async () => {
				const samples = await sampleSlideBackground(target, points);
				return Math.max(
					...samples.flatMap((pixel, i) =>
						pixel.map((value, channel) => Math.abs(value - expected[i]![channel]!)),
					),
				);
			})
			.toBeLessThanOrEqual(1);
	}
	const source = info.outputPath('translucent-picture-background.pptx');
	await writeFile(source, await croppedBackgroundDeck('alpha'));
	await loadDeck(page, source);
	await checkPixels(page);

	const saved = info.outputPath('saved-translucent-picture-background.pptx');
	await (await savePptxViaBackstage(page)).saveAs(saved);
	const reopened = await page.context().newPage();
	await page.close();
	await loadDeck(reopened, saved);
	await checkPixels(reopened);
});
