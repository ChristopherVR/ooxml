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
