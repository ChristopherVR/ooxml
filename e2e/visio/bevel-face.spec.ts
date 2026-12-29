import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import { openDemo } from './demo-page';

const fixture = new URL('../../src/core/visio/__fixtures__/bevel-scene-native', import.meta.url);
const measured = JSON.parse(readFileSync(new URL(`${fixture.href}.json`), 'utf8')) as {
	colours: Record<string, { face: [number, number, number] }>;
};

// What a browser makes of it: Chromium once painted these faces nearly black.
for (const scale of [1, 2])
	test(`the face of a beveled shape keeps its colour at ${scale} device pixels`, async ({
		browser,
	}) => {
		const page = await browser.newPage({
			deviceScaleFactor: scale,
			viewport: { width: 1400, height: 1000 },
		});
		await openDemo(page);
		await page.locator('#file').setInputFiles({
			name: 'bevels.vsdx',
			mimeType: 'application/vnd.ms-visio.drawing',
			buffer: readFileSync(new URL(`${fixture.href}.vsdx`)),
		});
		await expect(page.locator('#file-name')).toHaveText('bevels.vsdx');
		// The flat ones come first, then turned groups.
		const bevels = page.locator('visio-viewer svg.paper [data-bevel]');
		await expect(bevels.first().locator('image')).toBeAttached();
		const faces = Object.entries(measured.colours);
		for (const [index, [name, { face }]] of faces.entries()) {
			const box = (await bevels.nth(index).boundingBox())!;
			const shot = await page.screenshot({
				clip: { x: box.x + box.width / 2 - 2, y: box.y + box.height / 2 - 2, width: 4, height: 4 },
			});
			const pixel = await page.evaluate(
				async (data) => {
					const image = await createImageBitmap(await (await fetch(data)).blob());
					const context = new OffscreenCanvas(1, 1).getContext('2d')!;
					context.drawImage(image, 0, 0, 1, 1);
					return [...context.getImageData(0, 0, 1, 1).data].slice(0, 3);
				},
				`data:image/png;base64,${shot.toString('base64')}`,
			);
			for (const [channel, value] of pixel.entries())
				expect(Math.abs(value - face[channel]!), `${name}: ${pixel}`).toBeLessThan(16);
		}
		await page.close();
	});
