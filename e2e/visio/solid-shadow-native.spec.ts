import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import type { VisioViewerElement } from 'ooxml-ui/visio';
import { openDemo } from './demo-page';

const read = (type: string) =>
	readFileSync(
		new URL(`../../src/core/visio/__fixtures__/solid-shadow-native.${type}`, import.meta.url),
	);

test('shadows fall behind turned faces and the back of a picture stays visible at depth', async ({
	page,
}) => {
	await openDemo(page);
	const viewer = page.locator('visio-viewer');
	await page.locator('#file').setInputFiles({
		name: 'shadows.vsdx',
		mimeType: 'application/vnd.ms-visio.drawing',
		buffer: read('vsdx'),
	});
	await expect(page.locator('#file-name')).toHaveText('shadows.vsdx');
	await expect(viewer.locator('svg.paper [data-extrusion] path').first()).toBeAttached();
	const result = await viewer.evaluate(
		async (node, native) => {
			const { svg } = (node as VisioViewerElement).exportSvg();
			const width = 1800,
				height = 2304;
			async function pixels(url: string) {
				const image = new Image();
				image.src = url;
				await image.decode();
				const canvas = new OffscreenCanvas(width, height).getContext('2d')!;
				canvas.fillStyle = 'white';
				canvas.fillRect(0, 0, width, height);
				canvas.drawImage(image, 0, 0, width, height);
				return canvas.getImageData(0, 0, width, height).data;
			}
			const ref = await pixels(native);
			const shown = await pixels('data:image/svg+xml,' + encodeURIComponent(svg));
			const shadow = (p: Uint8ClampedArray, i: number) =>
				Math.abs(p[i]! - 140) < 14 &&
				Math.abs(p[i + 1]! - 58) < 14 &&
				Math.abs(p[i + 2]! - 162) < 14;
			// The exports round a rotated edge to different pixels. Check both missing and extra ink.
			const near = (pixels: Uint8ClampedArray, at: number) => {
				for (let dy = -3; dy <= 3; dy++)
					for (let dx = -3; dx <= 3; dx++)
						if (shadow(pixels, at + 4 * (dy * width + dx))) return true;
				return false;
			};
			return Array.from({ length: 40 }, (_, i) => {
				const x = (i % 5) * 360,
					y = Math.floor(i / 5) * 288;
				let miss = 0,
					area = 0;
				for (let row = y; row < y + 288; row++)
					for (let col = x; col < x + 360; col++) {
						const at = 4 * (row * width + col);
						const wanted = shadow(ref, at);
						if (wanted) area++;
						if (wanted !== shadow(shown, at) && !near(wanted ? shown : ref, at)) miss++;
					}
				// The last two rows show the two sides of each picture. Look in each quadrant and
				// where the right wall is exposed on the backs of pictures without a fill.
				let delta = 0;
				if (i >= 30) {
					const centre = i < 35 && i % 5 ? (i % 5 >= 3 ? 30 : 18) : 0;
					for (const dy of [-23, 23]) {
						const beyond = i % 5 >= 3 ? 102 : 92;
						for (const dx of [centre - 42, centre + 42, ...(i % 5 ? [beyond] : [])]) {
							const at = 4 * ((y + 144 + dy) * width + x + 180 + dx);
							for (let c = at; c < at + 3; c++)
								delta = Math.max(delta, Math.abs(shown[c]! - ref[c]!));
						}
					}
				}
				return { miss, area, delta };
			});
		},
		'data:image/png;base64,' + read('png').toString('base64'),
	);
	for (const [index, { area, miss, delta }] of result.entries()) {
		expect.soft(area, `shadow ${index}`).toBeGreaterThan(1000);
		expect.soft(miss, `shadow ${index} of ${area} pixels`).toBe(0);
		expect.soft(delta, `picture ${index}`).toBeLessThan(5);
	}
});
