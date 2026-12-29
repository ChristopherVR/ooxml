import { readFileSync } from 'node:fs';
import { expect, test, type Page } from '@playwright/test';
import type { VisioViewerElement } from 'ooxml-ui/visio';
import { openDemo } from './demo-page';

const fixture = (extension: string) =>
	readFileSync(
		new URL(
			`../../src/core/visio/__fixtures__/scene-rotation-native.${extension}`,
			import.meta.url,
		),
	);
const png = (buffer: Buffer) => `data:image/png;base64,${buffer.toString('base64')}`;

// The nine panels of the Visio export. Compare the coloured area separately from the lettering,
// whose typeface can differ. Measure both labels of a pair, including the gap between them.
async function measure(page: Page, url: string) {
	return page.evaluate(async (url) => {
		const image = new Image();
		image.src = url;
		await image.decode();
		const [width, height] = [1080, 756];
		const context = new OffscreenCanvas(width, height).getContext('2d')!;
		context.fillStyle = 'white';
		context.fillRect(0, 0, width, height);
		context.drawImage(image, 0, 0, width, height);
		const { data } = context.getImageData(0, 0, width, height);
		return Array.from({ length: 9 }, (_, index) => {
			const left = (index % 3) * 360;
			const top = Math.floor(index / 3) * 252;
			let x0 = width,
				x1 = 0,
				y0 = height,
				y1 = 0,
				first = width,
				last = 0;
			for (let y = top; y < top + 252; y++) {
				// Keep the coloured fringes of the letters in Visio's PNG out of the panel bounds.
				const lettering = (index >= 3 && Math.abs(y - 378) < 20) || y >= 692;
				for (let x = left; x < left + 360; x++) {
					const at = 4 * (y * width + x);
					const r = data[at]!,
						g = data[at + 1]!,
						b = data[at + 2]!;
					if (!lettering && Math.max(r, g, b) - Math.min(r, g, b) > 60) {
						x0 = Math.min(x0, x);
						x1 = Math.max(x1, x);
						y0 = Math.min(y0, y);
						y1 = Math.max(y1, y);
					} else if (lettering && Math.max(r, g, b) < 125) {
						first = Math.min(first, x);
						last = Math.max(last, x);
					}
				}
			}
			return { box: [x0, y0, x1, y1], label: [first, last] };
		});
	}, url);
}

test('3-D turns and flat labels follow Visio on the page and in SVG', async ({ page }) => {
	await page.setViewportSize({ width: 1500, height: 1100 });
	await openDemo(page);
	await page.locator('#file').setInputFiles({
		name: 'turns.vsdx',
		mimeType: 'application/vnd.ms-visio.drawing',
		buffer: fixture('vsdx'),
	});
	await expect(page.locator('#file-name')).toHaveText('turns.vsdx');
	const viewer = page.locator('visio-viewer');
	const paper = viewer.locator('svg.paper');
	await expect(paper.locator('[data-converging] use').first()).toBeAttached();
	await page.evaluate(() => document.fonts.ready);
	const native = await measure(page, png(fixture('png')));
	const svg = await viewer.evaluate((node) => (node as VisioViewerElement).exportSvg().svg);
	const images = {
		page: png(await paper.screenshot()),
		svg: `data:image/svg+xml,${encodeURIComponent(svg)}`,
	};
	for (const [kind, url] of Object.entries(images)) {
		const shown = await measure(page, url);
		for (const [index, { box, label }] of native.entries()) {
			const tile = shown[index]!;
			const difference = (a: number[], b: number[]) =>
				Math.max(...a.map((p, i) => Math.abs(p - b[i]!)));
			expect.soft(difference(tile.box, box), `${kind} panel ${index}`).toBeLessThanOrEqual(5);
			if (index >= 3)
				expect.soft(difference(tile.label, label), `${kind} label ${index}`).toBeLessThanOrEqual(8);
		}
	}
});
