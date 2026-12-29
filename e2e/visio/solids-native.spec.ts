import { readFileSync } from 'node:fs';
import { expect, test, type Browser } from '@playwright/test';
import { openDemo } from './demo-page';

type Place = [x: number, y: number, red: number, green: number, blue: number];

/** Opens a drawing of 15 by 11 inches, and tells how far each shape is from its colors in Visio 16. */
async function compare(browser: Browser, name: string, ready: readonly string[]) {
	const fixture = new URL(`../../src/core/visio/__fixtures__/${name}`, import.meta.url);
	const measured = JSON.parse(readFileSync(new URL(`${fixture.href}.json`), 'utf8'))
		.colors as Record<string, Place[]>;
	const page = await browser.newPage({ viewport: { width: 1700, height: 1300 } });
	await openDemo(page);
	await page.locator('#file').setInputFiles({
		name: `${name}.vsdx`,
		mimeType: 'application/vnd.ms-visio.drawing',
		buffer: readFileSync(new URL(`${fixture.href}.vsdx`)),
	});
	await expect(page.locator('#file-name')).toHaveText(`${name}.vsdx`);
	const paper = page.locator('visio-viewer svg.paper');
	for (const part of ready) await expect(paper.locator(part).first()).toBeAttached();
	const box = (await paper.boundingBox())!;
	const shot = await page.screenshot({ clip: box });
	const off = await page.evaluate(
		async ({ data, measured }) => {
			const image = await createImageBitmap(await (await fetch(data)).blob());
			const context = new OffscreenCanvas(image.width, image.height).getContext('2d')!;
			context.drawImage(image, 0, 0);
			const pixels = context.getImageData(0, 0, image.width, image.height).data;
			const scale = image.width / 15;
			return Object.entries(measured)
				.filter(([, places]) => places.length)
				.map(([name, places]) => {
					let sum = 0;
					for (const [x, y, ...color] of places) {
						const [column, row] = [Math.floor(x * scale), Math.floor((11 - y) * scale)];
						// A page on the screen starts anywhere in a pixel.
						const near = [-1, 0, 1].flatMap((dx) => [-1, 0, 1].map((dy) => [dx, dy] as const));
						sum += Math.min(
							...near.map(([dx, dy]) => {
								const at = 4 * ((row + dy) * image.width + column + dx);
								return Math.max(
									...color.map((value, channel) => Math.abs(value - pixels[at + channel]!)),
								);
							}),
						);
					}
					return [name, sum / places.length] as const;
				});
		},
		{ data: `data:image/png;base64,${shot.toString('base64')}`, measured },
	);
	await page.close();
	// Where a closed custom line starts, Visio has another repeat on top: one place of each such shape.
	return off.filter(([shape, mean]) => !(mean <= (shape.startsWith('bent') ? 12 : 9)));
}

test('shapes in 3-D have the colors of the picture Visio 16 exports', async ({ browser }) => {
	const ready = ['[data-bevel] image', '[data-converging] use'];
	expect(await compare(browser, 'solids-native', ready)).toEqual([]);
});

test('custom patterns with pictures and gradients have them too, also in 3-D', async ({
	browser,
}) => {
	expect(await compare(browser, 'pattern-parts-native', ['[data-bevel] image'])).toEqual([]);
});

test('the walls of every material have the colors of that picture', async ({ browser }) => {
	expect(await compare(browser, 'solid-sides-native', ['[data-solid]', '[data-glow]'])).toEqual([]);
});
