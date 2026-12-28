import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import { openDemo } from './demo-page';

const fixture = new URL('../../src/core/visio/__fixtures__/solids-native', import.meta.url);
type Place = [x: number, y: number, red: number, green: number, blue: number];
const measured = JSON.parse(readFileSync(new URL(`${fixture.href}.json`), 'utf8')).colors as Record<
	string,
	Place[]
>;

test('shapes in 3-D have the colors of the picture Visio 16 exports', async ({ browser }) => {
	const page = await browser.newPage({ viewport: { width: 1700, height: 1300 } });
	await openDemo(page);
	await page.locator('#file').setInputFiles({
		name: 'solids.vsdx',
		mimeType: 'application/vnd.ms-visio.drawing',
		buffer: readFileSync(new URL(`${fixture.href}.vsdx`)),
	});
	await expect(page.locator('#file-name')).toHaveText('solids.vsdx');
	const paper = page.locator('visio-viewer svg.paper');
	await expect(paper.locator('[data-bevel] image').first()).toBeAttached();
	await expect(paper.locator('[data-converging] use').first()).toBeAttached();
	const box = (await paper.boundingBox())!;
	const shot = await page.screenshot({ clip: box });
	const off = await page.evaluate(
		async ({ data, measured }) => {
			const image = await createImageBitmap(await (await fetch(data)).blob());
			const context = new OffscreenCanvas(image.width, image.height).getContext('2d')!;
			context.drawImage(image, 0, 0);
			const pixels = context.getImageData(0, 0, image.width, image.height).data;
			const scale = image.width / 15;
			return Object.entries(measured).map(([name, places]) => {
				let sum = 0;
				for (const [x, y, ...color] of places) {
					const at = 4 * (Math.floor((11 - y) * scale) * image.width + Math.floor(x * scale));
					sum += Math.max(
						...color.map((value, channel) => Math.abs(value - pixels[at + channel]!)),
					);
				}
				return [name, sum / places.length] as const;
			});
		},
		{ data: `data:image/png;base64,${shot.toString('base64')}`, measured },
	);
	expect(off.filter(([, mean]) => mean > 8)).toEqual([]);
	await page.close();
});
