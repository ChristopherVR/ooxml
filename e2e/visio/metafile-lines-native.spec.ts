import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import type { VisioViewerElement } from 'ooxml-ui/visio';
import native from '../../src/core/visio/__fixtures__/metafile-lines-native.json' with { type: 'json' };
import { openDemo } from './demo-page';

const drawing = readFileSync(
	new URL('../../src/core/visio/__fixtures__/metafile-lines-native.vsdx', import.meta.url),
);

/**
 * How dark the grille of upright lines, one unit wide and six apart, is in Visio's PNG exports, by
 * the size of a unit in pixels. Lines drawn at their own width would give a sixth each time.
 */
const VISIO_DARKNESS = new Map([
	[0.768, 0.22],
	[0.384, 0.43],
	[0.192, 0.78],
	[0.096, 0.96],
]);

test('thin lines of a metafile picture stay as dark as in Visio at every zoom', async ({
	page,
}) => {
	await page.setViewportSize({ width: 1700, height: 1300 });
	await openDemo(page);
	const viewer = page.locator('visio-viewer');
	await page.locator('#file').setInputFiles({
		name: 'lines.vsdx',
		mimeType: 'application/vnd.ms-visio.drawing',
		buffer: drawing,
	});
	await expect(page.locator('#file-name')).toHaveText('lines.vsdx');
	const paper = viewer.locator('svg.paper');
	await expect(paper.locator('svg path').first()).toBeAttached();
	const first = await paper.elementHandle();
	for (const zoom of [1, 0.5, 2, 1]) {
		await viewer.evaluate((node, value) => {
			(node as VisioViewerElement).zoom = value;
		}, zoom);
		await expect
			.poll(() => paper.evaluate((node) => Math.round(node.getBoundingClientRect().width)))
			.toBe(8 * 96 * zoom);
		// The page is not drawn anew.
		expect(await paper.evaluate((node, before) => node === before, first)).toBe(true);
		const markup = await paper.evaluate((node) => new XMLSerializer().serializeToString(node));
		const blank = await page.context().newPage();
		await blank.setViewportSize({ width: 1700, height: 1300 });
		await blank.setContent(`<body style="margin:0;background:#fff">${markup}</body>`);
		const picture = (await blank.locator('svg').first().screenshot()).toString('base64');
		const { darkness, pens } = await blank.evaluate(
			async ({ picture, pictures, inch }) => {
				const image = new Image();
				image.src = `data:image/png;base64,${picture}`;
				await image.decode();
				const canvas = document.createElement('canvas');
				canvas.width = image.width;
				canvas.height = image.height;
				const context = canvas.getContext('2d')!;
				context.drawImage(image, 0, 0);
				const darkness = pictures.map(({ x, y, width, height }) => {
					// Units 620 to 940 across and 60 to 220 down, out of 1000 by 500.
					const at = (across: number, down: number) => [
						Math.round((x + (across / 1000 - 0.5) * width) * inch),
						Math.round((6 - y + (down / 500 - 0.5) * height) * inch),
					];
					const [left, top] = at(620, 60);
					const [right, bottom] = at(940, 220);
					const { data } = context.getImageData(left!, top!, right! - left!, bottom! - top!);
					let sum = 0;
					for (let index = 1; index < data.length; index += 4) sum += 1 - data[index]! / 255;
					return sum / (data.length / 4);
				});
				// The enlarged picture starts at 0.2 inches and is cropped from 16 inches.
				// Measure the ink across the first two upright lines, as in the native recording.
				const pens = [50, 110].map((unit) => {
					const x = Math.round((0.2 + (unit / 1000) * 16) * inch);
					const { data } = context.getImageData(x - 8, Math.round(4.5 * inch), 16, 1);
					let width = 0;
					for (let index = 1; index < data.length; index += 4) width += 1 - data[index]! / 255;
					return width;
				});
				return { darkness, pens };
			},
			{
				picture,
				pictures: native.pictures.filter(({ name }) => /natural|half|wide/.test(name)),
				inch: 96 * zoom,
			},
		);
		await blank.close();
		const enlarged = native.measured.find(
			(item) => item.picture === 'enlarged' && item.dpi === 96 * zoom,
		);
		if (enlarged)
			enlarged.pens.forEach((expected, index) => {
				expect(Math.abs(pens[index]! - expected), `pen ${index} at zoom ${zoom}`).toBeLessThan(
					0.15,
				);
			});
		for (const [index, width] of [4, 2, 4].entries()) {
			const visio = VISIO_DARKNESS.get(Number(((width * 96 * zoom) / 1000).toFixed(3)))!;
			expect(Math.abs(darkness[index]! - visio), `${zoom} ${index}`).toBeLessThan(0.04);
		}
	}
});
