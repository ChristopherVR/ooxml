import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import native from '../../src/core/visio/__fixtures__/line-outlines-native.json' with { type: 'json' };
import { openDemo } from './demo-page';

const drawing = readFileSync(
	new URL('../../src/core/visio/__fixtures__/line-outlines-native.vsdx', import.meta.url),
);

/** Samples of 48 by 48 that may differ in one case: of ends and corners that lie on a sample. */
const ALLOWED = 3;

test('compound lines, dashes, corners and arrowheads cover what Visio paints', async ({ page }) => {
	await openDemo(page);
	const viewer = page.locator('visio-viewer');
	await page.locator('#file').setInputFiles({
		name: 'outlines.vsdx',
		mimeType: 'application/vnd.ms-visio.drawing',
		buffer: drawing,
	});
	await expect(page.locator('#file-name')).toHaveText('outlines.vsdx');
	const blank = await page.context().newPage();
	await blank.setViewportSize({ width: 1700, height: 900 });
	const names = [...new Set(native.cases.map((entry) => entry.page))];
	for (const [index, name] of names.entries()) {
		await viewer.evaluate((node, value) => {
			(node as unknown as { pageIndex: number }).pageIndex = value;
		}, index);
		const paper = viewer.locator('svg.paper');
		const cases = native.cases.filter((entry) => entry.page === name);
		await expect(paper.locator('[data-shape-id]')).toHaveCount(cases.length + 2);
		const markup = await paper.evaluate((node) => {
			const copy = node.cloneNode(true) as SVGSVGElement;
			const [, , width, height] = copy.getAttribute('viewBox')!.split(' ').map(Number);
			copy.style.width = `${width! * 96}px`;
			copy.style.height = `${height! * 96}px`;
			copy.style.display = 'block';
			copy.style.setProperty('--vv-hairline', String(1 / 96));
			return new XMLSerializer().serializeToString(copy);
		});
		await blank.setContent(`<body style="margin:0;background:#fff">${markup}</body>`);
		const picture = (await blank.locator('svg').first().screenshot()).toString('base64');
		const wrong = await blank.evaluate(
			async ({ picture, cases }) => {
				const image = new Image();
				image.src = `data:image/png;base64,${picture}`;
				await image.decode();
				const canvas = document.createElement('canvas');
				canvas.width = image.width;
				canvas.height = image.height;
				const context = canvas.getContext('2d')!;
				context.drawImage(image, 0, 0);
				return cases.map(({ name, column, row, ink, sure }) => {
					const { data } = context.getImageData(192 * column, 192 * row, 192, 192);
					const [dark, certain] = [atob(ink), atob(sure)];
					const bit = (text: string, at: number) =>
						!!(text.charCodeAt(at >> 3) & (128 >> (at & 7)));
					let count = 0;
					for (let at = 0; at < 48 * 48; at++) {
						const [x, y] = [4 * (at % 48) + 2, 4 * Math.floor(at / 48) + 2];
						const drawn = data[4 * (192 * y + x)]! < 128;
						if (bit(certain, at) && drawn !== bit(dark, at)) count++;
					}
					return { name, count };
				});
			},
			{ picture, cases },
		);
		expect(wrong.filter(({ count }) => count > ALLOWED)).toEqual([]);
	}
	await blank.close();
});
