import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import native from '../../src/core/visio/__fixtures__/half-transparent-native.json' with { type: 'json' };
import { openDemo } from './demo-page';

const drawing = readFileSync(
	new URL('../../src/core/visio/__fixtures__/half-transparent-native.vsdx', import.meta.url),
);

test('classic gradients and see-through reflections have the colors Visio paints', async ({
	page,
}) => {
	await openDemo(page);
	const viewer = page.locator('visio-viewer');
	await page.locator('#file').setInputFiles({
		name: 'half.vsdx',
		mimeType: 'application/vnd.ms-visio.drawing',
		buffer: drawing,
	});
	await expect(page.locator('#file-name')).toHaveText('half.vsdx');
	const blank = await page.context().newPage();
	await blank.setViewportSize({ width: 1700, height: 1000 });
	for (const [index, name] of ['classic', 'reflections'].entries()) {
		await viewer.evaluate((node, value) => {
			(node as unknown as { pageIndex: number }).pageIndex = value;
		}, index);
		const paper = viewer.locator('svg.paper');
		const cases = native.cases.filter((entry) => entry.page === name);
		await expect(paper.locator('[data-shape-id]')).toHaveCount(cases.length + 2);
		const { markup, height } = await paper.evaluate((node) => {
			const copy = node.cloneNode(true) as SVGSVGElement;
			const [, , width, height] = copy.getAttribute('viewBox')!.split(' ').map(Number);
			copy.style.width = `${width! * 96}px`;
			copy.style.height = `${height! * 96}px`;
			copy.style.display = 'block';
			copy.style.setProperty('--vv-hairline', String(1 / 96));
			return { markup: new XMLSerializer().serializeToString(copy), height: height! };
		});
		await blank.setContent(`<body style="margin:0;background:#fff">${markup}</body>`);
		const picture = (await blank.locator('svg').first().screenshot()).toString('base64');
		const wrong = await blank.evaluate(
			async ({ picture, cases, height }) => {
				const image = new Image();
				image.src = `data:image/png;base64,${picture}`;
				await image.decode();
				const canvas = document.createElement('canvas');
				canvas.width = image.width;
				canvas.height = image.height;
				const context = canvas.getContext('2d')!;
				context.drawImage(image, 0, 0);
				return cases.flatMap(({ name, x, y, points, colors }) =>
					points.flatMap(([px, py], at) => {
						const { data } = context.getImageData(
							Math.floor((x + px!) * 96),
							Math.floor((height - y - py!) * 96),
							1,
							1,
						);
						const seen = [...data.slice(0, 3)];
						const off = seen.some(
							(value, channel) =>
								Math.abs(
									value - parseInt(colors[at]!.slice(1 + 2 * channel, 3 + 2 * channel), 16),
								) > 10,
						);
						return off ? [`${name} at ${px},${py}: ${seen.join()}, not ${colors[at]}`] : [];
					}),
				);
			},
			{ picture, cases, height },
		);
		expect(wrong).toEqual([]);
	}
	await blank.close();
});
