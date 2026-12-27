import { test, expect } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import { openDemo } from './demo-page';

const fixtures = new URL('../../src/core/visio/__fixtures__/', import.meta.url);
const read = (name: string) => readFile(new URL(name, fixtures));

/** What Visio 16 does with these and we do not: see `group-effects-native.md`. */
const DIFFERENT = new Set([
	'hidden member',
	'hidden member, shadow',
	'group itself hidden, glow',
	'group shadow, reflected member',
	'soft edges and shadow',
]);
/**
 * How far the colours of a case may lie from Visio's on average, of 255. Without the glow of a group
 * they are 10 to 53 apart, without its reflection 3 to 14. Visio rounds a glow to whole pixels. The
 * theme's own effects are too faint to be told apart here: `render-copies.test.ts` checks those.
 */
const limit = (page: string, name: string) =>
	(/glow|theme/.test(`${page} ${name}`) ? 8 : 3) +
	// Fonts differ between machines.
	(/text/.test(name) ? 3 : 0);

for (const name of ['glow', 'reflection', 'soft', 'mixed', 'theme']) {
	test(`paints the ${name} page of the group effects as Visio 16 does`, async ({ page }) => {
		const recorded = JSON.parse(await read('group-effects-native.json').then(String)) as {
			pixelsPerInch: number;
			cases: { page: string; name: string; left: number; bottom: number }[];
		};
		const cases = recorded.cases.filter((entry) => entry.page === name);
		await openDemo(page);
		const file = name === 'theme' ? 'group-effects-theme-native.vsdx' : 'group-effects-native.vsdx';
		await page.locator('#file').setInputFiles({
			name: file,
			mimeType: 'application/vnd.ms-visio.drawing',
			buffer: await read(file),
		});
		await expect(page.locator('#file-name')).toHaveText(file);
		const results = await page.evaluate(
			async ({ name, cases, png, native }) => {
				const load = (path: string) => import(/* @vite-ignore */ path);
				const { renderPage, exportPageSvg } = await load('/test-api.js');
				const { document: model } = document.querySelector('visio-viewer') as unknown as {
					document: { pages: { name: string; width: number; height: number }[] };
				};
				const index = model.pages.findIndex((candidate) => candidate.name === name);
				const { width, height } = model.pages[index]!;
				// Coarse on purpose: a line that lies half a pixel elsewhere is not a difference.
				const scale = 16;
				const raster = async (url: string, ppi?: number) => {
					const image = new Image();
					image.src = url;
					await image.decode();
					const fine = document.createElement('canvas');
					[fine.width, fine.height] = [Math.ceil(width * 96), Math.ceil(height * 96)];
					const context = fine.getContext('2d')!;
					context.fillStyle = 'white';
					context.fillRect(0, 0, fine.width, fine.height);
					if (ppi) {
						// Visio cuts the picture at the frame, 0.045 inches inside the page.
						const [w, h] = [(image.width * 96) / ppi, (image.height * 96) / ppi];
						context.drawImage(image, 0.045 * 96, fine.height - 0.045 * 96 - h, w, h);
					} else context.drawImage(image, 0, fine.height - height * 96, width * 96, height * 96);
					const { data } = context.getImageData(0, 0, fine.width, fine.height);
					const step = 96 / scale;
					/** The mean colour of a small square, counted from the bottom left of the page. */
					return (x: number, y: number) => {
						const mean = [0, 0, 0];
						for (let j = 0; j < step; j++)
							for (let i = 0; i < step; i++) {
								const at = ((fine.height - 1 - y * step - j) * fine.width + x * step + i) * 4;
								for (let channel = 0; channel < 3; channel++)
									mean[channel]! += data[at + channel]! / (step * step);
							}
						return mean;
					};
				};
				const reference = await raster(`data:image/png;base64,${png}`, native);
				const live = renderPage(model, model.pages[index]);
				const results: { view: string; name: string; difference: number }[] = [];
				for (const [view, source] of [
					['live', new XMLSerializer().serializeToString(live.svg)],
					['export', exportPageSvg(model, index).svg],
				] as const) {
					const url = URL.createObjectURL(new Blob([source], { type: 'image/svg+xml' }));
					const drawn = await raster(url);
					URL.revokeObjectURL(url);
					for (const { name, left, bottom } of cases) {
						// The pictures of a live page cannot be loaded from a copy of it.
						if (view === 'live' && name.includes('picture')) continue;
						let sum = 0;
						for (let y = 1; y < 3 * scale - 1; y++)
							for (let x = 1; x < 3 * scale - 1; x++) {
								const at = [Math.round(left * scale) + x, Math.round(bottom * scale) + y] as const;
								const [ours, theirs] = [drawn(...at), reference(...at)];
								sum += Math.max(...ours.map((value, i) => Math.abs(value - theirs[i]!)));
							}
						results.push({ view, name, difference: sum / (3 * scale - 2) ** 2 });
					}
				}
				live.dispose();
				return results;
			},
			{
				name,
				cases,
				png: (await read(`group-effects-native-${name}.png`)).toString('base64'),
				native: recorded.pixelsPerInch,
			},
		);
		expect(new Set(results.map((result) => result.name)).size).toBe(cases.length);
		await test.info().attach('differences', {
			body: JSON.stringify(results, null, '\t'),
			contentType: 'application/json',
		});
		for (const { view, name: entry, difference } of results)
			if (!DIFFERENT.has(entry))
				expect.soft(difference, `${entry} (${view})`).toBeLessThan(limit(name, entry));
	});
}
