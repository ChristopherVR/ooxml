import { test, expect } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import { join } from 'node:path';
import type { VisioDocument, VisioShape } from 'ooxml-core/visio';
import { openDemo } from './demo-page';

for (const sample of [
	{ name: 'opaque', directory: process.env.VISIO_NATIVE_FILL_PATTERNS_DIR },
	{ name: 'alpha', directory: process.env.VISIO_NATIVE_FILL_PATTERNS_ALPHA_DIR },
	{ name: 'rotated', directory: process.env.VISIO_NATIVE_FILL_PATTERNS_ROTATED_DIR },
	{ name: 'scaled', directory: process.env.VISIO_NATIVE_FILL_PATTERNS_SCALED_DIR },
	{ name: 'flip-x', directory: process.env.VISIO_NATIVE_FILL_PATTERNS_FLIP_X_DIR },
	{ name: 'flip-y', directory: process.env.VISIO_NATIVE_FILL_PATTERNS_FLIP_Y_DIR },
	{ name: 'grouped', directory: process.env.VISIO_NATIVE_FILL_PATTERNS_GROUPED_DIR },
	{ name: 'group-flipped', directory: process.env.VISIO_NATIVE_FILL_PATTERNS_GROUP_FLIPPED_DIR },
	{ name: 'oblique', directory: process.env.VISIO_NATIVE_FILL_PATTERNS_OBLIQUE_DIR },
	{ name: 'radial', directory: process.env.VISIO_NATIVE_RADIAL_FILLS_DIR },
	{ name: 'radial-alpha', directory: process.env.VISIO_NATIVE_RADIAL_FILLS_ALPHA_DIR },
]) {
	const directory = sample.directory;
	// Visio exports classic radial gradients to SVG with larger radii than it paints on the page.
	const radial = sample.name.startsWith('radial');
	const firstPattern = radial ? 36 : 2,
		patternCount = radial ? 5 : 23;
	for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid']) {
		test(`${framework}: ${sample.name} native fills match live and exported SVG`, async ({
			page,
		}) => {
			test.skip(!directory, 'Set VISIO_NATIVE_FILL_PATTERNS_DIR to the native oracle directory.');
			await openDemo(
				page,
				framework === 'vanilla' ? '/demo/?sample=1' : `/demo-${framework}/?sample=1`,
			);
			await page.locator('#file').setInputFiles(join(directory!, 'fill-patterns.vsdx'));
			await expect(page.locator('#file-name')).toHaveText('fill-patterns.vsdx');
			const references = await Promise.all(
				Array.from({ length: patternCount }, (_, index) =>
					readFile(
						join(directory!, `pattern-${index + firstPattern}.${radial ? 'png' : 'svg'}`),
						radial ? 'base64' : 'utf8',
					),
				),
			);
			const { results, groupDepths } = await page.evaluate(
				async ({ references, firstPattern, radial }) => {
					const load = (path: string) => import(/* @vite-ignore */ path);
					const { exportPageSvg, renderPage } = await load('/test-api.js');
					const model = (
						document.querySelector('visio-viewer') as unknown as { document: VisioDocument }
					).document;
					const groupDepth = (shapes: readonly VisioShape[]): number =>
						Math.max(
							0,
							...shapes.map((shape) =>
								shape.kind === 'group' ? 1 + groupDepth(shape.children) : 0,
							),
						);
					const raster = async (source: string, ppi?: number) => {
						const capture = radial && ppi === undefined;
						const image = new Image();
						image.src = capture
							? 'data:image/png;base64,' + source
							: 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(source);
						await image.decode();
						// The recorder draws a 2 by 1 inch tile centred on a 4 by 3 inch page.
						// Page.Export may crop the PNG to the drawing.
						const cropped = capture && image.width === 2 * image.height;
						const dpi = capture ? (cropped ? image.height : image.height / 3) : (ppi ?? 144);
						if (
							!Number.isInteger(dpi) ||
							dpi < 3 ||
							(capture && !cropped && image.width !== dpi * 4)
						)
							throw new Error('Expected a 2 by 1 inch tile or a 4 by 3 inch page.');
						const canvas = document.createElement('canvas');
						canvas.width = dpi * 4;
						canvas.height = dpi * 3;
						const context = canvas.getContext('2d')!;
						context.fillStyle = 'white';
						context.fillRect(0, 0, canvas.width, canvas.height);
						if (cropped) context.drawImage(image, dpi, dpi);
						else context.drawImage(image, 0, 0, canvas.width, canvas.height);
						const pixels = radial
							? context.getImageData(0, 0, canvas.width, canvas.height)
							: context.getImageData(156, 156, 96, 96);
						return { dpi, data: pixels.data };
					};
					const differences = [];
					for (let index = 0; index < model.pages.length; index++) {
						const { data: expected, dpi } = await raster(references[index]!);
						const live = renderPage(model, model.pages[index]);
						const copy = live.svg.cloneNode(true) as SVGSVGElement;
						for (const image of copy.querySelectorAll('image')) {
							const href = image.getAttribute('href');
							if (!href?.startsWith('blob:')) continue;
							const bytes = new Uint8Array(await (await fetch(href)).arrayBuffer());
							image.setAttribute(
								'href',
								`data:image/png;base64,${btoa(String.fromCharCode(...bytes))}`,
							);
						}
						const sources = [
							new XMLSerializer().serializeToString(copy),
							exportPageSvg(model, index).svg,
						];
						let livePage: Uint8ClampedArray | undefined;
						for (const source of sources) {
							const { data: actual } = await raster(source, dpi);
							if (livePage && actual.some((value, byte) => value !== livePage![byte]))
								throw new Error(
									`Live and exported pages differ for pattern ${index + firstPattern}.`,
								);
							livePage = actual;
							let maximum = 0,
								count = 0;
							for (let byte = 0; byte < expected.length; byte++) {
								const difference = Math.abs(actual[byte]! - expected[byte]!);
								if (!difference) continue;
								if (radial) {
									const pixel = Math.floor(byte / 4);
									const x = pixel % (4 * dpi),
										y = Math.floor(pixel / (4 * dpi));
									// Allow rounding inside the gradient only. Keep white margins exact.
									if (x < dpi || x >= 3 * dpi || y < dpi || y >= 2 * dpi)
										throw new Error(
											`Unexpected paint at (${x},${y}) for pattern ${index + firstPattern}.`,
										);
									// Visio antialiases the outer row and column of the tile.
									if (x === dpi || x === 3 * dpi - 1 || y === dpi || y === 2 * dpi - 1) continue;
								}
								maximum = Math.max(maximum, difference);
								count++;
							}
							differences.push({ pattern: index + firstPattern, maximum, count });
						}
						live.dispose();
					}
					return {
						results: differences,
						groupDepths: model.pages.map((page) => groupDepth(page.shapes)),
					};
				},
				{ references, firstPattern, radial },
			);
			if (sample.name.startsWith('group')) expect(groupDepths).toEqual(Array(23).fill(2));
			expect(results).toHaveLength(patternCount * 2);
			// Visio and Chromium differ by up to four channel levels on the PNG interiors.
			const tolerance = radial ? 4 : 0;
			if (results.some((result) => result.maximum > tolerance))
				await test.info().attach('native-fill-differences', {
					body: JSON.stringify(results, null, 2),
					contentType: 'application/json',
				});
			for (const result of results)
				expect(
					result.maximum,
					`pattern ${result.pattern}: ${result.count} differing channels`,
				).toBeLessThanOrEqual(tolerance);
		});
	}
}
