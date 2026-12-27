import { readFileSync } from 'node:fs';
import { inflateSync } from 'node:zlib';
import { expect, test, type Page } from '@playwright/test';
import type { VisioViewerElement } from 'ooxml-ui/visio';
import native from '../../src/core/visio/__fixtures__/picture-adjust-native.json' with { type: 'json' };
import { openDemo } from './demo-page';
import { fileBackstage } from './ribbon';

// 45 pictures of 128 by 96 pixels, one for each setting that was recorded from Visio 16.
const drawing = readFileSync(
	new URL('../../src/core/visio/__fixtures__/picture-adjust-native.vsdx', import.meta.url),
);
const [SCALE, PAGE_WIDTH, PAGE_HEIGHT] = [4, 860, 890];

/** The values of `picture-adjust-native.json`, read from a picture of the page of any size. */
async function measure(page: Page, url: string) {
	return page.evaluate(
		async ({ url, names, width, height }) => {
			const image = new Image();
			image.src = url;
			await image.decode();
			const canvas = document.createElement('canvas');
			canvas.width = width;
			canvas.height = height;
			const context = canvas.getContext('2d', { willReadFrequently: true })!;
			context.fillStyle = '#fff';
			context.fillRect(0, 0, width, height);
			context.drawImage(image, 0, 0, width, height);
			const { data } = context.getImageData(0, 0, width, height);
			const scale = width / 860;
			return names.map((name, index) => {
				const left = 10 + (index % 6) * 140;
				const top = 10 + Math.floor(index / 6) * 110;
				const pixel = (x: number, y: number) => {
					const column = Math.floor((left + x + 0.5) * scale);
					const at = (Math.floor((top + y + 0.5) * scale) * width + column) * 4;
					return Array.from(data.slice(at, at + 3));
				};
				return {
					name,
					ramp: Array.from({ length: 12 }, (_, i) => pixel(8 * (i + 4), 12)[0]!),
					patches: Array.from({ length: 16 }, (_, i) => pixel(8 * i + 4, 36)),
					see: [24, 56, 80, 96, 112].map((x) => pixel(x, 84)[0]!),
				};
			});
		},
		{
			url,
			names: native.cases.map((item) => item.name),
			width: PAGE_WIDTH * SCALE,
			height: PAGE_HEIGHT * SCALE,
		},
	);
}

/** Blur, Sharpen and Denoise have `picture-filters.spec.ts`, and the cropped picture shows other pixels. */
const compared = native.cases.filter(({ name }) => !/blur|sharpen|denoise|cropped/.test(name));
const off = (a: number[], b: number[]) => Math.max(...a.map((value, i) => Math.abs(value - b[i]!)));

function expectNative(measured: Awaited<ReturnType<typeof measure>>, allowed: number) {
	const wrong: string[] = [];
	for (const { name, ramp, patches, see } of compared) {
		const ours = measured.find((item) => item.name === name)!;
		// The half pixel between two resamplings is more than a few levels on a steep curve.
		const steep = /contrast (0.9|1)$|gamma 0$|contrast 0.75, gamma/.test(name) ? 3 : 1;
		// The ellipse cuts off the last points.
		const clipped = name === 'clipped';
		if (name !== 'contrast 1' && off(ours.ramp.slice(0, clipped ? 10 : 12), ramp) > allowed * steep)
			wrong.push(`${name}: ramp ${ours.ramp}, Visio ${ramp}`);
		if (off(ours.patches.flat(), patches.flat()) > allowed)
			wrong.push(`${name}: colours ${ours.patches}, Visio ${patches}`);
		if (off(ours.see.slice(0, clipped ? 4 : 5), see) > allowed + 3)
			wrong.push(`${name}: opacity ${ours.see}, Visio ${see}`);
	}
	expect(wrong).toEqual([]);
}

/** The colour patches of each picture in a PDF: the pixels of the test picture, uncompressed. */
function pdfPatches(pdf: Buffer): number[][] {
	const text = pdf.toString('latin1');
	const found: number[][] = [];
	const image =
		/\/Subtype \/Image \/Width 128 \/Height 96 \/ColorSpace \/DeviceRGB [^>]*?\/Length (\d+) >>\nstream\n/g;
	for (const match of text.matchAll(image)) {
		const start = match.index + match[0].length;
		const rgb = inflateSync(pdf.subarray(start, start + Number(match[1])));
		expect(rgb).toHaveLength(128 * 96 * 3);
		found.push(
			Array.from({ length: 16 }, (_, i) => {
				const at = (36 * 128 + 8 * i + 4) * 3;
				return Array.from(rgb.subarray(at, at + 3));
			}).flat(),
		);
	}
	return found;
}

test('pictures have the colours of Visio on the page, in SVG and in PDF', async ({ page }) => {
	const errors: string[] = [];
	page.on('pageerror', (error) => errors.push(error.message));
	await page.setViewportSize({ width: 1600, height: 1000 });
	await openDemo(page);
	const viewer = page.locator('visio-viewer');
	await page.locator('#file').setInputFiles({
		name: 'pictures.vsdx',
		mimeType: 'application/vnd.ms-visio.drawing',
		buffer: drawing,
	});
	await expect(page.locator('#file-name')).toHaveText('pictures.vsdx');
	await expect(viewer.locator('svg.paper image')).toHaveCount(native.cases.length);

	const svg = await viewer.evaluate((node) => (node as VisioViewerElement).exportSvg().svg);
	expectNative(await measure(page, `data:image/svg+xml,${encodeURIComponent(svg)}`), 4);

	// The page on screen shows the same pictures through its own image URLs.
	const shown = await viewer.locator('svg.paper').screenshot();
	expectNative(await measure(page, `data:image/png;base64,${shown.toString('base64')}`), 6);

	await fileBackstage(viewer, 'export');
	const downloading = page.waitForEvent('download');
	await viewer.locator('[data-backstage-action="export-pdf"]').first().click();
	const chunks: Buffer[] = [];
	for await (const chunk of (await (await downloading).createReadStream())!)
		chunks.push(Buffer.from(chunk));
	const embedded = pdfPatches(Buffer.concat(chunks));
	const missing = compared.filter(
		({ name, patches }) =>
			// Transparency is not in the pixels, so the export of Visio cannot be compared with them.
			!name.includes('transparency') &&
			!embedded.some((colors) => off(colors, patches.flat()) <= 2),
	);
	expect(missing.map(({ name }) => name)).toEqual([]);
	await expect(viewer.locator('[data-pdf-report] li').first()).toHaveText(/drawn as vectors/);
	expect(errors).toEqual([]);
});
