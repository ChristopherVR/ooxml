import { readFileSync } from 'node:fs';
import { inflateSync } from 'node:zlib';
import { expect, test, type Locator, type Page } from '@playwright/test';
import type { VisioViewerElement } from 'ooxml-ui/visio';
import native from '../../src/core/visio/__fixtures__/picture-filters-native.json' with { type: 'json' };
import { openDemo } from './demo-page';
import { exportSvgCommand, fileBackstage } from './ribbon';

const fixture = (name: string) =>
	readFileSync(
		new URL(`../../src/core/visio/__fixtures__/picture-filters-native.${name}`, import.meta.url),
	);
// Visio 16's own export of 34 pictures, a page of 6 by 6 cells of 50 by 50 picture pixels.
const [PAGE_WIDTH, PAGE_HEIGHT] = [300, 300];
const NOTICE = 'The blur, sharpening or noise reduction of a picture is not shown.';

interface Pixels {
	width: number;
	height: number;
	/** RGBA. */
	data: number[];
}

/** Pictures decoded by the page, at their own size or drawn at `width` by `height`. */
const decode = (page: Page, urls: string[], width?: number, height?: number): Promise<Pixels[]> =>
	page.evaluate(
		({ urls, width, height }) =>
			Promise.all(
				urls.map(async (url) => {
					const image = new Image();
					image.src = url;
					await image.decode();
					const canvas = document.createElement('canvas');
					canvas.width = width ?? image.naturalWidth;
					canvas.height = height ?? image.naturalHeight;
					const context = canvas.getContext('2d', { willReadFrequently: true })!;
					context.drawImage(image, 0, 0, canvas.width, canvas.height);
					const { data } = context.getImageData(0, 0, canvas.width, canvas.height);
					return { width: canvas.width, height: canvas.height, data: [...data] };
				}),
			),
		{ urls, width, height },
	);

/** Visio's export smooths a little: `picture-adjust-native.md`. */
const EXPORT = [-0.026, 0.0938, 0.8644, 0.0938, -0.026];

/** The mean difference of the picture in case `index` from Visio's export, in levels of 255. */
function difference(ours: Pixels, visio: Pixels, index: number): number {
	const [width, height] = native.cases[index]!.size as [number, number];
	expect([ours.width, ours.height]).toEqual([width, height]);
	const held = (value: number, most: number) => Math.max(0, Math.min(most, value));
	const read = (x: number, y: number, channel: number): [number, number] => {
		if (x < 0 || y < 0 || x >= width || y >= height) return [0, 0];
		const at = (y * width + x) * 4;
		const cover = ours.data[at + 3]!;
		return [(ours.data[at + channel]! * cover) / 255, cover];
	};
	const along = (sample: (offset: number) => [number, number]): [number, number] => {
		const sum = [0, 0];
		EXPORT.forEach((weight, i) => {
			const [color, cover] = sample(i - 2);
			sum[0]! += weight * color;
			sum[1]! += weight * cover;
		});
		const cover = held(sum[1]!, 255);
		return [held(sum[0]!, cover), cover];
	};
	const left = 50 * (index % native.columns) + 5;
	const top = 50 * Math.floor(index / native.columns) + 5;
	let total = 0;
	for (let y = 0; y < height; y++)
		for (let x = 0; x < width; x++)
			for (let channel = 0; channel < 3; channel++) {
				const [color, cover] = along((down) =>
					along((across) => read(x + across, y + down, channel)),
				);
				const at = ((top + y) * visio.width + left + x) * 4 + channel;
				total += Math.abs(color + 255 - cover - visio.data[at]!);
			}
	return total / (width * height * 3);
}

/** The recorded picture `index` cut out of a page with one pixel for one of the picture. */
function cutOut(page: Pixels, index: number): Pixels {
	const [width, height] = native.cases[index]!.size as [number, number];
	const data: number[] = [];
	for (let y = 0; y < height; y++) {
		const row = 50 * Math.floor(index / native.columns) + 5 + y;
		const start = (row * page.width + 50 * (index % native.columns) + 5) * 4;
		data.push(...page.data.slice(start, start + width * 4));
	}
	return { width, height, data };
}

async function openDrawing(page: Page, name: string, buffer: Buffer): Promise<Locator> {
	await page.locator('#file').setInputFiles({
		name,
		mimeType: 'application/vnd.ms-visio.drawing',
		buffer,
	});
	await expect(page.locator('#file-name')).toHaveText(name);
	return page.locator('visio-viewer');
}

/** The opaque pictures of a PDF, as RGBA. */
function pdfPictures(pdf: Buffer): Pixels[] {
	const text = pdf.toString('latin1');
	const found: Pixels[] = [];
	const image =
		/\/Subtype \/Image \/Width (\d+) \/Height (\d+) \/ColorSpace \/DeviceRGB [^>]*?\/Length (\d+) >>\nstream\n/g;
	for (const match of text.matchAll(image)) {
		const start = match.index + match[0].length;
		const rgb = inflateSync(pdf.subarray(start, start + Number(match[3])));
		found.push({
			width: Number(match[1]),
			height: Number(match[2]),
			data: Array.from({ length: (rgb.length / 3) * 4 }, (_, i) =>
				i % 4 === 3 ? 255 : rgb[Math.floor(i / 4) * 3 + (i % 4)]!,
			),
		});
	}
	return found;
}

async function exportedPdf(page: Page, viewer: Locator): Promise<Buffer> {
	await fileBackstage(viewer, 'export');
	const downloading = page.waitForEvent('download');
	await viewer.locator('[data-backstage-action="export-pdf"]').first().click();
	const chunks: Buffer[] = [];
	for await (const chunk of (await (await downloading).createReadStream())!)
		chunks.push(Buffer.from(chunk));
	return Buffer.concat(chunks);
}

test('blurred, sharpened and denoised pictures look as in Visio on the page, in SVG and in PDF', async ({
	page,
}) => {
	const errors: string[] = [];
	page.on('pageerror', (error) => errors.push(error.message));
	await openDemo(page);
	const [visio] = await decode(page, [
		`data:image/png;base64,${fixture('png').toString('base64')}`,
	]);
	const viewer = await openDrawing(page, 'filters.vsdx', fixture('vsdx'));
	const names = native.cases.map((item) => item.name);
	const pictures = viewer.locator('svg.paper image');
	await expect(pictures).toHaveCount(names.length);
	// Each filtered picture has a URL of its own once it is ready.
	const settings = new Set(names.filter((name) => !/neutral|from the master/.test(name)));
	await expect
		.poll(() =>
			pictures.evaluateAll((all) => new Set(all.map((one) => one.getAttribute('href'))).size),
		)
		.toBeGreaterThanOrEqual(settings.size);

	// Colours are a filter over the picture on the page, so that one case is compared in the SVG.
	const urls = await pictures.evaluateAll((all) => all.map((one) => one.getAttribute('href')!));
	const shown = await decode(page, urls);
	const wrong = (measured: (Pixels | undefined)[], skip: RegExp, allowed: number) =>
		measured.flatMap((ours, index) => {
			const name = names[index]!;
			if (skip.test(name)) return [];
			const mean = ours ? difference(ours, visio!, index) : Infinity;
			return mean > allowed ? [`${name}: ${mean.toFixed(1)}`] : [];
		});
	expect(wrong(shown, /colours/, 1.5)).toEqual([]);

	const exported = await viewer.evaluate((node) => (node as VisioViewerElement).exportSvg());
	expect(exported.diagnostics.map((note) => note.message)).not.toContain(NOTICE);
	const [drawn] = await decode(
		page,
		[`data:image/svg+xml,${encodeURIComponent(exported.svg)}`],
		PAGE_WIDTH,
		PAGE_HEIGHT,
	);
	expect(
		wrong(
			names.map((_, index) => cutOut(drawn!, index)),
			// Those are drawn at twice the size of the others.
			/^(small|tall|wide|seven)/,
			2,
		),
	).toEqual([]);

	const embedded = pdfPictures(await exportedPdf(page, viewer));
	const best = names.map((_, index) => {
		const [width, height] = native.cases[index]!.size;
		const same = embedded.filter((item) => item.width === width && item.height === height);
		return [...same].sort((a, b) => difference(a, visio!, index) - difference(b, visio!, index))[0];
	});
	// A see-through picture has its opacity apart in a PDF.
	expect(wrong(best, /glass/, 1.5)).toEqual([]);
	expect(errors).toEqual([]);
});

test('File > Export > SVG waits for the pictures of a drawing that was just opened', async ({
	page,
}) => {
	await openDemo(page);
	const viewer = await openDrawing(page, 'filters.vsdx', fixture('vsdx'));
	const command = await exportSvgCommand(viewer);
	const downloading = page.waitForEvent('download');
	await command.click();
	const chunks: Buffer[] = [];
	for await (const chunk of (await (await downloading).createReadStream())!)
		chunks.push(Buffer.from(chunk));
	const svg = Buffer.concat(chunks).toString('utf8');
	expect(svg).toContain('<image');
	expect(svg).not.toContain('data-picture-filter');
	expect(svg).not.toContain(NOTICE);
});

test('a filtered picture follows edits, undo and pages without being worked out again', async ({
	page,
}) => {
	const workers: string[] = [];
	page.on('worker', (worker) => {
		if (/picture-filter-worker/.test(worker.url())) workers.push(worker.url());
	});
	await openDemo(page);
	const viewer = await openDrawing(page, 'filters.vsdx', fixture('vsdx'));
	/** Which picture the drawing stores, what shows of it and how far that is from it. */
	const picture = () =>
		viewer.evaluate(async (node) => {
			const { controller, shadowRoot } = node as VisioViewerElement;
			const page = controller.state.document!.pages[0]!;
			const { id, image } = page.shapes.find((shape) => shape.name === 'blur 1')!;
			const url = URL.createObjectURL(new Blob([Uint8Array.from(image!.bytes)]));
			const shown = shadowRoot!.querySelector(`svg.paper [data-shape-id="${id}"] image`)!;
			const [a, b] = await Promise.all(
				[url, shown.getAttribute('href')!].map(async (source) => {
					const image = new Image();
					image.src = source;
					await image.decode();
					const canvas = document.createElement('canvas');
					canvas.width = image.naturalWidth;
					canvas.height = image.naturalHeight;
					const context = canvas.getContext('2d')!;
					context.drawImage(image, 0, 0);
					return context.getImageData(0, 0, canvas.width, canvas.height).data;
				}),
			);
			URL.revokeObjectURL(url);
			return {
				pageId: page.id,
				shapeId: id,
				size: image!.bytes.length,
				width: image!.pixelWidth,
				blur: image!.blur,
				off: a!.reduce((sum, value, i) => sum + Math.abs(value - b![i]!), 0) / a!.length,
			};
		});
	const off = async () => (await picture()).off;
	await expect.poll(off).toBeGreaterThan(20);
	const { pageId, shapeId, size, width } = await picture();
	const edits = (edit: { type: 'set-sheet-cell'; cell: string; formula: string }) =>
		viewer.evaluate((node, edit) => (node as VisioViewerElement).controller.applyEdits([edit]), {
			...edit,
			pageId,
			shapeId,
		});
	const cell = (name: string, formula: string) =>
		edits({ type: 'set-sheet-cell', cell: name, formula });
	await expect.poll(() => workers.length).toBe(1);

	// Zooming and other edits draw the page again or not; the picture is the same at once.
	await viewer.evaluate((node) => (node as VisioViewerElement).controller.setZoom(0.5));
	await cell('PinX', '4 in');
	expect(await off()).toBeGreaterThan(20);
	await cell('Height', '2 in');
	expect(await off()).toBeGreaterThan(20);
	await page.waitForTimeout(300);
	expect(workers).toHaveLength(1);

	// Another setting is other work, and undo needs the last one again.
	const blurred = await off();
	await cell('Blur', '0.3');
	await expect.poll(() => workers.length).toBe(2);
	await expect.poll(off).toBeGreaterThan(5);
	expect(await off()).not.toBeCloseTo(blurred, 2);
	await viewer.evaluate((node) => (node as VisioViewerElement).controller.undo());
	await expect.poll(async () => Math.abs((await off()) - blurred)).toBeLessThan(0.01);
	expect(workers).toHaveLength(3);

	// The drawing keeps the stored picture and the cell, before and after Compress Picture.
	expect(await picture()).toMatchObject({ size, blur: 1 });
	await viewer.evaluate(
		(node, target) =>
			(node as VisioViewerElement).controller.applyEdits([
				{ type: 'compress-picture', ...target, targetPpi: 5 },
			]),
		{ pageId, shapeId },
	);
	await expect.poll(async () => (await picture()).width).toBeLessThan(width);
	await expect.poll(off).toBeGreaterThan(10);
	expect((await picture()).blur).toBe(1);

	await cell('Blur', '0');
	await expect.poll(off).toBe(0);
	await expect(viewer.getByText(NOTICE)).toHaveCount(0);
});

test('a drawing without these cells loads nothing for them, and leaving a page frees its pictures', async ({
	page,
}) => {
	const loaded: string[] = [];
	page.on('request', (request) => {
		if (/picture-(filter|painter)/.test(request.url())) loaded.push(request.url());
	});
	await page.addInitScript(() => {
		const live = new Set<string>();
		Object.assign(window, { liveUrls: live });
		const { createObjectURL, revokeObjectURL } = URL;
		URL.createObjectURL = (blob: Blob) => {
			const url = createObjectURL.call(URL, blob);
			if (blob.type.startsWith('image/')) live.add(url);
			return url;
		};
		URL.revokeObjectURL = (url: string) => {
			live.delete(url);
			revokeObjectURL.call(URL, url);
		};
	});
	await openDemo(page);
	const liveUrls = () =>
		page.evaluate(() => (window as never as { liveUrls: Set<string> }).liveUrls.size);
	const before = await liveUrls();
	expect(loaded).toEqual([]);
	const viewer = await openDrawing(page, 'filters.vsdx', fixture('vsdx'));
	await expect.poll(liveUrls).toBeGreaterThan(before + 20);
	expect(loaded.length).toBeGreaterThan(0);
	// Those of the page: an icon of the document stencil keeps the plain picture.
	const shown = await viewer
		.locator('svg.paper image')
		.evaluateAll((all) => all.map((one) => one.getAttribute('href')!));
	const stillLive = () =>
		page.evaluate((urls) => {
			const { liveUrls } = window as never as { liveUrls: Set<string> };
			return urls.filter((url) => liveUrls.has(url)).length;
		}, shown);
	expect(await stillLive()).toBe(shown.length);
	await viewer.evaluate((node) => (node as VisioViewerElement).controller.setDocument(null));
	await expect.poll(stillLive).toBe(0);
});
