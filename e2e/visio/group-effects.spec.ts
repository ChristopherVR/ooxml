import { test, expect, webkit, type Page } from '@playwright/test';
import { existsSync } from 'node:fs';
import { readFile } from 'node:fs/promises';
import { openPdf } from 'ooxml-core/pdf';
import { openDemo } from './demo-page';
import { fileBackstage } from './ribbon';

const fixtures = new URL('../../src/core/visio/__fixtures__/', import.meta.url);
const read = (name: string) => readFile(new URL(name, fixtures));

/**
 * How far the colours of a case may lie from Visio's on average, of 255: about twice as far as they do
 * in Chromium, but no more than half way to where they are without the glow of a group and without
 * reflections, and for bevels with a black reflection. `text box, reflection` is too faint for that,
 * and pages of soft edges, single shapes and groups without an effect only hold what they were. Text
 * has some room, since fonts differ between machines. The `edges` page has a limit half way to where
 * its cases were before they were fixed. A case with `null` is painted differently in
 * Visio, which `group-effects-native.md` says.
 */
const limits = JSON.parse(
	await readFile(new URL('./group-effects-limits.json', import.meta.url), 'utf8'),
) as Record<string, Record<string, number | null>>;

for (const name of ['glow', 'reflection', 'soft', 'mixed', 'more', 'theme', 'edges']) {
	test(`paints the ${name} page of the group effects as Visio 16 does`, async ({ page }) => {
		const kind = name === 'edges' ? 'group-effects-edges-native' : 'group-effects-native';
		const recorded = JSON.parse(await read(`${kind}.json`).then(String)) as {
			cases: { page: string; name: string; left: number; bottom: number }[];
		};
		const cases = recorded.cases.filter((entry) => entry.page === name);
		expect(Object.keys(limits[name]!).sort()).toEqual(cases.map((entry) => entry.name).sort());
		await openDemo(page);
		const file = name === 'theme' ? 'group-effects-theme-native.vsdx' : `${kind}.vsdx`;
		await page.locator('#file').setInputFiles({
			name: file,
			mimeType: 'application/vnd.ms-visio.drawing',
			buffer: await read(file),
		});
		await expect(page.locator('#file-name')).toHaveText(file);
		const results = await page.evaluate(
			async ({ name, cases, png }) => {
				const load = (path: string) => import(/* @vite-ignore */ path);
				const { renderPage, exportPageSvg } = await load('/test-api.js');
				const { document: model } = document.querySelector('visio-viewer') as unknown as {
					document: { pages: { name: string; width: number; height: number }[] };
				};
				const index = model.pages.findIndex((candidate) => candidate.name === name);
				const { width, height } = model.pages[index]!;
				// Coarse on purpose: a line that lies half a pixel elsewhere is not a difference.
				const scale = 16;
				const raster = async (url: string, native = false) => {
					const image = new Image();
					image.src = url;
					await image.decode();
					const fine = document.createElement('canvas');
					[fine.width, fine.height] = [Math.ceil(width * 96), Math.ceil(height * 96)];
					const context = fine.getContext('2d')!;
					context.fillStyle = 'white';
					context.fillRect(0, 0, fine.width, fine.height);
					if (native) {
						// Visio cuts the picture near the frame, 0.05 inches inside the page, and not always
						// as near or at quite the same scale: the frame says where the page is.
						const probe = document.createElement('canvas');
						[probe.width, probe.height] = [image.width, image.height];
						const pixels = probe.getContext('2d')!;
						pixels.drawImage(image, 0, 0);
						const blue = (x: number, y: number) => {
							const [r, g, b] = pixels.getImageData(x, y, 1, 1).data;
							return r! < 110 && g! < 110 && b! > 150;
						};
						const across = [...Array(image.width).keys()].filter((x) =>
							blue(x, (image.height >> 1) + 7),
						);
						const down = [...Array(image.height).keys()].filter((y) =>
							blue((image.width >> 1) + 7, y),
						);
						const [x, y] = [across[0]!, down[0]!];
						context.drawImage(
							image,
							// From the middle of its line to the middle of its line.
							...([x + 0.5, y + 0.5, across.at(-1)! - x, down.at(-1)! - y] as const),
							...([0.05 * 96, fine.height - (height - 0.05) * 96] as const),
							...([(width - 0.1) * 96, (height - 0.1) * 96] as const),
						);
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
				const reference = await raster(`data:image/png;base64,${png}`, true);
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
				png: (await read(name === 'edges' ? `${kind}.png` : `${kind}-${name}.png`)).toString(
					'base64',
				),
			},
		);
		expect(new Set(results.map((result) => result.name)).size).toBe(cases.length);
		await test.info().attach('differences', {
			body: JSON.stringify(results, null, '\t'),
			contentType: 'application/json',
		});
		for (const { view, name: entry, difference } of results)
			expect.soft(difference, `${entry} (${view})`).toBeLessThan(limits[name]![entry] ?? Infinity);
	});
}

interface Case {
	page: string;
	name: string;
	left: number;
	bottom: number;
}
/** A picture on a page, in inches from its top left corner. */
interface Layer {
	url: string;
	x: number;
	y: number;
	width: number;
	height: number;
	/** Its rows run from the bottom up. */
	flipped?: boolean;
}
const casesOf = async (kind: string, page: string) =>
	(JSON.parse(await read(`${kind}.json`).then(String)) as { cases: Case[] }).cases.filter(
		(entry) => entry.page === page,
	);
async function show(page: Page, name: string): Promise<void> {
	await openDemo(page);
	await page.locator('#file').setInputFiles({
		name,
		mimeType: 'application/vnd.ms-visio.drawing',
		buffer: await read(name),
	});
	await expect(page.locator('#file-name')).toHaveText(name);
}
/** The exported page `name` as one picture. */
const exported = (page: Page, name: string): Promise<Layer> =>
	page.evaluate(async (name) => {
		const { exportPageSvg } = await import(/* @vite-ignore */ '/test-api.js' as string);
		const { document: model } = document.querySelector('visio-viewer') as unknown as {
			document: { pages: { name: string; width: number; height: number }[] };
		};
		const index = model.pages.findIndex((candidate) => candidate.name === name);
		const { width, height } = model.pages[index]!;
		const svg = encodeURIComponent(exportPageSvg(model, index).svg);
		return { url: `data:image/svg+xml;charset=utf-8,${svg}`, x: 0, y: 0, width, height };
	}, name);
/** The colours of part of a page, `[left, top, width, height]` in inches, at `dpi` pixels per inch. */
const pixels = (page: Page, layers: Layer[], part: number[], dpi = 96): Promise<number[]> =>
	page.evaluate(
		async ({ layers, part, dpi }) => {
			const [left, top, width, height] = part as [number, number, number, number];
			const canvas = document.createElement('canvas');
			[canvas.width, canvas.height] = [Math.round(width * dpi), Math.round(height * dpi)];
			const context = canvas.getContext('2d')!;
			context.fillStyle = 'white';
			context.fillRect(0, 0, canvas.width, canvas.height);
			for (const { url, x, y, width, height, flipped } of layers) {
				const image = new Image();
				image.src = url;
				await image.decode();
				context.setTransform(
					1,
					0,
					0,
					flipped ? -1 : 1,
					0,
					(y - top + (flipped ? height : 0)) * dpi,
				);
				context.drawImage(image, (x - left) * dpi, 0, width * dpi, height * dpi);
			}
			return [...context.getImageData(0, 0, canvas.width, canvas.height).data];
		},
		{ layers, part, dpi },
	);
/** How far two pictures lie apart on average, of 255. */
function apart(one: readonly number[], other: readonly number[]): number {
	expect(one).toHaveLength(other.length);
	let sum = 0;
	for (let at = 0; at < one.length; at += 4)
		sum += Math.max(
			...[0, 1, 2].map((channel) => Math.abs(one[at + channel]! - other[at + channel]!)),
		);
	return sum / (one.length / 4);
}
/** The square of a case. */
const square = ({ left, bottom }: Case, height: number) => [left, height - bottom - 3, 3, 3];

test('three glows around each other are as wide as in a finer picture from Visio 16', async ({
	page,
}) => {
	// At 96 pixels per inch Visio rounds each glow to whole pixels, which hides how wide it is.
	await show(page, 'group-effects-edges-native.vsdx');
	const recorded = await read('group-effects-three-glows-native.png');
	const native = {
		url: `data:image/png;base64,${recorded.toString('base64')}`,
		...{ x: 0, y: 0, width: 3, height: 2 },
	};
	const drawn = await exported(page, 'edges');
	// Three inches right of 9.05 and two up from 22.05.
	const part = [9.05, drawn.height - 24.05, 3, 2];
	const difference = apart(
		await pixels(page, [drawn], part, 192),
		await pixels(page, [native], [0, 0, 3, 2], 192),
	);
	// 5.4, and 10.4 with glows that start where the one inside is half as strong.
	expect(difference).toBeLessThan(7.5);
});

test('a small group has its effects in WebKit too', async ({ page, baseURL }) => {
	test.skip(!existsSync(webkit.executablePath()), 'WebKit is not installed');
	const browser = await webkit.launch();
	try {
		const other = await browser.newPage({ baseURL: baseURL! });
		for (const [name, group, ...names] of [
			[
				'group-effects-edges-native',
				'edges',
				'soft edges 5 pt, shadow',
				'soft edges, soft shadow',
				'soft edges, turned, shadow',
				'group shadow, soft member',
			],
			['group-effects-native', 'glow', 'member effect only'],
			['group-effects-native', 'mixed', 'blurred reflection'],
		] as const) {
			await Promise.all([show(page, `${name}.vsdx`), show(other, `${name}.vsdx`)]);
			const cases = await casesOf(name, group);
			for (const entry of names) {
				const drawn = await Promise.all(
					[page, other].map(async (each) => {
						const layer = await exported(each, group);
						const part = square(
							cases.find((one) => one.name === entry)!,
							layer.height,
						);
						return pixels(each, [layer], part, 48);
					}),
				);
				// At most 1.9, and 3 to 15 while WebKit left out what is smaller than an inch.
				expect.soft(apart(drawn[0]!, drawn[1]!), entry).toBeLessThan(2.5);
			}
		}
	} finally {
		await browser.close();
	}
});

test('a pdf blurs the effects around text and pictures too', async ({ page }) => {
	await page.setViewportSize({ width: 1600, height: 1000 });
	await show(page, 'group-effects-native.vsdx');
	const viewer = page.locator('visio-viewer');
	await fileBackstage(viewer, 'export');
	const downloading = page.waitForEvent('download');
	await viewer.locator('[data-backstage-action="export-pdf"]').first().click();
	const file = await (await downloading).path();
	const report = viewer.locator('[data-pdf-report]');
	await expect(report).toContainText('PDF created: 5 page(s)');
	await expect(report).not.toContainText(/simplified|not applied/);

	// These cases are nothing but pictures, so what the reader finds of them is all there is.
	const pdf = await openPdf(new Uint8Array(await readFile(file)));
	const pages = ['glow', 'reflection', 'soft', 'mixed', 'more'];
	for (const [name, entry] of [
		['mixed', 'picture glow'],
		['more', 'picture, large glow'],
	] as const) {
		const { images } = await pdf.page(pages.indexOf(name));
		// The reader gives the rows of a picture as they are stored, which for an effect is upwards.
		const layers = images.map(({ data, format, pixelWidth, x, y, width, height }) => ({
			flipped: pixelWidth !== 40,
			url: `data:image/${format};base64,${Buffer.from(data!).toString('base64')}`,
			...{ x: x / 72, y: y / 72, width: width / 72, height: height / 72 },
		}));
		const drawn = await exported(page, name);
		const cases = await casesOf('group-effects-native', name);
		const part = square(
			cases.find((one) => one.name === entry)!,
			drawn.height,
		);
		const difference = apart(await pixels(page, layers, part), await pixels(page, [drawn], part));
		// A glow around the box of the picture is off by 16 and more.
		expect.soft(difference, entry).toBeLessThan(2.5);
	}
});

test('a reflection takes no clicks, and a shape that has one still shows its state', async ({
	page,
}) => {
	await openDemo(page);
	await page.locator('#file').setInputFiles({
		name: 'group-effects-native.vsdx',
		mimeType: 'application/vnd.ms-visio.drawing',
		buffer: await read('group-effects-native.vsdx'),
	});
	await expect(page.locator('#file-name')).toHaveText('group-effects-native.vsdx');
	const { cases } = JSON.parse(await read('group-effects-native.json').then(String)) as {
		cases: { page: string; name: string }[];
	};
	const index = cases
		.filter((entry) => entry.page === 'more')
		.findIndex((entry) => entry.name === 'text box, reflection');
	const found = await page.locator('visio-viewer').evaluate(async (element, index) => {
		const viewer = element as HTMLElement & {
			document: {
				pages: { name: string; shapes: { id: string }[] }[];
			};
			pageIndex: number;
		};
		const root = viewer.shadowRoot!;
		const frame = () => new Promise((done) => requestAnimationFrame(done));
		const show = async (name: string) => {
			viewer.pageIndex = viewer.document.pages.findIndex((candidate) => candidate.name === name);
			await frame();
			return viewer.document.pages[viewer.pageIndex]!.shapes;
		};
		const shapes = await show('more');
		// The frame is the first shape of a page.
		const box = shapes[1 + index]!;
		const group = root.querySelector<SVGGElement>(`[data-shape-id="${box.id}"]`)!;
		const hit = group.querySelector('[data-text-hit]')!;
		hit.scrollIntoView({ block: 'center' });
		await frame();
		const { left, right, top, bottom } = hit.getBoundingClientRect();
		const at = (y: number) =>
			root.elementFromPoint((left + right) / 2, y)?.closest('[data-shape-id]') === group;
		const taken = { box: at((top + bottom) / 2), reflection: at(bottom + (bottom - top) / 2) };
		const [, single] = await show('reflection');
		const shape = root.querySelector<SVGGElement>(`[data-shape-id="${single!.id}"]`)!;
		const stroke = () => getComputedStyle(shape.querySelector('[data-geometry]')!).stroke;
		const plain = stroke();
		shape.dataset.connectTarget = 'true';
		const highlighted = stroke() !== plain;
		// The copy of a text that is edited in place would keep the old one.
		shape.dataset.editingText = '';
		const { visibility } = getComputedStyle(shape.querySelector('[data-reflection]')!);
		return { taken, highlighted, visibility };
	}, index);
	expect(found).toEqual({
		taken: { box: true, reflection: false },
		highlighted: true,
		visibility: 'hidden',
	});
});
