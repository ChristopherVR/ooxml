import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { inflateSync } from 'node:zlib';
import { expect, it } from 'vitest';
import { parseVsdx } from 'ooxml-core/visio';
import { collectSvgImages, convertSvgPage, pdfPictureResource } from 'ooxml-core/pdf/write';
import { exportPageSvg } from './export-svg';
import { renderPage } from './render-svg';

/** Strength of a shadow path's fill or line at `x` inches from the left of the shape. */
function strength(svg: SVGElement, path: Element, paint: 'fill' | 'stroke', x: number): number {
	const value = path.getAttribute(paint) ?? 'none';
	if (value === 'none') return 0;
	const own = Number(path.getAttribute('opacity') ?? 1);
	const id = /^url\(#(.+)\)$/.exec(value)?.[1];
	if (!id) {
		expect(value).toBe('#c00000');
		return own;
	}
	const gradient = svg.querySelector(`[id="${id}"]`)!;
	const stops = [...gradient.querySelectorAll('stop')];
	expect(stops.map((stop) => stop.getAttribute('stop-color'))).toEqual(['#c00000', '#c00000']);
	const [from, to] = ['x1', 'x2'].map((name) => Number(gradient.getAttribute(name)));
	const [start, end] = stops.map((stop) => Number(stop.getAttribute('stop-opacity')));
	return own * (start! + ((end! - start!) * (x - from!)) / (to! - from!));
}

it('lets only the lines of a hatch cast a shadow, as Visio does', async () => {
	// The UI suite runs from src/ui.
	const fixture = resolve(process.cwd(), '../core/visio/__fixtures__/shadow-hatch-native');
	const native = JSON.parse(await readFile(`${fixture}.json`, 'utf8')) as Record<
		string,
		{ fill: number[]; line: number[] }
	>;
	const model = await parseVsdx(new Uint8Array(await readFile(`${fixture}.vsdx`)));
	const { svg, dispose } = renderPage(model, model.pages[0]!);
	const shadow = (name: string) => {
		const { id } = model.pages[0]!.shapes.find((shape) => shape.nameU === name)!;
		return svg.querySelector(`[data-shape-id="${id}"] [data-shadow]`)!;
	};
	for (const [name, { fill, line }] of Object.entries(native)) {
		const paths = [...shadow(name).querySelectorAll('path')];
		const at = (paint: 'fill' | 'stroke', x: number) =>
			Math.max(...paths.map((path) => strength(svg, path, paint, x)));
		[0.1, 0.8].forEach((x, index) => {
			expect(at('fill', x), `${name}, fill`).toBeCloseTo(fill[index]!, 1);
			expect(at('stroke', x), `${name}, line`).toBeCloseTo(line[index]!, 1);
		});
	}
	// The shadow has a tile of its own: no filter, which a PDF would leave out.
	const hatch = shadow('hatch').querySelector('path')!;
	expect(hatch.hasAttribute('filter')).toBe(false);
	expect(hatch.getAttribute('opacity')).toBeNull();
	const tile = (path: Element) =>
		svg.querySelector(`[id="${path.getAttribute('fill')!.slice(5, -1)}"]`)!;
	expect(tile(hatch).localName).toBe('pattern');
	const own = [...shadow('hatch').parentElement!.querySelectorAll('path')].find(
		(path) => !path.closest('[data-shadow]') && path.getAttribute('fill')!.startsWith('url('),
	)!;
	expect(tile(hatch).querySelector('image')!.getAttribute('href')).not.toBe(
		tile(own).querySelector('image')!.getAttribute('href'),
	);
	dispose();
});

it('gives the hatch of a shadow its colour in a PDF too, and leaves a hole open', async () => {
	const fixture = resolve(process.cwd(), '../core/visio/__fixtures__/shadow-hatch-native.vsdx');
	const model = await parseVsdx(new Uint8Array(await readFile(fixture)));
	const page = model.pages[0]!;
	page.shapes = page.shapes.filter((shape) => shape.nameU === 'hatch');
	page.shapes[0]!.geometry.push({
		path: 'M .3 .2 L .6 .2 L .6 .4 L .3 .4 Z',
		fill: true,
		stroke: false,
	});
	const { svg, width, height } = exportPageSvg(model);
	const root = new DOMParser().parseFromString(svg, 'image/svg+xml').documentElement;
	const images = new Map(
		collectSvgImages(root).map((href) => {
			const bytes = Uint8Array.from(atob(href.split(',')[1]!), (char) => char.charCodeAt(0));
			return [href, pdfPictureResource(bytes)!] as const;
		}),
	);
	const result = convertSvgPage(root, width, height, images);
	expect([result.fallback, result.degraded]).toEqual([[], []]);
	const [shadow, own] = [...result.page!.patterns.values()].map((pattern) => {
		const [image] = 'tile' in pattern ? pattern.tile!.images.values() : [];
		const { data } = image!;
		const pixels = image!.filter ? inflateSync(data) : data;
		const colors = new Set<string>();
		for (let at = 0; at < 64; at++)
			if (image!.alpha!.data[at]) colors.add([...pixels.subarray(at * 3, at * 3 + 3)].join());
		return [...colors];
	});
	expect(shadow).toEqual(['192,0,0']);
	expect(own).not.toEqual(shadow);
	expect(root.querySelector('[data-shadow] path')!.getAttribute('data-even-fill')).toMatch(
		/^#c00000[0-9a-f]{2}$/,
	);
	// Both fills are even-odd: the second section is a hole.
	expect(result.page!.content.match(/^f\*$/gm)).toHaveLength(2);
});

it('makes one tile for all shadows with the same hatch', async () => {
	const fixture = resolve(process.cwd(), '../core/visio/__fixtures__/shadow-hatch-native.vsdx');
	const model = await parseVsdx(new Uint8Array(await readFile(fixture)));
	const page = model.pages[0]!;
	const hatch = page.shapes.find((shape) => shape.nameU === 'hatch')!;
	const copy = (id: string, color: string) => {
		const shape = structuredClone(hatch);
		// The shapes share their own tile, so the others are those of shadows.
		shape.style.fillPattern = hatch.style.fillPattern!;
		shape.style.shadow!.color = color;
		return { ...shape, id };
	};
	page.shapes = [copy('1', '#c00000'), copy('2', '#c00000'), copy('3', '#00c000')];
	const { svg } = exportPageSvg(model);
	expect(svg.match(/<symbol /g)).toHaveLength(3);
	expect(svg.match(/data-even-fill=/g)).toHaveLength(3);
});
