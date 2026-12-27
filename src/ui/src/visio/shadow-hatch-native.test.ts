import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { expect, it } from 'vitest';
import { parseVsdx } from 'ooxml-core/visio';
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
	// The tile of the hatch is only given the colour.
	const hatch = shadow('hatch').querySelector('path')!;
	const filter = /^url\(#(.+)\)$/.exec(hatch.getAttribute('filter')!)![1];
	expect(svg.querySelector(`[id="${filter}"] feFlood`)!.getAttribute('flood-color')).toBe(
		'#c00000',
	);
	expect(svg.querySelector(`pattern[id="${hatch.getAttribute('fill')!.slice(5, -1)}"]`)).not.toBe(
		null,
	);
	dispose();
});
