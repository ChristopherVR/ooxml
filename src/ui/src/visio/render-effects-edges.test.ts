import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { describe, expect, it } from 'vitest';
import { parseVsdx, type VisioDocument, type VisioShape } from 'ooxml-core/visio';
import { renderPage } from './render-svg';
import recorded from '../../../core/visio/__fixtures__/group-effects-edges-native.json';

const file = resolve(process.cwd(), '../core/visio/__fixtures__/group-effects-edges-native.vsdx');
const source = await parseVsdx(new Uint8Array(readFileSync(file)));

/** The fixture with one recorded case only, and its shape. */
function only(name: string): { model: VisioDocument; shape: VisioShape } {
	const model = structuredClone(source);
	// The frame is the first shape of the page.
	const index = 1 + recorded.cases.findIndex((entry) => entry.name === name);
	expect(index).toBeGreaterThan(0);
	const shape = model.pages[0]!.shapes[index]!;
	model.pages[0]!.shapes = [shape];
	return { model, shape };
}
function draw({ model }: { model: VisioDocument }) {
	const { svg, warnings } = renderPage(model, model.pages[0]!);
	const all = (selector: string) => [...svg.querySelectorAll<SVGElement>(selector)];
	const find = (value: string | null) => svg.querySelector(value!.slice(4, -1))!;
	const target = (use: Element) => svg.querySelector(use.getAttribute('href')!)!;
	return { svg, warnings, all, find, target };
}

describe('the shadow of a shape with soft edges', () => {
	const softened = '[data-shadow] g[filter^="url(#visio-soft-edges-"]';
	it.each([
		'soft edges 5 pt, shadow',
		'soft edges, soft shadow',
		'soft edges, turned, shadow',
		'soft line, shadow',
		'group shadow, soft member',
	])('is as soft as the shape: %s', (name) => {
		const { all, find } = draw(only(name));
		const [shadow, extra] = all(softened);
		expect(extra).toBeUndefined();
		const shape = all('[data-geometry][filter]')[0]!;
		expect(shadow!.getAttribute('filter')).toBe(shape.getAttribute('filter'));
		expect(find(shadow!.getAttribute('filter')).querySelector('feMorphology')).not.toBeNull();
		expect(shadow!.querySelector('path')!.getAttribute('d')).toBe(shape.getAttribute('d'));
	});
	it('leaves the shadow of its glow as it is', () => {
		const { all } = draw(only('soft edges, glow, shadow'));
		expect(all(softened)).toHaveLength(1);
		expect(all('[data-shadow] [data-glow]')).toHaveLength(1);
		expect(all(`${softened} [data-glow]`)).toEqual([]);
	});
	it('turns sharp in the shadow of a group once a page has too many of them', () => {
		const { model, shape } = only('group shadow, soft member');
		const page = model.pages[0]!;
		const [soft] = shape.children;
		const wide = {
			...soft!,
			width: 11,
			height: 11,
			transform: [1, 0, 0, 1, 0, 0] as const,
			geometry: [{ ...soft!.geometry[0]!, path: 'M 0 0 L 11 0 L 11 11 L 0 11 L 0 0 Z' }],
		};
		shape.children = Array.from({ length: 400 }, (_, index) => ({ ...wide, id: `s${index}` }));
		page.shapes = [shape];
		const { all, warnings } = draw({ model });
		expect(all(softened).length).toBeGreaterThan(20);
		expect(all(softened).length).toBeLessThan(200);
		expect(all('[data-shadow] path')).toHaveLength(400);
		expect(warnings.join()).toMatch(/shadows were omitted/);
	});
});

describe('the paint budget of a page', () => {
	it('keeps room for a glow after any number of soft shadows', () => {
		const { model, shape } = only('soft edges, soft shadow');
		const { shape: glowing } = only('two glows');
		const { softEdges: _, ...style } = shape.style;
		const shadows = (count: number) =>
			Array.from({ length: count }, (_entry, index) => ({ ...shape, id: `s${index}`, style }));
		model.pages[0]!.shapes = [...shadows(6000), glowing];
		const { all, warnings } = draw({ model });
		expect(all('[data-shadow]')).toHaveLength(6000);
		expect(all('[data-glow]')).toHaveLength(2);
		expect(warnings.join()).not.toMatch(/omitted/);
	});
});
