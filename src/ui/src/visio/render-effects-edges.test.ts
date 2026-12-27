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
		const steps = (node: Element) =>
			[...find(node.getAttribute('filter')).children].map((step) => step.localName);
		expect(steps(shadow!)).toEqual(steps(shape));
		expect(steps(shadow!)).toContain('feMorphology');
		expect(shadow!.querySelector('path')!.getAttribute('d')).toBe(shape.getAttribute('d'));
	});
	it('leaves the shadow of its glow as it is', () => {
		const { all } = draw(only('soft edges, glow, shadow'));
		expect(all(softened)).toHaveLength(1);
		expect(all('[data-shadow] [data-glow]')).toHaveLength(1);
		expect(all(`${softened} [data-glow]`)).toEqual([]);
	});
	it('turns sharp once a page has too many of them', () => {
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
		expect(all(softened).length).toBeGreaterThan(2);
		// Each takes some 150 ms.
		expect(all(softened).length).toBeLessThan(20);
		expect(all('[data-shadow] path')).toHaveLength(400);
		expect(warnings).toEqual([expect.stringMatching(/drawn sharp/)]);
	});
});

describe('the filter of a group', () => {
	it.each([
		'group glow, blurred reflection',
		'soft edges, glow, shadow',
		'soft edges, soft shadow',
		'three glows',
	])('counts in small parts of an inch, or WebKit leaves members out: %s', (name) => {
		const { all, find } = draw(only(name));
		const groups = all('g[filter]');
		expect(groups.length).toBeGreaterThan(0);
		for (const group of groups) {
			// The same size again inside, so that nothing moves.
			expect(group.getAttribute('transform')).toMatch(/(^| )scale\(0\.0078125 0\.0078125\)$/);
			expect([...group.children].map((node) => node.getAttribute('transform'))).toEqual([
				'scale(128 128)',
			]);
			const filter = find(group.getAttribute('filter'));
			const [width, height] = ['width', 'height'].map((side) => Number(filter.getAttribute(side)));
			// No case is an inch wide or high, nor four.
			expect(Math.min(width!, height!)).toBeGreaterThan(20);
			expect(Math.max(width!, height!)).toBeLessThan(4 * 128);
		}
	});
	it('is another one than that of an outline alone', () => {
		const { all, find } = draw(only('soft edges 5 pt, shadow'));
		const radius = (node: Element) =>
			Number(
				find(node.getAttribute('filter')).querySelector('feMorphology')!.getAttribute('radius'),
			);
		expect(radius(all('g[filter]')[0]!) / radius(all('path[filter]')[0]!)).toBeCloseTo(128, 6);
	});
});

describe('the glow around a reflection', () => {
	const legs = 'M 0 0 L 0.2 0 L 0.2 0.8 L 0.5 0.8 L 0.5 0 L 0.7 0 L 0.7 1.2 L 0 1.2 Z';
	const reflected = (path: string) => {
		const found = only('group glow, half reflection');
		const member = found.shape.children[0]!;
		member.geometry = [{ ...member.geometry[0]!, path }];
		return { ...found, member };
	};
	it('leaves the gap between two legs open where it ends', () => {
		const { all } = draw(reflected(legs));
		const outlines = all('[data-glow] g:not([transform]) > path').map((path) =>
			path.getAttribute('d')!,
		);
		expect(outlines).toHaveLength(1);
		expect(outlines[0]!.match(/M/g)).toHaveLength(2);
	});
	it('follows no more curves than a page can take', () => {
		const { model, shape, member } = reflected(
			`M 0 0${' A 9 9 0 1 1 0 0.5 A 9 9 0 1 1 0.5 0'.repeat(550)} Z`,
		);
		shape.children = Array.from({ length: 100 }, (_, index) => ({ ...member, id: `m${index}` }));
		const { svg, all } = draw({ model });
		expect(all('[data-glow] g:not([transform]) > path').length).toBeGreaterThan(0);
		// The rest is clipped there.
		expect(all('[data-glow] [clip-path]').length).toBeGreaterThan(90);
		const own = shape.children.length * member.geometry[0]!.path.length;
		expect(svg.outerHTML.length).toBeLessThan(own * 3 + 4_000_000);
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

describe('the shadow of a group with a reflected member', () => {
	const mirrored = '[data-shadow] [data-reflection]';
	it.each([
		'group shadow, blurred reflection',
		'soft group shadow, reflected member',
		'group shadow, reflected group',
		'group shadow, reflected member with a shadow',
		'group shadow and reflection, reflected member',
	])('has the shadow of the reflection: %s', (name) => {
		const { all, target } = draw(only(name));
		const [cast, extra] = all(mirrored);
		expect(extra).toBeUndefined();
		const shown = target(cast!.querySelector('use')!);
		// All the member casts, in the colour of the shadow, faded as the reflection itself.
		expect(shown.closest('[data-shadow]')).toBe(cast!.closest('[data-shadow]'));
		expect([...shown.querySelectorAll('path')].map((path) => path.getAttribute('fill'))).toEqual(
			name.includes('group,') || name.endsWith('group')
				? ['#000000', '#000000']
				: name.endsWith('with a shadow')
					? ['#000000', '#000000']
					: ['#000000'],
		);
		const masks = all('[data-reflection]').map((node) => node.getAttribute('mask'));
		expect(masks.filter((mask) => mask === cast!.getAttribute('mask'))).toHaveLength(2);
		expect(cast!.getAttribute('style')).toMatch(/--visio-hit:\s*none/);
	});
	it('mirrors its own shadow and no reflection of that', () => {
		expect(draw(only('one shape, reflection and shadow')).all(mirrored)).toEqual([]);
	});
	it('stays within what a page may repeat', () => {
		const { model, shape } = only('group shadow and reflection, reflected member');
		let outer = shape;
		for (let level = 0; level < 40; level++)
			outer = {
				...structuredClone({ ...shape, children: [] }),
				id: `n${level}`,
				transform: [1, 0, 0, 1, 0, 0],
				children: [outer],
			};
		model.pages[0]!.shapes = [outer];
		const { all, warnings } = draw({ model });
		expect(all('*').length).toBeLessThan(60_000);
		expect(warnings.join()).toMatch(/omitted/);
	});
});

describe('glows around each other', () => {
	it('start where the last of the one inside is seen', () => {
		const { all, target } = draw(only('three glows'));
		const widest = all('[data-glow]').map((glow) => {
			const shown = glow.firstElementChild!.firstElementChild!;
			const outline = shown.localName === 'use' ? target(shown) : shown;
			return Math.max(
				...[...outline.querySelectorAll('path')].map((path) =>
					Number(path.getAttribute('stroke-width')),
				),
			);
		});
		expect(widest).toHaveLength(3);
		// Visio: 7.87 pt from one 9 pt glow to the next.
		for (const [index, wide] of widest.slice(1).entries())
			expect(((widest[index]! - wide) / 2) * 72).toBeCloseTo(7.87, 0);
		expect(((widest[0]! - widest[2]!) / 2) * 72).toBeGreaterThan(15.5);
	});
});

describe('the glow of a group turned in 3-D', () => {
	const values = (node: Element) =>
		/^matrix\(([^)]+)\)/.exec(node.getAttribute('transform')!)![1]!.split(' ').map(Number);
	it.each([
		['turned about x by 60, glow', [0.5, 0, 0, 1]],
		['turned about y by 60, glow', [1, 0, 0, 0.5]],
		['turned about z by 30, glow', [0.866, 0.5, 0.5, 0.866]],
	] as const)('is flattened with the group: %s', (name, plane) => {
		const [glow] = draw(only(name)).all('[data-glow]');
		values(glow!)
			.slice(0, 4)
			.forEach((value, index) => expect(Math.abs(value)).toBeCloseTo(plane[index]!, 3));
		// As wide on every side before that.
		for (const path of glow!.querySelectorAll('path')) {
			expect(Number(path.getAttribute('stroke-width'))).toBeGreaterThan((2 * 0.37 * 18) / 72);
			expect(Number(path.getAttribute('stroke-width'))).toBeLessThan((2 * 0.37 * 18 + 1.5) / 72);
		}
	});
	it('is painted on the page itself for a group seen nearly from its edge', () => {
		const { model, shape } = only('turned about both, glow');
		shape.style.rotation3d = { ...shape.style.rotation3d!, x: 1.569, y: 1 };
		const { all, svg, find } = draw({ model });
		const [glow] = all('[data-glow]');
		expect(glow!.getAttribute('transform')).toMatch(/^scale\(\S+ \S+\)$/);
		const filter = find(glow!.getAttribute('filter'));
		expect(Number(filter.getAttribute('width')) / 128).toBeLessThan(10);
		expect(svg.outerHTML).not.toMatch(/NaN|Infinity/);
	});
	it('lies the same way in the shadow of the group', () => {
		const { model, shape } = only('turned about x by 60, glow');
		const { shape: other } = only('group shadow, soft member');
		shape.style.shadow = other.style.shadow!;
		const { all } = draw({ model });
		const cast = all('[data-shadow] [data-glow]')[0];
		const glow = all('[data-shape-id] > [data-glow]')[0];
		expect(cast!.closest('[data-shadow]')).not.toBeNull();
		expect(cast!.getAttribute('transform')).toBe(glow!.getAttribute('transform'));
	});
});
