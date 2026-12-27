import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { afterEach, describe, expect, it } from 'vitest';
import { parseVsdx, type VisioDocument, type VisioShape } from 'ooxml-core/visio';
import { exportPageSvg } from './export-svg';
import { withCopies } from './pdf-copies';
import { renderPage } from './render-svg';
import recorded from '../../../core/visio/__fixtures__/group-effects-native.json';

const fixtures = resolve(process.cwd(), '../core/visio/__fixtures__');
const read = (name: string) => parseVsdx(new Uint8Array(readFileSync(resolve(fixtures, name))));
const source = await read('group-effects-native.vsdx');
const themed = await read('group-effects-theme-native.vsdx');
const OMITTED = /glows and reflections were omitted/;

afterEach(() => document.body.replaceChildren());

/** The fixture with one recorded case only, and its shape. */
function only(page: string, name: string): { model: VisioDocument; shape: VisioShape } {
	const cases = recorded.cases.filter((entry) => entry.page === page);
	const model = structuredClone(page === 'theme' ? themed : source);
	model.pages = model.pages.filter((candidate) => candidate.name === page);
	// The frame is the first shape of a page.
	const shape = model.pages[0]!.shapes[1 + cases.findIndex((entry) => entry.name === name)]!;
	model.pages[0]!.shapes = [shape];
	return { model, shape };
}
function draw({ model }: { model: VisioDocument }) {
	const { svg, warnings } = renderPage(model, model.pages[0]!);
	const all = (selector: string) => [...svg.querySelectorAll<SVGElement>(selector)];
	const target = (use: Element) => svg.querySelector(use.getAttribute('href')!)!;
	const find = (value: string | null) => svg.querySelector(value!.slice(4, -1))!;
	return { svg, warnings, all, target, find };
}
/** The line a reflection starts at and where it has faded out, in page inches. */
function fade({ all, find }: ReturnType<typeof draw>, index = 0): [number, number] {
	const mask = find(all('[data-reflection]')[index]!.getAttribute('mask'));
	const gradient = find(mask.querySelector('rect')!.getAttribute('fill'));
	return [Number(gradient.getAttribute('y1')), Number(gradient.getAttribute('y2'))];
}
const place = (page: string, name: string) =>
	recorded.cases.find((entry) => entry.page === page && entry.name === name)!;

describe('the glow of a group', () => {
	it.each(['apart', 'overlapping', 'turned', 'flipped down', 'from a master', 'from a style'])(
		'is painted once around its members: %s',
		(name) => {
			const drawn = draw(only('glow', name));
			const [glow, extra] = drawn.all('[data-glow]');
			expect(extra).toBeUndefined();
			expect(glow!.parentElement!.dataset.shapeId).toBeDefined();
			const members = drawn.target(glow!.querySelector('use')!);
			expect(members.querySelectorAll('[data-geometry]')).toHaveLength(2);
			// Beneath everything it goes around.
			expect(glow!.compareDocumentPosition(members)).toBe(Node.DOCUMENT_POSITION_FOLLOWING);
			const filter = drawn.find(glow!.getAttribute('filter'));
			expect(Number(filter.getAttribute('data-spread'))).toBeCloseTo((0.45 * 18) / 72, 6);
			expect(filter.querySelector('feFlood')!.getAttribute('flood-color')).toBe('#ff0000');
		},
	);
	it('goes around the glow of a member and of a group inside', () => {
		for (const name of ['member effect, group effect', 'nested, both']) {
			const drawn = draw(only('glow', name));
			const glows = drawn.all('[data-glow]');
			expect(glows).toHaveLength(2);
			const outer = glows.find((glow) => glow.querySelector('use') && !glow.closest('[id]'))!;
			expect(drawn.target(outer.querySelector('use')!).querySelector('[data-glow]')).not.toBeNull();
		}
	});
	it('takes in the text of members and not that of the group', () => {
		const member = draw(only('glow', 'filled member with text'));
		const [use] = member.all('[data-glow] use');
		expect(member.target(use!).textContent).toContain('Abcde');
		const own = draw(only('glow', 'group text'));
		for (const copy of own.all('[data-glow] use'))
			expect(own.target(copy).textContent).not.toContain('Abc');
		// Repeated by reference, so that reading, searching and copying meet each text once.
		expect(member.svg.querySelectorAll('text')).toHaveLength(1);
		expect(own.svg.querySelectorAll('text')).toHaveLength(1);
	});
	it('casts a shadow with the group', () => {
		const drawn = draw(only('glow', 'group shadow'));
		const [cast] = drawn.all('[data-shadow] [data-glow]');
		const filter = drawn.find(cast!.getAttribute('filter'));
		expect(filter.querySelector('feFlood')!.getAttribute('flood-color')).toBe('#000000');
	});
	it('follows the theme, and goes around a picture the same way', () => {
		expect(draw(only('theme', 'theme format 2')).all('[data-glow] use')).toHaveLength(1);
		expect(draw(only('theme', 'theme format 3')).all('[data-glow]')).toEqual([]);
		const picture = draw(only('mixed', 'picture glow'));
		expect(
			picture.target(picture.all('[data-glow] use')[0]!).querySelector('image'),
		).not.toBeNull();
	});
	it('is not drawn for a group that shows its members only', () => {
		const { all } = draw(only('mixed', 'group itself hidden, glow'));
		expect(all('[data-glow]')).toEqual([]);
		expect(all('[data-geometry]')).toHaveLength(2);
	});
	it('leaves soft edges to the geometry of the group', () => {
		const { all } = draw(only('soft', 'own geometry'));
		expect(all('[data-geometry]').map((path) => path.hasAttribute('filter'))).toEqual([
			true,
			false,
			false,
		]);
	});
});

describe('a reflection', () => {
	const size = 0.6,
		distance = 6 / 72,
		line = 1 / 72;
	/** Expected from the lowest and highest outline of a case, in inches from its corner. */
	const expected = (at: { bottom: number }, low: number, high: number, width = line) => {
		const start = at.bottom + low - width / 2 - distance / 2;
		return [start, start - (at.bottom + high + width / 2 - start) * size];
	};
	const near = (actual: number[], wanted: number[]) =>
		actual.forEach((value, index) => expect(value).toBeCloseTo(wanted[index]!, 3));

	it.each([
		['single', 1.4, 2.2],
		['apart', 1.2, 2.4],
		// A reflection falls towards the bottom of the page whichever way the group is turned.
		['flipped down', 1.2, 2.4],
		['own geometry', 1.1, 2.4],
		['member outside the box', 0.7, 2.4],
		['member shadow', 1.2, 2.4],
	])('starts half the distance below the outlines: %s', (name, low, high) => {
		near(fade(draw(only('reflection', name))), expected(place('reflection', name), low, high));
	});
	it('measures a turned shape on the page', () => {
		const half = (0.8 * Math.cos(Math.PI / 6) + 1.2 * Math.sin(Math.PI / 6)) / 2;
		near(
			fade(draw(only('reflection', 'single turned'))),
			expected(place('reflection', 'single turned'), 1.8 - half, 1.8 + half),
		);
		const oval = Math.hypot(
			0.7 * Math.sin((40 * Math.PI) / 180),
			0.4 * Math.cos((40 * Math.PI) / 180),
		);
		near(
			fade(draw(only('mixed', 'turned oval'))),
			expected(place('mixed', 'turned oval'), 1.8 - oval, 1.8 + oval),
		);
	});
	it('counts the width of a line', () => {
		near(
			fade(draw(only('mixed', 'thick line'))),
			expected(place('mixed', 'thick line'), 1.4, 2.2, 14 / 72),
		);
	});
	it('mirrors everything drawn, once in the document and out of reach of the pointer', () => {
		const drawn = draw(only('mixed', 'glow, reflection and shadow'));
		const [reflection] = drawn.all('[data-reflection]');
		const copied = drawn.target(reflection!.querySelector('use')!);
		for (const part of ['[data-shadow]', '[data-glow]', '[data-geometry]'])
			expect(copied.querySelector(part)).not.toBeNull();
		expect(reflection!.getAttribute('aria-hidden')).toBe('true');
		expect(reflection!.getAttribute('pointer-events')).toBe('none');
		const text = draw(only('mixed', 'text is reflected'));
		expect(text.target(text.all('[data-reflection] use')[0]!).textContent).toContain('Abc');
		expect(text.svg.querySelectorAll('text')).toHaveLength(1);
	});
	it('follows the theme for a group', () => {
		expect(draw(only('theme', 'theme format 4')).all('[data-reflection]')).toHaveLength(1);
	});
	it('needs an outline to be mirrored about', () => {
		const { model, shape } = only('reflection', 'apart');
		for (const child of shape.children) child.geometry = [];
		expect(draw({ model }).all('[data-reflection]')).toEqual([]);
	});
});

describe('the limits of repeated drawing', () => {
	it('nests four effects and draws the members of the rest without', () => {
		const { model, shape } = only('glow', 'apart');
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
		expect(all('[data-glow]')).toHaveLength(4);
		expect(all('[data-geometry]')).toHaveLength(2);
		expect(warnings.join()).toMatch(OMITTED);
	});
	it('repeats no more than 20,000 nodes on a page', () => {
		const { model, shape } = only('glow', 'apart');
		const [member] = shape.children;
		model.pages[0]!.shapes = [0, 1, 2, 3].map((group) => ({
			...shape,
			id: `g${group}`,
			children: Array.from({ length: 2_700 }, (_, index) => ({
				...member!,
				id: `m${group}-${index}`,
			})),
		}));
		const { all, warnings } = draw({ model });
		expect(all('[data-geometry]')).toHaveLength(10_800);
		expect(all('[data-glow]').length).toBeGreaterThan(0);
		expect(all('[data-glow]').length).toBeLessThan(4);
		expect(warnings.join()).toMatch(OMITTED);
	}, 60_000);
});

describe('the page for the PDF writer', () => {
	const page = (group: string, name: string) => {
		const { svg } = exportPageSvg(only(group, name).model, 0);
		return new DOMParser().parseFromString(svg, 'image/svg+xml').documentElement;
	};
	it('writes a glow out as wide outlines of its colour under a plain blur', () => {
		const before = page('glow', 'text, picture, arrow');
		const after = withCopies(before);
		const copies = (root: Element) =>
			[...root.querySelectorAll('use')].filter((use) =>
				use.getAttribute('xlink:href')!.startsWith('#visio-drawn-'),
			);
		expect(copies(before)).not.toEqual([]);
		expect(copies(after)).toEqual([]);
		const glow = after.querySelector('[data-glow]')!;
		const filter = after.querySelector(glow.getAttribute('filter')!.slice(4, -1))!;
		expect([...filter.children].map((node) => node.localName)).toEqual(['feGaussianBlur']);
		// The line, its arrowhead and the box of the picture.
		const outlines = [...glow.querySelectorAll('path, rect')];
		expect(outlines).toHaveLength(3);
		for (const outline of outlines) {
			expect(outline.getAttribute('stroke')).toBe('#ff0000');
			expect(Number(outline.getAttribute('stroke-width'))).toBeGreaterThanOrEqual(0.224);
		}
		expect(glow.querySelector('image')).toBeNull();
	});
	it('writes a reflection out as it is drawn', () => {
		const after = withCopies(page('reflection', 'apart'));
		const paints = [...after.querySelectorAll('[data-reflection] path')].map((path) =>
			path.getAttribute('fill'),
		);
		expect(paints).toEqual(['#ffc000', '#70ad47']);
	});
	it('leaves a page without either alone', () => {
		const plain = page('mixed', 'hidden member, no effect');
		expect(withCopies(plain)).toBe(plain);
	});
});
