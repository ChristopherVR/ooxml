import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { afterEach, describe, expect, it } from 'vitest';
import { parseVsdx, type VisioDocument, type VisioShape } from 'ooxml-core/visio';
import { loadVisioSolids } from 'ooxml-core/visio/ui';
import { exportPageSvg } from './export-svg';
import { glowCoverage } from './glow-coverage.fixtures';
import { withCopies } from './pdf-copies';
import { renderPage } from './render-svg';
import { exportDocumentPdfDetailed } from './viewer-pdf';
import recorded from '../../../core/visio/__fixtures__/group-effects-native.json';

const fixtures = resolve(process.cwd(), '../core/visio/__fixtures__');
const read = (name: string) => parseVsdx(new Uint8Array(readFileSync(resolve(fixtures, name))));
const source = await read('group-effects-native.vsdx');
const themed = await read('group-effects-theme-native.vsdx');
await loadVisioSolids();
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
	/** What a glow shows, which its shadow shows again. */
	const shown = (glow: Element) => {
		const outline = glow.firstElementChild!.firstElementChild!;
		return outline.localName === 'use' ? target(outline) : outline;
	};
	return { svg, warnings, all, target, find, shown };
}
const width = (outline: Element) => Number(outline.getAttribute('stroke-width'));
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
			const [first] = drawn.all('[data-geometry]');
			// Beneath everything it goes around.
			expect(glow!.compareDocumentPosition(first!)).toBe(Node.DOCUMENT_POSITION_FOLLOWING);
			const outlines = [...glow!.querySelectorAll('path')];
			expect(outlines).toHaveLength(2);
			for (const outline of outlines)
				expect(width(outline)).toBeCloseTo(1 / 72 + (2 * 0.45 * 18) / 72, 6);
			const filter = drawn.find(glow!.getAttribute('filter'));
			// Widening the picture of it in the filter takes a hundred times longer.
			expect([...filter.children].map((node) => node.localName)).toEqual([
				'feGaussianBlur',
				'feFlood',
				'feComposite',
			]);
			expect(filter.querySelector('feFlood')!.getAttribute('flood-color')).toBe('#ff0000');
		},
	);
	it('goes around the glow of a member and of a group inside', () => {
		for (const name of ['member effect, group effect', 'nested, both']) {
			const drawn = draw(only('glow', name));
			const [outer, inner, extra] = drawn.all('[data-glow]');
			expect(extra).toBeUndefined();
			const widest = (glow: Element) => Math.max(...[...glow.querySelectorAll('path')].map(width));
			// The glow inside, the reach of its blur, and the glow around both.
			expect(widest(drawn.shown(outer!))).toBeGreaterThan(widest(inner!) + 0.225);
		}
	});
	it('measures widths on the page for members that are turned in 3-D', () => {
		const [glow] = draw(only('more', 'turned member, glow')).all('[data-glow]');
		for (const outline of glow!.querySelectorAll('path')) {
			// The line is squeezed with the shape, and what the glow adds to it is not.
			expect(width(outline)).toBeGreaterThan(0.225 + 0.7 / 72);
			expect(width(outline)).toBeLessThanOrEqual(0.225 + 1 / 72);
			// So its path is on the page already, and only moved otherwise.
			expect(outline.closest('[transform]')!.getAttribute('transform')).toMatch(
				/^(matrix\(1 0 0 1 .*|scale\(128 128\))$/,
			);
		}
	});
	it('keeps the dashes of a line apart', () => {
		const [glow] = draw(only('more', 'dashed line, glow')).all('[data-glow]');
		expect(glow!.querySelectorAll('[stroke-dasharray]')).toHaveLength(1);
	});
	it('takes in the text of members and not that of the group', () => {
		const member = draw(only('glow', 'filled member with text'));
		const [use] = member.all('[data-glow] use');
		expect(member.target(use!).textContent).toContain('Abcde');
		const own = draw(only('glow', 'group text'));
		// Wherever a turn in 3-D has put it.
		const turned = draw(only('more', 'text of a turned group, glow'));
		for (const { all } of [own, turned]) {
			expect(all('[data-glow] path').length).toBeGreaterThan(1);
			expect(all('[data-glow] use')).toEqual([]);
		}
		// Repeated by reference, so that reading, searching and copying meet each text once.
		expect(member.svg.querySelectorAll('text')).toHaveLength(1);
		expect(own.svg.querySelectorAll('text')).toHaveLength(1);
	});
	it('takes in the line below raised letters of a member', () => {
		const lines = (underline: boolean) => {
			const { model, shape } = only('glow', 'filled member with text');
			const member = shape.children.find((child) => child.text.plainText)!;
			const [run] = member.text.runs;
			member.text.runs = [
				{ ...run!, text: 'Abc', underline },
				{ ...run!, text: 'de', underline, position: 'superscript' },
			];
			const drawn = draw({ model });
			expect(drawn.all('.letter-lines rect')).toHaveLength(underline ? 1 : 0);
			return drawn.all('[data-glow] path').length;
		};
		expect(lines(true)).toBe(lines(false) + 1);
	});
	it('makes a group cast the shadow of all it draws', () => {
		const outlines = (name: string) =>
			draw(only('more', name)).all('[data-shadow] path[fill="#000000"]').length;
		// A reflection does the same.
		for (const name of ['own shadow, glow', 'own shadow, reflection'])
			expect(outlines(name), name).toBeGreaterThanOrEqual(3);
		const plain = draw(only('more', 'own shadow'));
		expect(plain.all('[data-shadow] path')).toHaveLength(1);
		const drawn = draw(only('more', 'own shadow, glow'));
		const [shadow] = drawn.all('[data-shadow]');
		expect(shadow!.closest('[data-glow]')).toBeNull();
		expect(shadow!.querySelector('[data-glow]')).not.toBeNull();
		// The glow lies on the shadow and does not go around it.
		const [glow] = drawn.all('[data-shape-id] > [data-glow]');
		expect(glow!.querySelectorAll('path')).toHaveLength(3);
		expect(shadow!.compareDocumentPosition(glow!)).toBe(Node.DOCUMENT_POSITION_FOLLOWING);
	});
	it('does not make a group without geometry cast the shadow of its own geometry', () => {
		for (const name of ['own shadow, glow, no geometry', 'own shadow, reflection, no geometry'])
			expect(draw(only('more', name)).all('[data-shadow]'), name).toEqual([]);
	});
	it('casts a shadow with the group', () => {
		const drawn = draw(only('glow', 'group shadow'));
		const [cast] = drawn.all('[data-shadow] [data-glow]');
		const filter = drawn.find(cast!.getAttribute('filter'));
		expect(filter.querySelector('feFlood')!.getAttribute('flood-color')).toBe('#000000');
	});
	it('follows the theme, and goes around a picture the same way', () => {
		expect(draw(only('theme', 'theme format 2')).all('[data-glow]')).toHaveLength(1);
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
		// A group without a saved DisplayMode draws its own geometry after its members.
		expect(all('[data-geometry]').map((path) => path.hasAttribute('filter'))).toEqual([
			false,
			false,
			true,
		]);
	});
});

describe('a reflection', () => {
	it('is blurred by a third of the distance Visio saves', () => {
		const { model, shape } = only('mixed', 'blurred reflection');
		const { all, find } = draw({ model });
		const [blurred] = all('[data-reflection] > [filter]');
		const filter = find(blurred!.getAttribute('filter'));
		expect(Number(filter.firstElementChild!.getAttribute('stdDeviation')) / 128).toBeCloseTo(
			shape.style.reflection!.blur / 3,
			6,
		);
	});
	it('glows no further than it is seen', () => {
		const { all, find, svg } = draw(only('mixed', 'group glow, reflected member'));
		const { y1, y2 } = Object.fromEntries(
			[...find(all('mask rect')[0]!.getAttribute('fill')).attributes].map(({ name, value }) => [
				name,
				Number(value),
			]),
		);
		// The outline ends where the reflection has faded out, so the glow goes round its corners.
		const up = Number(
			svg.querySelector('[data-shape-id]')!.getAttribute('transform')!.slice(0, -1).split(' ')[5],
		);
		const mirrored = all('[data-glow] g:not([transform]) > path').map((path) =>
			path
				.getAttribute('d')!
				.match(/[-\d.e]+ [-\d.e]+/g)!
				.map((point) => up + Number(point.split(' ')[1])),
		);
		expect(mirrored).toHaveLength(1);
		expect(Math.min(...mirrored[0]!)).toBeCloseTo(y2! + 0.5 / 72, 3);
		expect(Math.max(...mirrored[0]!)).toBeLessThan(y1!);
		// Nothing is left to clip.
		expect(all('[data-glow] [clip-path], clipPath[id^="visio-glow-clip"]')).toEqual([]);
	});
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
		// What takes the pointer without being painted asks for this, and a copy inherits it.
		expect(reflection!.getAttribute('style')).toMatch(/--visio-hit:\s*none/);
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
	const size = (shape: VisioShape, id: string, side: number): VisioShape => ({
		...shape,
		id,
		children: shape.children.map((child) => ({
			...child,
			id: `${id}-${child.id}`,
			geometry: [
				{
					...child.geometry[0]!,
					path: `M 0 0 L ${side} 0 L ${side} ${side} L 0 ${side} L 0 0 Z`,
				},
			],
			width: side,
			height: side,
		})),
	});
	/** Many copies of a group with an effect of its own on a page of 17 by 11 inches. */
	const many = (count: number, side: number, style: Partial<VisioShape['style']>) => {
		const { model, shape } = only('glow', 'apart');
		const page = model.pages[0]!;
		[page.width, page.height] = [17, 11];
		page.shapes = Array.from({ length: count }, (_, index) => ({
			...size(shape, `g${index}`, side),
			style: { ...shape.style, ...style },
			transform: [1, 0, 0, 1, (index % 24) * 0.7, Math.floor(index / 24) * 0.8] as const,
		})) as unknown as VisioShape[];
		return draw({ model });
	};
	const glow = (inches: number) => ({ color: '#ff0000', opacity: 1, size: inches });
	const reflection = { opacity: 0.7, size: 1, distance: 0.05, blur: 0.05 };
	/** What the filters of the glows paint, in square inches of the page and with the reach of the blur. */
	const painted = ({ all, find }: ReturnType<typeof draw>) =>
		all('[data-glow]').reduce((sum, node) => {
			const filter = find(node.getAttribute('filter'));
			const side = (name: string) => Number(filter.getAttribute(name)) / 128;
			const deviation = filter.querySelector('feGaussianBlur')!.getAttribute('stdDeviation');
			const blur = (6 * Number(deviation)) / 128;
			const place = node.closest('[data-shape-id]')!.getAttribute('transform')!;
			const [dx, dy] = place
				.match(/[-\d.]+/g)!
				.slice(4)
				.map(Number) as [number, number];
			// A browser paints nothing beside the page.
			const clip = (from: number, length: number, end: number) =>
				Math.max(0, Math.min(end, from + length) - Math.max(0, from));
			const across = clip(side('x') + dx, side('width'), 17),
				up = clip(side('y') + dy, side('height'), 11);
			return sum + across * up * (1 + 2.5 * blur);
		}, 0);
	it('keeps every effect of a page with many small groups', () => {
		const drawn = many(300, 0.3, {
			glow: glow(0.1),
			reflection,
			shadow: {
				color: '#000000',
				opacity: 0.5,
				offsetX: 0.1,
				offsetY: -0.1,
				blur: 0.05,
				group: true,
			},
		} as never);
		expect(drawn.all('[data-reflection]')).toHaveLength(300);
		// Each once more in the shadow.
		expect(drawn.all('[data-glow]')).toHaveLength(600);
		expect(drawn.warnings.join()).not.toMatch(OMITTED);
	});
	it('limits glows by the area they paint and by their size, not by their number', () => {
		for (const [count, side, inches] of [
			[60, 0.3, 2.5],
			[600, 0.3, 2.5],
			[600, 9, 2.5],
			[600, 9, 0.25],
		] as const) {
			const drawn = many(count, side, { glow: glow(inches) });
			const name = `${count} of ${side} in at ${inches} in`;
			expect(drawn.all('[data-glow]').length, name).toBeGreaterThan(10);
			expect(painted(drawn), name).toBeLessThan(20_000);
			if (count === 600) expect(drawn.warnings.join(), name).toMatch(OMITTED);
			expect(drawn.all('[data-geometry]'), name).toHaveLength(count * 2);
		}
	});
	it('goes around the lines of text once there is too much of it to widen every letter', () => {
		const { model, shape } = only('more', 'text, large glow');
		const text = shape.children.find((child) => child.text.plainText)!.text;
		expect(draw({ model }).all('[data-glow] use')).toHaveLength(1);
		const long = 'Abcde fgh '.repeat(400);
		Object.assign(text, {
			plainText: long,
			runs: [{ ...text.runs[0]!, text: long }],
			paragraphs: [{ ...text.paragraphs![0]!, end: long.length }],
		});
		shape.style.glow = glow(2.5);
		const drawn = draw({ model });
		expect(drawn.all('[data-glow]')).toHaveLength(1);
		expect(drawn.all('[data-glow] use')).toEqual([]);
		// The other member, and all lines as one outline.
		expect(drawn.all('[data-glow] path')).toHaveLength(2);
	});
	it('grows by as much for every effect around another', () => {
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
		const { all } = draw({ model });
		expect(all('[data-glow]')).toHaveLength(41);
		expect(all('[data-geometry]')).toHaveLength(2);
		expect(all('path').length).toBeLessThan(200);
	});
	it('repeats no more than 20,000 nodes on a page', () => {
		const { model, shape } = only('reflection', 'apart');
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
		// Every one of these would show twice what is inside it.
		expect(all('[data-reflection]').length).toBeLessThan(15);
		expect(all('[data-geometry]')).toHaveLength(2);
		expect(warnings.join()).toMatch(OMITTED);
	});
	it('does not count a glow of nothing', () => {
		const { model, shape } = only('glow', 'apart');
		const empty = { ...shape, children: [], geometry: [] };
		model.pages[0]!.shapes = [
			...Array.from({ length: 8_000 }, (_, index) => ({ ...empty, id: `e${index}` })),
			shape,
		];
		const { all, warnings } = draw({ model });
		expect(all('[data-glow]')).toHaveLength(1);
		expect(warnings.join()).not.toMatch(OMITTED);
	});
});

describe('the page for the PDF writer', () => {
	it('says that the glow around text in a standard font is simplified without a canvas', async () => {
		const notes = async (name: string) => {
			const { pages } = await exportDocumentPdfDetailed(document, only('glow', name).model);
			return pages[0]!.degraded.join();
		};
		expect(await notes('filled member with text')).toMatch(/simplified/);
		expect(await notes('group text')).not.toMatch(/simplified/);
	});
	const page = (group: string, name: string) => {
		const { svg } = exportPageSvg(only(group, name).model, 0);
		return new DOMParser().parseFromString(svg, 'image/svg+xml').documentElement;
	};
	it('writes a glow out as wide outlines of its colour under a plain blur', () => {
		const before = page('glow', 'text, picture, arrow');
		const after = withCopies(before);
		const copies = (root: Element) =>
			[...root.querySelectorAll('use')].filter((use) =>
				/^#visio-(drawn|outline)-/.test(use.getAttribute('xlink:href')!),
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
	it('leaves the gaps of a dashed line free of its glow', () => {
		const after = withCopies(page('more', 'dashed line, glow'));
		const glow = after.querySelector('[data-glow]')!;
		const opacity = glowCoverage(glow, after, glow.parentElement!);
		expect([0.3, 0.79, 1.3].map((x) => opacity(x, 0) > 0.5)).toEqual([true, false, true]);
	});
	it('gives two pages ids of their own and a page the same ones each time', () => {
		const file = (name: string) => exportPageSvg(only('mixed', name).model, 0).svg;
		const ids = (svg: string) => [...svg.matchAll(/ id="([^"]+)"/g)].map(([, id]) => id!);
		const [one, other] = [file('glow and reflection'), file('glow, reflection and shadow')];
		expect(ids(one).length).toBeGreaterThan(3);
		expect(new Set(ids(one)).size).toBe(ids(one).length);
		expect(ids(one).filter((id) => ids(other).includes(id))).toEqual([]);
		expect(file('glow and reflection')).toBe(one);
		for (const [, id] of one.matchAll(/(?:url\(|href=")#([^)"]+)/g)) expect(ids(one)).toContain(id);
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
