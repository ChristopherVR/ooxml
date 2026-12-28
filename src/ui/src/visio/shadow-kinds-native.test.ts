import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { describe, expect, it } from 'vitest';
import { parseVsdx, type VisioMatrix } from 'ooxml-core/visio';
import {
	composeVisioTransform,
	joinVisioBoxes,
	padVisioBox,
	readVisioTransform,
	visioPathBox,
	type VisioBox,
} from 'ooxml-core/visio/ui';
import { exportPageSvg } from './export-svg';
import { withCopies } from './pdf-copies';
import { renderPage } from './render-svg';
import recorded from '../../../core/visio/__fixtures__/shadow-kinds-native.json';

interface Case {
	name: string;
	page: string;
	x: number;
	y: number;
	box?: number[];
	most?: number;
	deviation?: number;
	across?: number;
}
const cases = recorded.cases as Case[];
const file = resolve(process.cwd(), '../core/visio/__fixtures__/shadow-kinds-native.vsdx');
const source = await parseVsdx(new Uint8Array(readFileSync(file)));

function draw(name: string) {
	const { page: on } = cases.find((entry) => entry.name === name)!;
	const page = source.pages.find((candidate) => candidate.name === on)!;
	const shape = page.shapes.find((candidate) => candidate.name === name)!;
	const model = { ...source, pages: [{ ...page, shapes: [shape] }] };
	const { svg } = renderPage(model, model.pages[0]!);
	const id = svg.querySelector('[data-shape-id]')!;
	return { model, page, svg, shape: id, shadow: svg.querySelector<SVGElement>('[data-shadow]') };
}
const filterOf = (svg: Element, node: Element) =>
	svg.querySelector(`[id="${node.getAttribute('filter')!.slice(5, -1)}"]`)!;
/** From a node to the page, in inches with y up. */
function toPage(node: Element | null, height: number): VisioMatrix {
	const own = readVisioTransform(node?.getAttribute('transform') ?? null);
	const outer = node?.parentElement;
	const inner = outer && outer.localName === 'g' ? toPage(outer, height) : undefined;
	return inner ? composeVisioTransform(inner, own) : own;
}
/** Where the paths of a shadow are on the page. */
function boxOf(shadow: Element, height: number): VisioBox {
	let box: VisioBox | undefined;
	for (const path of shadow.querySelectorAll('path')) {
		const matrix = toPage(path, height);
		const line = path.getAttribute('stroke');
		// The line is as wide as the matrix makes it, across for one that is slanted.
		const wide = line && line !== 'none' ? Number(path.getAttribute('stroke-width')) / 2 : 0;
		const own = visioPathBox(path.getAttribute('d')!, matrix)!;
		const size = Math.sqrt(Math.abs(matrix[0] * matrix[3] - matrix[1] * matrix[2]));
		box = joinVisioBoxes(box, padVisioBox(own, wide * size));
	}
	const [left, top, right, bottom] = box!;
	// The y of an SVG goes down.
	return [left, height - bottom, right, height - top];
}

describe('the kinds of a shadow, as Visio 16 paints them', () => {
	// The width of a slanted line is not measured here.
	it.each(
		cases.filter(
			({ name, box }) =>
				box && !/text|picture|group/.test(name) && name !== 'oblique, line, turned',
		),
	)('$name', ({ name, box, deviation }) => {
		const { svg, shadow, page } = draw(name);
		const drawn = boxOf(shadow!, page.height);
		// A tenth of a stroke at a corner that Visio rounds, and a blurred edge read at two fifths.
		box!.forEach((edge, index) =>
			expect(Math.abs(drawn[index]! - edge), `${name} ${index}: ${drawn}`).toBeLessThan(0.05),
		);
		if (!deviation) return;
		const blur = filterOf(svg, shadow!).querySelector('feGaussianBlur')!;
		const scale = toPage(shadow, page.height);
		expect(Number(blur.getAttribute('stdDeviation')) * Math.hypot(scale[0], scale[1])).toBeCloseTo(
			deviation,
			2,
		);
	});
	it('has none where Visio paints none', () => {
		for (const { name } of cases.filter(
			({ most, across, box }) => !box && !(across || most! > 0.1),
		))
			if (!name.startsWith('inner, group')) expect(draw(name).shadow, name).toBeNull();
		// What Visio paints a tenth red is the edge of the text itself.
		expect(draw('text of a clear fill').shadow?.querySelector('use')).toBeFalsy();
		expect(draw('group, itself').shadow?.querySelector('path,use')).toBeFalsy();
	});
	it('casts the fill and the line one over the other', () => {
		const [fill, line] = [...draw('half clear').shadow!.querySelectorAll('path')];
		expect([fill!.getAttribute('opacity'), line!.getAttribute('opacity')]).toEqual(['0.5', '0.5']);
		expect([fill!.getAttribute('stroke'), line!.getAttribute('fill')]).toEqual(['none', 'none']);
	});
	it('casts texts and pictures by reference, in the colour of the shadow', () => {
		for (const [name, count] of [
			['text', 1],
			['picture', 1],
			['group, whole', 2],
		] as const) {
			const { svg, shadow } = draw(name);
			const uses = [...shadow!.querySelectorAll('use')];
			expect(uses, name).toHaveLength(count);
			for (const use of uses)
				expect(svg.querySelector(use.getAttribute('href') ?? ''), name).not.toBeNull();
			const colored = shadow!.querySelector('[data-recolor]')!;
			expect(filterOf(svg, colored).querySelector('feFlood')!.getAttribute('flood-color')).toBe(
				'#ff0000',
			);
			// The text itself is on the page once.
			expect(svg.querySelectorAll('text'), name).toHaveLength(name === 'picture' ? 0 : 1);
		}
	});
});

describe('an inner shadow', () => {
	it('is what a copy that is moved and blurred leaves uncovered', () => {
		const { svg, shape, shadow } = draw('inner, blurred');
		const filter = filterOf(svg, shadow!.querySelector('[data-inner]')!);
		expect([...filter.children].map((part) => part.localName)).toEqual([
			'feOffset',
			'feGaussianBlur',
			'feFlood',
			'feComposite',
			'feComposite',
		]);
		const place = filter.querySelector('feOffset')!;
		const amount = (name: string) => Math.sign(Number(place.getAttribute(name)));
		// Up and to the left on the page, whose y goes up inside a shape.
		expect([amount('dx'), amount('dy')]).toEqual([-1, 1]);
		// Above all that the shape paints.
		const own = [...shape.querySelectorAll('path')].filter(
			(path) => !path.closest('[data-shadow]'),
		);
		expect(
			own.every((path) => shadow!.compareDocumentPosition(path) & Node.DOCUMENT_POSITION_PRECEDING),
		).toBe(true);
	});
	it('turns with the page, not with the shape', () => {
		const { svg, shadow } = draw('inner, turned');
		const place = filterOf(svg, shadow!.querySelector('[data-inner]')!).querySelector('feOffset')!;
		expect(Math.sign(Number(place.getAttribute('dx')))).toBe(1);
	});
	it('lies on all that a group draws when it shows there', () => {
		expect(draw('inner, group 2').shadow!.querySelectorAll('path')).toHaveLength(2);
		expect(draw('inner, group 0').shadow?.querySelector('path')).toBeFalsy();
	});
});

it('makes the shadow of a text with a background clear as a whole for a PDF', () => {
	const shadowOf = (backgroundColor?: string, blur = 0) => {
		const { model, page } = draw('text');
		const [shape] = page.shapes.filter(({ name }) => name === 'text');
		const shadow = { ...shape!.style.shadow!, opacity: 0.8, blur };
		const changed = {
			...shape!,
			style: { ...shape!.style, shadow },
			text: { ...shape!.text, ...(backgroundColor ? { backgroundColor } : {}) },
		};
		const pages = [{ ...model.pages[0]!, shapes: [changed] }];
		const { svg } = exportPageSvg({ ...model, pages }, 0, { output: 'print' });
		const root = withCopies(new DOMParser().parseFromString(svg, 'image/svg+xml').documentElement);
		return { root, shadow: root.querySelector('[data-shadow]')! };
	};
	for (const blur of [0, 0.05]) {
		const { root, shadow } = shadowOf('#00ffff', blur);
		// The writer gives each part the opacity of its group, and the letters lie on the background.
		expect(shadow.querySelectorAll('rect, text').length).toBeGreaterThan(1);
		expect(shadow.getAttribute('opacity')).toBeNull();
		const id = shadow.parentElement!.getAttribute('mask')!.slice(5, -1);
		const mask = [...root.querySelectorAll('mask')].find((node) => node.id === id)!;
		const [rect] = mask.children;
		const paint = [...root.querySelectorAll('linearGradient')].find(
			(node) => `url(#${node.id})` === rect!.getAttribute('fill'),
		)!;
		expect([...paint.children].map((stop) => stop.getAttribute('stop-opacity'))).toEqual([
			'0.8',
			'0.8',
		]);
		// All of the page, in the units of the shape.
		const matrix = toPage(shadow.parentElement!.parentElement, 0);
		expect(Number(rect!.getAttribute('width')) * Math.abs(matrix[0])).toBeCloseTo(
			source.pages[0]!.width,
			6,
		);
	}
	const plain = shadowOf();
	expect(plain.shadow.getAttribute('opacity')).toBe('0.8');
	expect(plain.root.querySelector('mask')).toBeNull();
});

it('writes the text of a shadow in its colour for a PDF', () => {
	const { svg } = exportPageSvg(draw('text').model, 0, { output: 'print' });
	const page = withCopies(new DOMParser().parseFromString(svg, 'image/svg+xml').documentElement);
	const text = page.querySelector('[data-shadow] text')!;
	expect(text.textContent).toBe('Ab');
	const colors = [...text.querySelectorAll('[fill]'), text].map((part) =>
		part.getAttribute('fill'),
	);
	expect(colors.filter(Boolean)).toContain('#ff0000');
	expect(page.querySelector('[data-shadow] [filter]')).toBeNull();
	// Nothing in the browser paints an inner shadow here, so there is none rather than a plain one.
	const inner = exportPageSvg(draw('inner').model, 0, { output: 'print' });
	const other = withCopies(
		new DOMParser().parseFromString(inner.svg, 'image/svg+xml').documentElement,
	);
	expect(other.querySelector('[data-inner]')).toBeNull();
});
