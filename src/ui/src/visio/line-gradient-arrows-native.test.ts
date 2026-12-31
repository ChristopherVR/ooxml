import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { expect, it } from 'vitest';
import { parseVsdx, type VisioStyle } from 'ooxml-core/visio';
import { convertSvgPage, loadSvgRegions } from 'ooxml-core/pdf/write';
import { writePageSvg } from './export-svg';

const file = resolve(process.cwd(), '../core/visio/__fixtures__/line-gradient-arrows-native.vsdx');
const source = await parseVsdx(new Uint8Array(readFileSync(file)));
const draw = (name: string, change: (style: VisioStyle) => VisioStyle = (style) => style) => {
	const page = source.pages[0]!;
	const saved = page.shapes.find((shape) => shape.name === name)!;
	const shape = { ...saved, style: change(saved.style) };
	const { svg, width, height } = writePageSvg(
		{ ...source, pages: [{ ...page, shapes: [shape] }] },
		0,
	);
	const root = new DOMParser().parseFromString(svg, 'image/svg+xml').documentElement;
	return { root, width, height };
};
const paintOf = (root: Element, paint: string | null) =>
	root.querySelector(`[id="${/^url\(#(.*)\)$/.exec(paint!)![1]}"]`)!;
const ends = (gradient: Element) => ['x1', 'x2'].map((name) => Number(gradient.getAttribute(name)));

it('paints the arrowheads of a line with its gradient, where they are', () => {
	const { root } = draw('heads');
	const [line, ...heads] = root.querySelectorAll('g > g > path');
	expect(heads).toHaveLength(2);
	expect(root.querySelector('marker')).toBeNull();
	const stroke = line!.getAttribute('stroke');
	for (const head of heads) {
		expect(head.getAttribute('fill')).toBe(stroke);
		expect(head.hasAttribute('transform')).toBe(false);
	}
	// The tips of both, and an area that reaches past them by the diagonal of an arrowhead.
	expect(heads.map((head) => Number(/L (\S+)/.exec(head.getAttribute('d')!)![1]))).toEqual([
		expect.closeTo(0),
		expect.closeTo(1.2),
	]);
	const reach = Math.hypot(0.27, 0.135);
	expect(ends(paintOf(root, stroke))).toEqual([
		expect.closeTo(-reach),
		expect.closeTo(1.2 + reach),
	]);
});

it('gives the arrowheads the wider gradient beside a fill gradient', () => {
	const { root } = draw('heads beside a fill');
	const [line, head] = root.querySelectorAll('g > g > path');
	const [own, wide] = [
		paintOf(root, line!.getAttribute('stroke')),
		paintOf(root, head!.getAttribute('fill')),
	];
	expect(ends(own)).toEqual([expect.closeTo(0), expect.closeTo(1.2)]);
	expect(own.getAttribute('spreadMethod')).toBe('reflect');
	expect(ends(wide)[0]).toBeCloseTo(-Math.hypot(0.27, 0.135));
	expect(wide.getAttribute('spreadMethod')).toBeNull();
});

it('strokes an open arrowhead with the gradient', () => {
	const { root } = draw('open heads');
	const [line, head] = root.querySelectorAll('g > g > path');
	expect(head!.getAttribute('stroke')).toBe(line!.getAttribute('stroke'));
	expect(head!.getAttribute('fill')).toBe('none');
});

it('keeps the marker of a line in one color', () => {
	const { root } = draw('heads', (style) => {
		const plain = { ...style };
		delete plain.lineGradient;
		return plain;
	});
	expect(root.querySelectorAll('[marker-start], [marker-end]')).toHaveLength(1);
	expect(root.querySelectorAll('marker')).toHaveLength(2);
});

it('fades the arrowheads in a shadow with the line', () => {
	const shadow = { color: '#ff0000', opacity: 1, offsetX: 0.1, offsetY: -0.1, blur: 0 };
	const { root } = draw('heads', (style) => ({
		...style,
		shadow,
		lineGradient: {
			...style.lineGradient!,
			stops: style.lineGradient!.stops.map((stop, index) => ({ ...stop, opacity: index / 2 })),
		},
	}));
	const [line, ...heads] = root.querySelectorAll('[data-shadow] path');
	expect(heads.map((head) => head.getAttribute('fill'))).toEqual(
		Array(2).fill(line!.getAttribute('stroke')),
	);
	const stops = [...paintOf(root, line!.getAttribute('stroke')).children];
	expect(new Set(stops.map((stop) => stop.getAttribute('stop-color')))).toEqual(
		new Set(['#ff0000']),
	);
});

it.each([
	'heads',
	'open heads',
	'corner, direction 3',
	'corner, direction 8',
	'heads beside a fill',
])('%s: stays a vector in a PDF', async (name) => {
	const { root, width, height } = draw(name);
	const result = convertSvgPage(
		root,
		width,
		height,
		new Map(),
		undefined,
		undefined,
		await loadSvgRegions(root),
	);
	expect([result.fallback, result.degraded]).toEqual([[], []]);
});
