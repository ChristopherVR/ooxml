import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { expect, it } from 'vitest';
import { parseVsdx } from 'ooxml-core/visio';
import { convertSvgPage, loadSvgRegions } from 'ooxml-core/pdf/write';
import { exportPageSvg } from './export-svg';

const file = resolve(process.cwd(), '../core/visio/__fixtures__/gradient-kinds-native.vsdx');
const source = await parseVsdx(new Uint8Array(readFileSync(file)));
const draw = (name: string) => {
	const page = source.pages[0]!;
	const shapes = page.shapes.filter((shape) => shape.name === name);
	const { svg, width, height } = exportPageSvg({ ...source, pages: [{ ...page, shapes }] });
	const root = new DOMParser().parseFromString(svg, 'image/svg+xml').documentElement;
	return { root, width, height };
};
const amounts = (node: Element, names: readonly string[]) =>
	names.map((name) => Number(node.getAttribute(name)));

it('places a rectangular gradient over the width of a line, not over the box of its path', () => {
	const { root } = draw('line direction 10');
	const pattern = root.querySelector('pattern[data-regions]')!;
	const box = amounts(pattern, ['x', 'y', 'width', 'height']);
	[-0.075, -0.075, 1.15, 0.95].forEach((value, side) => expect(box[side]).toBeCloseTo(value, 6));
	expect(pattern.getAttribute('patternUnits')).toBe('userSpaceOnUse');
	expect(root.querySelector(`path[stroke="url(#${pattern.id})"]`)).not.toBeNull();
});

it('goes on in mirror images past the outline beside a fill gradient', () => {
	const { root } = draw('line direction 8 beside a fill, on both sides');
	const stroke = root.querySelector('path[stroke^="url("]')!.getAttribute('stroke')!.slice(5, -1);
	const pattern = root.querySelector(`[id="${stroke}"]`)!;
	const box = amounts(pattern, ['x', 'y', 'width', 'height']);
	[0, 0, 2, 1.6].forEach((value, side) => expect(box[side]).toBeCloseTo(value, 6));
	// The first triangle of each quarter leaves the corner in the middle, or that of the tile.
	const turns = [...pattern.children].map((region) => {
		const paint = root.querySelector(`[id="${region.getAttribute('fill')!.slice(5, -1)}"]`)!;
		return Number(/rotate\((-?\d+)/.exec(paint.getAttribute('gradientTransform')!)![1]);
	});
	expect(turns.map((turn) => ((turn % 360) + 360) % 360)).toEqual([
		90, 270, 90, 270, 180, 180, 0, 0,
	]);
});

it('keeps an upright one upright in a turned shape', () => {
	const pattern = draw('upright fill direction 10').root.querySelector('pattern[data-regions]')!;
	const [a, b] = pattern
		.getAttribute('patternTransform')!
		.match(/-?[\d.]+(?:e-?\d+)?/g)!
		.map(Number);
	expect((Math.atan2(b!, a!) * 180) / Math.PI).toBeCloseTo(-30, 4);
});

it.each([
	'line direction 8',
	'upright fill direction 11',
	'line direction 10 beside a fill',
	'line direction 9 beside a fill, on both sides',
])('%s stays a vector in a PDF', async (name) => {
	const { root, width, height } = draw(name);
	const regions = await loadSvgRegions(root);
	expect(regions).toBeDefined();
	const result = convertSvgPage(root, width, height, new Map(), undefined, undefined, regions);
	expect([result.fallback, result.degraded]).toEqual([[], []]);
});
