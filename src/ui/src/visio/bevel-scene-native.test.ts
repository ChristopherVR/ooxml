import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { parseVsdx } from 'ooxml-core/visio';
import { afterEach, expect, it } from 'vitest';
import measured from '../../../core/visio/__fixtures__/bevel-scene-native.json';
import { renderPage } from './render-svg';

const file = resolve(process.cwd(), '../core/visio/__fixtures__/bevel-scene-native.vsdx');
type Matrix = [number, number, number, number, number, number];
type Side = 'face' | 'top' | 'right' | 'bottom' | 'left';

afterEach(() => document.body.replaceChildren());

async function render() {
	const drawing = await parseVsdx(new Uint8Array(readFileSync(file)));
	const page = drawing.pages[0]!;
	const names = new Map<string, string>();
	const visit = (shapes: typeof page.shapes) => {
		for (const shape of shapes) {
			names.set(shape.nameU ?? '', shape.id);
			visit(shape.children);
		}
	};
	visit(page.shapes);
	const { svg, dispose } = renderPage(drawing, page);
	document.body.append(svg);
	const shape = (name: string) => svg.querySelector(`[data-shape-id="${names.get(name)}"]`)!;
	return { svg, shape, dispose, height: page.height };
}
const matrixOf = (element: Element): Matrix => {
	const text = element.getAttribute('transform') ?? '';
	const scale = /^scale\(([^)]*)\)$/.exec(text);
	if (scale) {
		const [x, y] = scale[1]!.split(/[ ,]+/).map(Number);
		return [x!, 0, 0, y ?? x!, 0, 0];
	}
	// jsdom has no transform lists, so read the forms the renderer writes.
	return [...text.matchAll(/(\w+)\(([^)]*)\)/g)].reduce<Matrix>(
		(all, [, name, list]) => {
			const v = list!.trim().split(/[ ,]+/).map(Number);
			if (name === 'matrix') return times(all, v as Matrix);
			if (name === 'translate') return times(all, [1, 0, 0, 1, v[0]!, v[1] ?? 0]);
			if (name === 'scale') return times(all, [v[0]!, 0, 0, v[1] ?? v[0]!, 0, 0]);
			throw new Error(`transform ${name}`);
		},
		[1, 0, 0, 1, 0, 0],
	);
};
const times = (a: Matrix, b: Matrix): Matrix => [
	a[0] * b[0] + a[2] * b[1],
	a[1] * b[0] + a[3] * b[1],
	a[0] * b[2] + a[2] * b[3],
	a[1] * b[2] + a[3] * b[3],
	a[0] * b[4] + a[2] * b[5] + a[4],
	a[1] * b[4] + a[3] * b[5] + a[5],
];
/** From an element's coordinates to those of the drawing's root. */
function placed(element: Element): Matrix {
	let result: Matrix = [1, 0, 0, 1, 0, 0];
	for (
		let node: Element | null = element;
		node && node.localName !== 'svg';
		node = node.parentElement
	)
		result = times(matrixOf(node), result);
	return result;
}

it('lights a bevel in turned page pixels, so its face keeps the fill', async () => {
	const { shape, svg, dispose } = await render();
	for (const [name, colours] of Object.entries(measured.colours)) {
		const bevel = shape(name).querySelector('[data-bevel]')!;
		const [a, b, c, d] = placed(bevel);
		// Chromium scales the light's height by the mean of the two scales: 0 under a mirrored axis,
		// which the copy in a reflection has. Turned by 90 degrees it paints both upright first.
		expect(b, name).toBeCloseTo(-1 / 96, 6);
		expect(c, name).toBeCloseTo(1 / 96, 6);
		expect(Math.abs(a) + Math.abs(d), name).toBeLessThan(1e-9);

		// Work the filter out for the face and for the facets of a 45 degree chamfer.
		const filter = svg.querySelector(/url\((#[^)]+)\)/.exec(bevel.getAttribute('filter')!)![1]!)!;
		const light = filter.querySelector('feDistantLight')!;
		const [azimuth, elevation] = ['azimuth', 'elevation'].map(
			(key) => (Number(light.getAttribute(key)) * Math.PI) / 180,
		) as [number, number];
		const [low, high] = [...filter.querySelectorAll('feColorMatrix')].map((node) =>
			node.getAttribute('values')!.trim().split(/\s+/).map(Number),
		) as [number[], number[]];
		const fill = name === 'circle' ? [112, 173, 71] : [68, 114, 196];
		const paint = (nx: number, ny: number, nz: number) => {
			const [cos, sin] = [Math.cos(elevation), Math.sin(elevation)];
			const lit = Math.max(
				0,
				Math.min(1, nx * cos * Math.cos(azimuth) + ny * cos * Math.sin(azimuth) + nz * sin),
			);
			const alpha = (row: number[]) => Math.max(0, Math.min(1, row[15]! * lit + row[19]!));
			return fill.map((v) => {
				const dark = v * (1 - alpha(low));
				return dark + (255 - dark) * alpha(high);
			});
		};
		const near = (actual: number[], expected: readonly number[], within: number, what: string) => {
			for (const [i, v] of actual.entries())
				expect(Math.abs(v - expected[i]!), `${name} ${what} ${actual}`).toBeLessThan(within);
		};
		near(paint(0, 0, 1), colours.face, 12, 'face');
		if (!name.startsWith('angle')) continue;
		const s = Math.SQRT1_2;
		const facets: Record<Exclude<Side, 'face'>, [number, number]> = {
			top: [0, -s],
			right: [s, 0],
			bottom: [0, s],
			left: [-s, 0],
		};
		for (const [side, [x, y]] of Object.entries(facets))
			near(paint(-y, x, s), colours[side as Side], 18, side);
	}
	dispose();
});

it('projects the members of a turned group as one scene', async () => {
	const { shape, svg, dispose, height } = await render();
	const root = matrixOf(svg.querySelector(':scope > g[transform]') ?? svg);
	expect(root[3]).not.toBe(0);
	for (const [name, box] of Object.entries(measured.boxes)) {
		const path = shape(name).querySelector('[data-geometry]')!;
		const m = placed(path);
		const numbers = path
			.getAttribute('d')!
			.match(/-?[\d.]+(?:e-?\d+)?/g)!
			.map(Number);
		const points = Array.from({ length: numbers.length / 2 }, (_, i) => {
			const [x, y] = [numbers[2 * i]!, numbers[2 * i + 1]!];
			return [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]] as const;
		});
		const xs = points.map(([x]) => x);
		const [left, right] = [Math.min(...xs), Math.max(...xs)];
		const side = (at: number) => {
			const ys = points.filter(([x]) => Math.abs(x - at) < 1e-3).map(([, y]) => y);
			return Math.max(...ys) - Math.min(...ys);
		};
		expect(height).toBe(6);
		// Two pixels of the 192 dpi export.
		expect(Math.abs(side(left) - box.leftHeight), `${name} left`).toBeLessThan(0.012);
		expect(Math.abs(side(right) - box.rightHeight), `${name} right`).toBeLessThan(0.012);
		expect(Math.abs(left - box.left), `${name} at`).toBeLessThan(name === 'far' ? 1 : 0.012);
		expect(Math.abs(right - box.right), `${name} to`).toBeLessThan(0.012);
	}
	// The nearer solid is drawn last although it is saved first, and both have their side faces.
	const [near, far] = [shape('near'), shape('far')];
	expect(far.compareDocumentPosition(near) & Node.DOCUMENT_POSITION_FOLLOWING).toBeTruthy();
	for (const solid of [near, far])
		expect(solid.querySelectorAll('[data-extrusion] path')).toHaveLength(1);
	dispose();
});
