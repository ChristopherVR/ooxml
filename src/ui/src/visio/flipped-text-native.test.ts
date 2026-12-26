import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { expect, it } from 'vitest';
import { parseVsdx } from 'ooxml-core/visio';
import { copySnapshotScene } from 'ooxml-core/visio/ui';
import native from '../../../core/visio/__fixtures__/flipped-text-native.json';
import { renderPage } from './render-svg';

const fixture = resolve(process.cwd(), '../core/visio/__fixtures__/flipped-text-native.vsdx');

type Matrix = [number, number, number, number, number, number];
const multiply = (m: Matrix, n: Matrix): Matrix => [
	m[0] * n[0] + m[2] * n[1],
	m[1] * n[0] + m[3] * n[1],
	m[0] * n[2] + m[2] * n[3],
	m[1] * n[2] + m[3] * n[3],
	m[0] * n[4] + m[2] * n[5] + m[4],
	m[1] * n[4] + m[3] * n[5] + m[5],
];
/** All transforms from the page to `element`, as one matrix. */
function toPage(element: Element | null): Matrix {
	if (!element) return [1, 0, 0, 1, 0, 0];
	let result = toPage(element.parentElement);
	for (const [, kind, list] of (element.getAttribute('transform') ?? '').matchAll(
		/(\w+)\(([^)]*)\)/g,
	)) {
		const v = list!
			.trim()
			.split(/[\s,]+/)
			.map(Number);
		result = multiply(
			result,
			kind === 'matrix'
				? (v as Matrix)
				: kind === 'translate'
					? [1, 0, 0, 1, v[0]!, v[1]!]
					: [v[0]!, 0, 0, v[1]!, 0, 0],
		);
	}
	return result;
}

it('moves the text of a flipped shape but never mirrors its letters', async () => {
	const model = await parseVsdx(new Uint8Array(readFileSync(fixture)));
	// Printing and exports draw a copy of the scene.
	for (const scene of [model, copySnapshotScene(model)]) {
		const { svg, dispose } = renderPage(scene, scene.pages[0]!);
		for (const [name, { x, y, angle }] of Object.entries(native)) {
			const row = svg.querySelector(`[data-shape-name="${name}"] text > tspan`)!;
			const [a, b, c, d, e, f] = toPage(row);
			expect(a * d - b * c, name).toBeCloseTo(1);
			expect((Math.atan2(-b, a) * 180) / Math.PI, name).toBeCloseTo(angle, 0);
			const left = Number(row.getAttribute('x')),
				base = Number(row.getAttribute('y'));
			expect(a * left + c * base + e, name).toBeCloseTo(x, 2);
			expect(b * left + d * base + f, name).toBeCloseTo(y, 2);
		}
		dispose();
	}
});
