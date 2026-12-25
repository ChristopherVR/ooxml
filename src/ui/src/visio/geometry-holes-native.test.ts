import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { expect, it } from 'vitest';
import { parseVsdx } from 'ooxml-core/visio';
import native from '../../../core/visio/__fixtures__/geometry-holes-native.json';
import { renderPage } from './render-svg';

const fixture = resolve(process.cwd(), '../core/visio/__fixtures__/geometry-holes-native.vsdx');
const OFFSETS: Record<string, number> = { edge: 0.62, between: 0.32, center: 0 };

/** Whether an axis-aligned square subpath contains the point at `x`, halfway up. */
function contains(subpath: string, x: number, y: number): boolean {
	const numbers = (subpath.match(/-?[\d.]+(?:e-?\d+)?/g) ?? []).map(Number);
	const xs = numbers.filter((_, index) => index % 2 === 0);
	const ys = numbers.filter((_, index) => index % 2 === 1);
	return x > Math.min(...xs) && x < Math.max(...xs) && y > Math.min(...ys) && y < Math.max(...ys);
}

it('cuts holes where filled geometry sections overlap, as Visio does', async () => {
	const model = await parseVsdx(new Uint8Array(readFileSync(fixture)));
	const page = model.pages[0]!;
	const { svg, dispose } = renderPage(model, page);
	for (const [name, points] of Object.entries(native)) {
		const shape = page.shapes.find((item) => item.nameU === name)!;
		const paths = [...svg.querySelectorAll(`[data-shape-id="${shape.id}"] > [data-geometry]`)];
		const filled = paths.filter((path) => path.getAttribute('fill') !== 'none');
		for (const [point, visio] of Object.entries(points)) {
			const x = shape.width / 2 - OFFSETS[point]!;
			const painted = filled.some((path) => {
				const subpaths = path.getAttribute('d')!.split(/(?=M)/);
				const inside = subpaths.filter((item) => contains(item, x, shape.height / 2)).length;
				return path.getAttribute('fill-rule') === 'evenodd' ? inside % 2 === 1 : inside > 0;
			});
			expect(painted, `${name} at ${point}`).toBe(visio);
		}
	}
	dispose();
});
