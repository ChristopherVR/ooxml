import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { expect, it } from 'vitest';
import { parseVsdx } from 'ooxml-core/visio';
import { flattenSvgPath } from '../../../core/geometry/svg-path-flatten';
import native from '../../../core/visio/__fixtures__/fill-gaps-native.json';
import { renderPage } from './render-svg';

const fixture = resolve(process.cwd(), '../core/visio/__fixtures__/fill-gaps-native.vsdx');
/** The grid that `fill-gaps-native.json` was read on, as shares of the box from the lower left. */
const ACROSS = [0.12, 0.33, 0.52, 0.74, 0.9];
const DOWN = [0.85, 0.64, 0.47, 0.24, 0.07];

/** Whether a path covers a point under its own fill rule. */
function covers(path: Element, x: number, y: number): boolean {
	let winding = 0,
		crossings = 0;
	for (const outline of flattenSvgPath(path.getAttribute('d')!, 16))
		for (const [index, a] of outline.entries()) {
			const b = outline[(index + 1) % outline.length]!;
			if (a.y <= y === b.y <= y) continue;
			if (a.x + ((y - a.y) / (b.y - a.y)) * (b.x - a.x) <= x) continue;
			crossings++;
			winding += b.y > a.y ? 1 : -1;
		}
	return path.getAttribute('fill-rule') === 'evenodd' ? crossings % 2 === 1 : winding !== 0;
}

it('fills straight across a MoveTo, in shapes and in patterns, as Visio does', async () => {
	const model = await parseVsdx(new Uint8Array(readFileSync(fixture)));
	const page = model.pages[0]!;
	const { svg, dispose } = renderPage(model, page);
	for (const [name, expected] of Object.entries(native)) {
		const shape = page.shapes.find((item) => item.nameU === name)!;
		const red = [...svg.querySelectorAll(`[data-shape-id="${shape.id}"] path`)].filter(
			(path) => path.getAttribute('fill') === '#ff0000',
		);
		const painted = DOWN.map((v, row) =>
			ACROSS.map((u, column) => {
				if (expected[row]![column] === '?') return '?';
				return red.some((path) => covers(path, u * shape.width, v * shape.height)) ? '#' : '.';
			}).join(''),
		);
		expect(painted, name).toEqual(expected);
	}
	dispose();
});
