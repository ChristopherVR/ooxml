import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { parseVsdx } from 'ooxml-core/visio';
import { describe, expect, it } from 'vitest';
import native from '../../../core/visio/__fixtures__/solid-sides-native.json';
import { prepareVisioCharts } from './chart-painter';
import { renderPage } from './render-svg';
import { paintedAt } from './svg-paint.fixtures';

const file = resolve(process.cwd(), '../core/visio/__fixtures__/solid-sides-native.vsdx');
const drawing = await parseVsdx(new Uint8Array(readFileSync(file)));
await prepareVisioCharts(drawing);
const page = drawing.pages[0]!;
const { svg, dispose } = renderPage(drawing, page);
dispose();
const root = svg.querySelector(':scope > g[transform]')!;
const everyShape = page.shapes.flatMap((shape) => [shape, ...shape.children]);
const shapeOf = (name: string) =>
	root.querySelector(`[data-shape-id="${everyShape.find((shape) => shape.name === name)!.id}"]`)!;

describe('the sides and the effects of solids, against the picture Visio 16 exports of them', () => {
	it.each(Object.entries(native.colors))('paints %s in the same light', (name, places) => {
		const group = shapeOf(name);
		const off = places.map(([x, y, ...color]) => {
			const own = paintedAt(root, group, x!, y!);
			return Math.max(...own.map((value, channel) => Math.abs(value - color[channel]!)));
		});
		// Levels of 255. Walls with the light of the face are up to 129 off.
		expect(off.reduce((sum, value) => sum + value, 0) / off.length).toBeLessThan(10);
		expect(Math.max(...off)).toBeLessThan(40);
	});
});
