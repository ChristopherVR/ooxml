import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { parseVsdx } from 'ooxml-core/visio';
import { describe, expect, it } from 'vitest';
import native from '../../../core/visio/__fixtures__/rotation-angles-native.json';
import { prepareVisioCharts } from './chart-painter';
import { renderPage } from './render-svg';
import { paintedAt } from './svg-paint.fixtures';

const file = resolve(process.cwd(), '../core/visio/__fixtures__/rotation-angles-native.vsdx');
describe('3-D angles of more than half a turn, against the picture Visio 16 exports', async () => {
	const drawing = await parseVsdx(new Uint8Array(readFileSync(file)));
	await prepareVisioCharts(drawing);
	const page = drawing.pages[0]!;
	const { svg, dispose } = renderPage(drawing, page);
	dispose();
	const root = svg.querySelector(':scope > g[transform]')!;

	it.each(Object.entries(native))('turns %s as Visio does', (name, places) => {
		const { id } = page.shapes.find((shape) => shape.name === name)!;
		const group = root.querySelector(`[data-shape-id="${id}"]`)!;
		for (const [x, y, ...color] of places) {
			const own = paintedAt(root, group, x!, y!);
			const off = Math.max(...own.map((value, channel) => Math.abs(value - color[channel]!)));
			expect(off, `${x}, ${y}`).toBeLessThan(12);
		}
	});
});
