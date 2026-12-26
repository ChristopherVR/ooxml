import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { parseVsdx } from './parser';
import painted from './__fixtures__/line-without-geometry-native.json';

it('draws a line only for a shape with geometry, as Visio does', async () => {
	const url = new URL('./__fixtures__/line-without-geometry-native.vsdx', import.meta.url);
	const { pages } = await parseVsdx(new Uint8Array(readFileSync(url)));
	const outlines = pages[0]!.shapes.map((shape) => [shape.nameU, shape.geometry.length]);
	expect(Object.fromEntries(outlines)).toEqual(painted);
});
