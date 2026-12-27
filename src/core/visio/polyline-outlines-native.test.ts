import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { parseVsdx } from './parser';
import native from './__fixtures__/polyline-outlines-native.json';

it('keeps inherited and detailed polyline outlines, as Visio does', async () => {
	const bytes = readFileSync(
		new URL('./__fixtures__/polyline-outlines-native.vsdx', import.meta.url),
	);
	const { pages } = await parseVsdx(new Uint8Array(bytes));
	const points = pages[0]!.shapes.map((shape) => [
		shape.nameU,
		shape.geometry.reduce((sum, { path }) => sum + (path.match(/[ML]/g)?.length ?? 0), 0),
	]);
	expect(Object.fromEntries(points)).toEqual(native);
});
