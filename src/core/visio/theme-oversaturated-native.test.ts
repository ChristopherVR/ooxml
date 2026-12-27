import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { parseVsdx } from './parser';
import native from './__fixtures__/theme-oversaturated-native.json';

it('clamps oversaturated theme fills as Visio does', async () => {
	const bytes = readFileSync(
		new URL('./__fixtures__/theme-oversaturated-native.vsdx', import.meta.url),
	);
	const { pages } = await parseVsdx(new Uint8Array(bytes));
	const ours = pages[0]!.shapes.map((shape) => [shape.nameU, shape.style.fill]);
	expect(Object.fromEntries(ours)).toEqual(native);
});
