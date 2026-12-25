import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { parseVsdx } from './parser';
import native from './__fixtures__/theme-shared-font-native.json';

it('takes themed text fonts from the last theme part with the scheme ID, as Visio does', async () => {
	const url = new URL('./__fixtures__/theme-shared-font-native.vsdx', import.meta.url);
	const { pages } = await parseVsdx(new Uint8Array(readFileSync(url)));
	const ours = pages[0]!.shapes.map((shape) => [shape.nameU, shape.text!.fontFamily]);
	expect(Object.fromEntries(ours)).toEqual(native);
});
