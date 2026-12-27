import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { parseVsdx } from './parser';
import native from './__fixtures__/missing-margin-native.json';

it('has no text margins where none are saved, as Visio does', async () => {
	const url = new URL('./__fixtures__/missing-margin-native.vsdx', import.meta.url);
	const { pages } = await parseVsdx(new Uint8Array(readFileSync(url)));
	for (const [name, margin] of Object.entries(native)) {
		const { text } = pages[0]!.shapes.find((shape) => shape.nameU === name)!;
		for (const side of ['left', 'right', 'top', 'bottom'] as const)
			expect(text.margins[side], `${name}, ${side}`).toBeCloseTo(margin, 4);
	}
});
