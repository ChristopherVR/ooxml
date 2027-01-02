import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { parseVsdx } from './parser';

/** Place of the text area from the lower left corner of the shape's pin, and its size, in inches. */
const areas = async () => {
	const bytes = readFileSync(new URL('./__fixtures__/negative-size-native.vsdx', import.meta.url));
	const page = (await parseVsdx(bytes)).pages[0]!;
	return Object.fromEntries(
		page.shapes.slice(1).map(({ name, text }) => {
			const [, , , , e, f] = text.transform;
			return [name, [e, f, text.width, text.height].map((value) => Number(value.toFixed(3)))];
		}),
	);
};

it('gives a text the room of the absolute size, from the place its pins give', async () => {
	expect(await areas()).toEqual({
		plus: [0, 0, 1.2, 0.7],
		'minus w': [0, 0, 1.2, 0.7],
		'minus w left': [0, 0, 1.2, 0.7],
		'minus w right': [0, 0, 1.2, 0.7],
		'minus h': [0, 0, 1.2, 0.7],
		'minus h top': [0, 0, 1.2, 0.7],
		'minus h bottom': [0, 0, 1.2, 0.7],
		'minus both': [0, 0, 1.2, 0.7],
		'txt minus': [1.2, 0, 1.2, 0.7],
		'txt minus left': [1, 0, 0.8, 0.7],
		'txt minus pin 0': [0.6, 0, 0.8, 0.7],
		'txt h minus': [0, 0.7, 1.2, 0.7],
	});
});
