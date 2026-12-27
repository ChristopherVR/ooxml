import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { parseVsdx } from './parser';
import native from './__fixtures__/ellipse-slanted-native.json';

const load = async () => {
	const url = new URL('./__fixtures__/ellipse-slanted-native.vsdx', import.meta.url);
	return (await parseVsdx(new Uint8Array(readFileSync(url)))).pages[0]!.shapes;
};

it.each(Object.entries(native))('draws the ellipse "%s" as Visio does', async (name, visio) => {
	const shape = (await load()).find((item) => item.nameU === name)!;
	const [, x, y, rx, ry] = /^M (\S+) (\S+) A (\S+) (\S+) /
		.exec(shape.geometry[0]!.path)!
		.map((value) => Number(value) * 72);
	expect(rx).toBeCloseTo(visio.rx, 2);
	expect(ry).toBeCloseTo(visio.ry, 2);
	expect(x).toBeCloseTo(visio.x, 1);
	expect(y).toBeCloseTo(visio.y, 1);
});

it('keeps the outline that a slanted ellipse cuts a hole into', async () => {
	const shape = (await load()).find((item) => item.nameU === 'hole')!;
	expect(shape.geometry[0]!.path).toMatch(/^M 0 0 L 0\.9 0 L .* Z?\s*M .* A /);
});
