import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { parseVsdx } from './parser';
import native from './__fixtures__/corner-rounding-native.json';

it('rounds the corners of straight lines at any angle as Visio does', async () => {
	const url = new URL('./__fixtures__/corner-rounding-native.vsdx', import.meta.url);
	const { pages, diagnostics } = await parseVsdx(new Uint8Array(readFileSync(url)));
	const radii = Object.keys(native).map((name) => {
		const { path } = pages[0]!.shapes.find(({ nameU }) => nameU === name)!.geometry[0]!;
		return [name, [...path.matchAll(/A ([\d.]+)/g)].map(([, radius]) => +(+radius!).toFixed(3))];
	});
	// Visio writes the radii with three decimals of a point.
	for (const [name, found] of radii as [keyof typeof native, number[]][]) {
		const expected: readonly number[] = native[name];
		expect([name, found.length]).toEqual([name, expected.length]);
		for (const [i, radius] of found.entries())
			expect(Math.abs(radius - expected[i]!), `${name} ${i}`).toBeLessThan(0.0015);
	}
	expect(
		diagnostics
			.filter(({ code }) => code === 'unsupported-corner-rounding')
			.map(({ shapeId }) => pages[0]!.shapes.find(({ id }) => id === shapeId)!.nameU),
	).toEqual(['repeated point']);
});
