import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { parseVsdx } from './parser';

it('draws elliptical arcs with a negative ratio or a ratio of 0', async () => {
	const file = new URL('./__fixtures__/arc-ratios-native.vsdx', import.meta.url);
	const { pages, diagnostics } = await parseVsdx(readFileSync(file));
	const path = Object.fromEntries(
		pages[0]!.shapes.map(({ name, geometry }) => [name, geometry[0]!.path]),
	);
	for (const [size, rest] of [
		['1', 'C0 0.6 0.4'],
		['2', 'C0 0.6 0.4'],
		['0.5', 'C0 0.6 0.4'],
		['2', 'C30 0.6 0.4'],
	]) {
		expect(path[`D${size} ${rest}`]).toContain(' A ');
		expect(path[`D-${size} ${rest}`]).toBe(path[`D${size} ${rest}`]);
	}
	expect(path['D0 C0 0.6 0.4']).toBe('M 0 0 L 1.2 0');
	expect(path['D0 C0 1 0.7']).toBe('M 0 0 L 1 0.7 L 1.2 0');
	expect(diagnostics.map(({ code }) => code)).not.toContain('invalid-geometry');
});
