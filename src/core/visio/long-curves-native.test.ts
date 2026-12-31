import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { parseVsdx } from './parser';

it('draws large curves and curves with many points as they are', async () => {
	const bytes = readFileSync(new URL('./__fixtures__/long-curves-native.vsdx', import.meta.url));
	const { pages, diagnostics } = await parseVsdx(bytes);
	const curves = Object.fromEntries(
		pages[0]!.shapes.slice(1).map(({ name, geometry }) => {
			const path = geometry[0]!.path;
			return [name, [path.replace(/[^A-Z]/g, '').replace(/C+/, 'C'), path.split('C').length - 1]];
		}),
	);
	// A clamped cubic curve has three Beziers less than control points.
	expect(curves).toEqual({ large: ['MC', 37], 'many points': ['MC', 317] });
	expect(diagnostics.filter(({ code }) => code.startsWith('geometry-'))).toEqual([]);
});
