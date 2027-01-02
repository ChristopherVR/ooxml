import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { parseVsdx } from './parser';

it('draws polylines and curves whose points are formulas', async () => {
	const file = new URL('./__fixtures__/point-formulas-native.vsdx', import.meta.url);
	const { pages, diagnostics } = await parseVsdx(readFileSync(file));
	const [star, resized, controls, curve] = pages[0]!.shapes.slice(1);
	expect(star!.geometry[0]!.path).toContain('L 1.6 1.116');
	// The same formula, saved for another size.
	expect(resized!.geometry[0]!.path).toContain('L 1 1.488');
	expect(controls!.geometry[0]!.path).toContain('L 0.64 1.08');
	expect(curve!.geometry[0]!.path).toMatch(/^M 0 0\.36 /);
	expect(diagnostics.map(({ code }) => code)).not.toContain('unsupported-geometry-formula');
});
