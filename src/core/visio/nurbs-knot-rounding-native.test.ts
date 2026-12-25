import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { parseVsdx } from './parser';

it('takes knots that differ only in the last places for equal, as Visio does', async () => {
	const url = new URL('./__fixtures__/nurbs-knot-rounding-native.vsdx', import.meta.url);
	const { pages, diagnostics } = await parseVsdx(new Uint8Array(readFileSync(url)));
	const [equal, rounded] = pages[0]!.shapes.map((shape) => shape.geometry);
	expect(equal).toHaveLength(1);
	expect(rounded).toEqual(equal);
	expect(diagnostics.map(({ code }) => code)).not.toContain('invalid-geometry');
});
