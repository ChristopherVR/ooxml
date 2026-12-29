import { describe, expect, it } from 'vitest';

import { TEXTURE_IDS, TEXTURE_SIZE, textureDataUrl, texturePixels } from './textures';

describe('fill textures', () => {
	it.each(TEXTURE_IDS)('%s is a small PNG with a varied surface', (id) => {
		expect(textureDataUrl(id)).toMatch(/^data:image\/png;base64,/u);
		// Every filled cell of a table holds a copy of it.
		expect(textureDataUrl(id).length).toBeLessThan(40_000);
		expect(new Set(texturePixels(id)).size).toBeGreaterThan(16);
	});

	it('are all different', () => {
		expect(new Set(TEXTURE_IDS.map(textureDataUrl)).size).toBe(TEXTURE_IDS.length);
	});

	it.each(TEXTURE_IDS)('%s repeats without a seam', (id) => {
		const pixels = texturePixels(id);
		const red = (x: number, y: number) => pixels[(y * TEXTURE_SIZE + x) * 3]!;
		// The step across the edge of the tile is no larger than the steps inside it.
		const mean = (step: (i: number) => number) =>
			Array.from({ length: TEXTURE_SIZE }, (_, i) => step(i)).reduce((a, b) => a + b, 0) /
			TEXTURE_SIZE;
		const last = TEXTURE_SIZE - 1;
		const inside = (axis: 'x' | 'y') =>
			Math.max(
				...Array.from({ length: last }, (_, at) =>
					mean((i) =>
						axis === 'x'
							? Math.abs(red(at + 1, i) - red(at, i))
							: Math.abs(red(i, at + 1) - red(i, at)),
					),
				),
			);
		expect(mean((i) => Math.abs(red(0, i) - red(last, i)))).toBeLessThanOrEqual(inside('x'));
		expect(mean((i) => Math.abs(red(i, 0) - red(i, last)))).toBeLessThanOrEqual(inside('y'));
	});
});
