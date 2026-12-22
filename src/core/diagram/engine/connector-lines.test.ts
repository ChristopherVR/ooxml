import { describe, expect, it } from 'vitest';
import { bentRoute } from './connector-lines';

const bottom = { x: 50, y: 20, vertical: true };

describe('bentRoute', () => {
	it('measures the bend from the end the definition names', () => {
		const child = { x: 10, y: 60, vertical: true };
		expect(bentRoute(bottom, child, 10, 'end')).toEqual([
			{ x: 50, y: 20 },
			{ x: 50, y: 50 },
			{ x: 10, y: 50 },
			{ x: 10, y: 60 },
		]);
		expect(bentRoute(bottom, child, 10, undefined)[1]).toEqual({ x: 50, y: 30 });
		expect(bentRoute(bottom, child, undefined, 'end')[1]).toEqual({ x: 50, y: 40 });
	});

	it('keeps the bend between the shapes when the distance is too long', () => {
		expect(bentRoute(bottom, { x: 10, y: 60, vertical: true }, 500, 'end')[1]).toEqual({
			x: 50,
			y: 20,
		});
	});

	it('turns once into the side of a hanging child, and runs straight to one below', () => {
		expect(bentRoute(bottom, { x: 70, y: 90, vertical: false }, undefined, undefined)).toEqual([
			{ x: 50, y: 20 },
			{ x: 50, y: 90 },
			{ x: 70, y: 90 },
		]);
		expect(bentRoute(bottom, { x: 50, y: 60, vertical: true }, 10, 'end')).toHaveLength(2);
	});
});
