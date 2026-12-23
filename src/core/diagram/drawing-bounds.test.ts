import { describe, expect, it } from 'vitest';

import { computeDiagramDrawingBounds } from './drawing-bounds';

describe('cached drawing bounds', () => {
	it('fits shape frames with negative coordinates', () => {
		expect(
			computeDiagramDrawingBounds([
				{ frame: { x: -50, y: -20, width: 30, height: 10 } },
				{ frame: { x: 20, y: 40, width: 10, height: 10 } },
			]),
		).toEqual({ minX: -50, minY: -20, width: 80, height: 70 });
	});

	it('includes text extending outside its shape in either direction', () => {
		expect(
			computeDiagramDrawingBounds([
				{
					frame: { x: 10, y: 20, width: 100, height: 50 },
					textFrame: { x: -20, y: 5, width: 200, height: 100 },
				},
			]),
		).toEqual({ minX: -20, minY: 5, width: 200, height: 100 });
	});

	it('counts a turned text rectangle where it stands on the canvas', () => {
		// 300 by 40, turned by 270 about its centre at (20, 150): 0..40 by 0..300.
		const textFrame = { x: -130, y: 130, width: 300, height: 40 };
		const frame = { x: 0, y: 0, width: 600, height: 300 };
		const expected = { minX: 0, minY: 0, width: 600, height: 300 };
		// The label of an upright shape, of one turned as far, and of one turned the other way.
		const small = { x: 5, y: 5, width: 10, height: 10 };
		for (const turn of [
			{ textRotation: 270 },
			{ rotation: 270 },
			{ rotation: 90, textRotation: 180 },
		]) {
			const bounds = computeDiagramDrawingBounds([{ frame }, { frame: small, textFrame, ...turn }]);
			for (const key of ['minX', 'minY', 'width', 'height'] as const)
				expect(bounds[key]).toBeCloseTo(expected[key], 6);
		}
		// The turns cancel out: the rectangle is upright again.
		expect(
			computeDiagramDrawingBounds([{ frame: small, textFrame, rotation: 90, textRotation: 270 }])
				.minX,
		).toBe(-130);
	});

	it('counts a shape turned by a quarter where it stands, and leaves other turns out', () => {
		const frame = { x: 10, y: 20, width: 100, height: 50 };
		const quarter = computeDiagramDrawingBounds([{ frame, rotation: 270 }]);
		expect(quarter.minX).toBeCloseTo(35, 6);
		expect(quarter.minY).toBeCloseTo(-5, 6);
		expect(quarter.width).toBeCloseTo(50, 6);
		expect(quarter.height).toBeCloseTo(100, 6);
		for (const rotation of [0, 45, 180, Number.NaN])
			expect(computeDiagramDrawingBounds([{ frame, rotation }])).toEqual({
				minX: 10,
				minY: 20,
				width: 100,
				height: 50,
			});
	});

	it('does not convert the caller coordinate units', () => {
		expect(
			computeDiagramDrawingBounds([
				{
					frame: { x: 914400, y: 1828800, width: 914400, height: 457200 },
				},
			]),
		).toEqual({ minX: 914400, minY: 1828800, width: 914400, height: 457200 });
	});

	it('retains a unit fallback for empty and zero-area drawings', () => {
		expect(computeDiagramDrawingBounds([])).toEqual({ minX: 0, minY: 0, width: 1, height: 1 });
		expect(computeDiagramDrawingBounds([{ frame: { x: 5, y: 6, width: 0, height: 0 } }])).toEqual({
			minX: 5,
			minY: 6,
			width: 1,
			height: 1,
		});
	});
});
