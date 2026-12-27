import { describe, expect, it } from 'vitest';
import type { VisioForeignVectorCommand } from '../foreign-vector';
import { visioPenScale } from './pen-scale';

const path = (text: string): VisioForeignVectorCommand[] =>
	[...text.matchAll(/([MLCZ])([^MLCZ]*)/g)].map(([, command, values]) => ({
		command: command as 'M' | 'L' | 'C' | 'Z',
		values: values!.trim() ? values!.trim().split(' ').map(Number) : [],
	}));
const upright = path('M5 1 L5 9');

describe('how wide a line comes out', () => {
	it('is the scale of a picture that keeps its proportions, turned and flipped or not', () => {
		expect(visioPenScale(upright, [0.1, 0, 0, 0.1, 3, 4])).toEqual({ scale: 0.1, kind: 'even' });
		const { scale, kind } = visioPenScale(upright, [0, -0.1, -0.1, 0, 0, 0]);
		expect([scale.toFixed(6), kind]).toEqual(['0.100000', 'even']);
	});
	it('is the scale across a straight line of an uneven one', () => {
		expect(visioPenScale(upright, [4, 0, 0, 1, 0, 0])).toEqual({ scale: 4, kind: 'line' });
		expect(visioPenScale(path('M1 5 L9 5 L2 5 Z'), [4, 0, 0, 1, 0, 0])).toEqual({
			scale: 1,
			kind: 'line',
		});
		// A diagonal of a square becomes one of a rectangle: 4 by 1 across, sqrt(17) long.
		const { scale } = visioPenScale(path('M0 0 L1 1'), [4, 0, 0, 1, 0, 0]);
		expect(scale).toBeCloseTo((4 * Math.SQRT2) / Math.sqrt(17), 9);
		// The same line turned as well: the scale across it stays.
		expect(visioPenScale(upright, [0, 4, -1, 0, 0, 0])).toEqual({ scale: 4, kind: 'line' });
	});
	it('is the mean for a path that turns or bends', () => {
		for (const text of ['M0 0 L4 0 L4 4', 'M0 0 C1 1 2 2 3 3', 'M1 1', 'M1 1 L1 1'])
			expect(visioPenScale(path(text), [4, 0, 0, 1, 0, 0])).toEqual({ scale: 2, kind: 'mixed' });
	});
	it('is nothing in a picture without a height', () => {
		expect(visioPenScale(upright, [1, 0, 0, 0, 0, 0]).scale).toBe(0);
	});
});
