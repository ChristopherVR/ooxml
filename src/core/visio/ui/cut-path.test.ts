import { describe, expect, it } from 'vitest';
import { cutVisioPath } from './cut-path';

const same = [1, 0, 0, 1, 0, 0] as const;
const box = 'M 0 0 L 2 0 L 2 2 L 0 2 Z';
const above = (y: number) => [0, 1, -y] as const;

describe('a filled path cut along a line', () => {
	it('is closed along the line', () => {
		expect(cutVisioPath(box, same, above(1))).toBe('M 0 1 L 2 1 L 2 2 L 0 2 Z');
	});
	it('stays whole on one side of it and is nothing on the other', () => {
		expect(cutVisioPath(box, same, above(-1))).toBe('M 0 0 L 2 0 L 2 2 L 0 2 Z');
		expect(cutVisioPath(box, same, above(3))).toBe('');
	});
	it('is cut where it was moved to', () => {
		expect(cutVisioPath(box, [1, 0, 0, -1, 5, 3], above(2))).toBe('M 5 2 L 5 3 L 7 3 L 7 2 Z');
	});
	it('keeps holes and follows curves', () => {
		const parts = cutVisioPath(`${box} M 0.5 0.5 C 0.5 1.5 1.5 1.5 1.5 0.5 Z`, same, above(1))!;
		expect(parts.match(/M/g)).toHaveLength(2);
		const heights = parts.match(/-?[\d.]+ -?[\d.]+/g)!.map((point) => Number(point.split(' ')[1]));
		expect(Math.min(...heights)).toBeCloseTo(1, 9);
	});
	it('is nothing for data that draws nothing', () => {
		expect(cutVisioPath('', same, above(0)) ?? '').toBe('');
	});
});
