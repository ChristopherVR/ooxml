import { describe, expect, it } from 'vitest';
import { joinVisioBoxes, moveVisioBox, padVisioBox, visioPathBox } from './path-box';
import type { VisioMatrix } from '../model';

const still: VisioMatrix = [1, 0, 0, 1, 0, 0];
const turned = (degrees: number): VisioMatrix => {
	const angle = (degrees * Math.PI) / 180;
	return [Math.cos(angle), Math.sin(angle), -Math.sin(angle), Math.cos(angle), 0, 0];
};

describe('the box of an outline', () => {
	it('follows lines, and leaves out a point that nothing is drawn from', () => {
		expect(visioPathBox('M 1 2 L 3 5 L 0 4', still)).toEqual([0, 2, 3, 5]);
		expect(visioPathBox('M 1 1 L 2 2 M 9 9', still)).toEqual([1, 1, 2, 2]);
		expect(visioPathBox('M 1 1 L 2 1 L 2 2 Z L 0 0', still)).toEqual([0, 0, 2, 2]);
	});
	it('ends where a curve reaches and not at its control points', () => {
		const box = visioPathBox('M 0 0 C 0 4 4 4 4 0', still)!;
		[0, 0, 4, 3].forEach((value, side) => expect(box[side]).toBeCloseTo(value, 9));
		const line = visioPathBox('M 0 0 C 1 0 2 0 3 0', still)!;
		[0, 0, 3, 0].forEach((value, side) => expect(line[side]).toBeCloseTo(value, 9));
	});
	it('fits a turned circle exactly', () => {
		const circle = 'M -1 0 A 1 1 0 1 1 1 0 A 1 1 0 1 1 -1 0';
		const box = visioPathBox(circle, turned(35))!;
		[-1, -1, 1, 1].forEach((value, side) => expect(box[side]).toBeCloseTo(value, 2));
	});
	it('gives nothing for data without a drawing or a number out of range', () => {
		expect(visioPathBox('', still)).toBeUndefined();
		expect(visioPathBox('M 1 1', still)).toBeUndefined();
		expect(visioPathBox('M 0 0 L 1 1', [Infinity, 0, 0, 1, 0, 0])).toBeUndefined();
	});
	it('joins, widens and moves boxes', () => {
		expect(joinVisioBoxes(undefined, [0, 0, 1, 1])).toEqual([0, 0, 1, 1]);
		expect(joinVisioBoxes([0, 0, 1, 1], [-1, 0.5, 0.5, 3])).toEqual([-1, 0, 1, 3]);
		expect(padVisioBox([0, 0, 1, 1], 1, 2)).toEqual([-1, -2, 2, 3]);
		expect(moveVisioBox([0, 0, 2, 1], [0, 1, -1, 0, 5, 0])).toEqual([4, 0, 5, 2]);
	});
});
