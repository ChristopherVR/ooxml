import { describe, expect, it } from 'vitest';

import { labelTurn, normalTurn, turnedAbout, turnedBounds } from './turned-rect';

describe('label turn', () => {
	it('adds the turn of the shape and of its text frame', () => {
		expect(labelTurn(270, 90)).toBeUndefined();
		expect(labelTurn(120, -90)).toBe(30);
		expect(labelTurn(0, 270)).toBe(270);
		expect(labelTurn()).toBeUndefined();
	});

	it('stays in one turn, and upright for a value that is no number', () => {
		expect(normalTurn(-90)).toBe(270);
		expect(normalTurn(720)).toBe(0);
		expect(normalTurn(Number.NaN)).toBe(0);
	});

	it('moves a rectangle about the centre of another without resizing it', () => {
		const about = { x: 0, y: 0, width: 100, height: 100 };
		const moved = turnedAbout({ x: 80, y: 45, width: 20, height: 10 }, about, 90);
		expect(moved.x).toBeCloseTo(40);
		expect(moved.y).toBeCloseTo(85);
		expect(moved).toMatchObject({ width: 20, height: 10 });
	});

	it('gives the upright box around a turned rectangle', () => {
		const box = turnedBounds({ x: 0, y: 40, width: 100, height: 20 }, 90);
		expect(box.x).toBeCloseTo(40);
		expect(box.y).toBeCloseTo(0);
		expect(box.width).toBeCloseTo(20);
		expect(box.height).toBeCloseTo(100);
	});
});
