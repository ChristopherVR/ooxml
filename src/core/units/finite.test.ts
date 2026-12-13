import { describe, expect, it } from 'vitest';

import { finiteNumberText, isFiniteNumber } from './finite';

describe('isFiniteNumber', () => {
	it('accepts finite numbers only, as Number.isFinite does', () => {
		for (const value of [0, -1.5, 1e300]) expect(isFiniteNumber(value)).toBe(true);
		for (const value of [NaN, Infinity, -Infinity, undefined, null, '1', {}]) {
			expect(isFiniteNumber(value)).toBe(Number.isFinite(value));
			expect(isFiniteNumber(value)).toBe(false);
		}
	});
});

describe('finiteNumberText', () => {
	it('writes a finite number as its text', () => {
		expect(finiteNumberText(12.5)).toBe('12.5');
		expect(finiteNumberText(-0.25)).toBe('-0.25');
		expect(finiteNumberText('3')).toBe('3');
	});

	it('never passes markup through a numeric field', () => {
		expect(finiteNumberText('1" onload="alert(1)')).toBe('0');
		expect(finiteNumberText(Number.NaN, 1)).toBe('1');
		expect(finiteNumberText(Number.POSITIVE_INFINITY)).toBe('0');
		expect(finiteNumberText({ valueOf: () => 5 })).toBe('0');
		expect(finiteNumberText(Symbol('x'))).toBe('0');
	});
});
