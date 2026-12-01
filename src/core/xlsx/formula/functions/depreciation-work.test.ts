// VDB takes each period up to the end period in turn, so a huge life made one formula run for
// seconds or hours. The periods are charged to the formula's work budget up front, as the other
// functions whose cost grows with an argument are.
import { describe, expect, it } from 'vitest';
import { calc, E } from '../test-helpers';

describe('VDB work budget', () => {
	it('refuses a life too long to take period by period at once, with #NUM!', () => {
		const started = performance.now();
		expect(calc('VDB(1000,100,1E9,0,1E9)')).toEqual(E.NUM);
		expect(calc('VDB(1000,100,1E15,0,1E15)')).toEqual(E.NUM);
		expect(performance.now() - started).toBeLessThan(500);
	});

	it('still answers a long life within the budget, and the usual cases', () => {
		expect(calc('VDB(1000,100,1E6,0,1E6)')).toBeCloseTo(900, 6);
		// The examples on Microsoft's VDB page.
		expect(calc('VDB(2400,300,3650,0,1)')).toBeCloseTo(1.32, 2);
		expect(calc('VDB(2400,300,120,0,1)')).toBeCloseTo(40, 2);
		expect(calc('VDB(2400,300,10,0,1)')).toBeCloseTo(480, 2);
		expect(calc('VDB(2400,300,120,6,18)')).toBeCloseTo(396.31, 2);
		expect(calc('VDB(2400,300,120,6,18,1.5)')).toBeCloseTo(311.81, 2);
		expect(calc('VDB(2400,300,10,0,0.875,1.5)')).toBeCloseTo(315, 2);
	});

	it('stops at the salvage value: the periods after it take nothing', () => {
		expect(calc('VDB(1000,100,3,0,3,5)')).toBeCloseTo(900, 9);
		expect(calc('VDB(1000,1000,5,0,5)')).toBe(0);
	});
});
