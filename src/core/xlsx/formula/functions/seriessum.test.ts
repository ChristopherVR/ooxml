import { describe, expect, it } from 'vitest';
import { calc } from '../test-helpers';

describe('SERIESSUM coefficients', () => {
	it('rejects text in a cell range rather than skipping a term', () => {
		expect(calc('SERIESSUM(2,1,1,A1:A3)', { A1: 1, A2: 'not a coefficient', A3: 3 })).toEqual({
			error: '#VALUE!',
		});
	});

	it('rejects text in an array constant', () => {
		expect(calc('SERIESSUM(2,1,1,{1,"bad",3})')).toEqual({ error: '#VALUE!' });
	});

	it('keeps zero coefficients in their positions', () => {
		expect(calc('SERIESSUM(2,1,1,{1,0,3})')).toBe(26);
	});

	it('propagates a coefficient cell error', () => {
		expect(calc('SERIESSUM(2,1,1,A1:A3)', { A1: 1, A2: '=1/0', A3: 3 })).toEqual({
			error: '#DIV/0!',
		});
	});
});
