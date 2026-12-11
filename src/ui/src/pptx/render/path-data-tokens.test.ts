import { describe, expect, it } from 'vitest';

import { pathDataTokens } from './path-data-tokens';

describe('pathDataTokens', () => {
	it('splits command letters and numbers that run together', () => {
		expect(pathDataTokens('M10-5.5.5L1e3,-2.5E-2Z')).toEqual([
			'M',
			'10',
			'-5.5',
			'.5',
			'L',
			'1e3',
			'-2.5E-2',
			'Z',
		]);
	});

	it('leaves a trailing dot and a lone sign out of the numbers', () => {
		expect(pathDataTokens('M1. -x')).toEqual(['M', '1', 'x']);
		expect(pathDataTokens(' ,')).toBeNull();
	});

	it('reads long digit runs in one token each', () => {
		const run = '0'.repeat(100_000);
		expect(pathDataTokens(`M${run} ${run}.${run}`)).toEqual(['M', run, `${run}.${run}`]);
	});
});
