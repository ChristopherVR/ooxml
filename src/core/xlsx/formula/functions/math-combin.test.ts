import { describe, expect, it } from 'vitest';
import { calc } from '../test-helpers';

describe('COMBINA argument truncation', () => {
	it.each(['COMBINA(4.5,3.5)', 'COMBINA(4.25,3.25)', 'COMBINA(4,3)'])(
		'returns 20 for %s',
		(formula) => expect(calc(formula)).toBe(20),
	);

	it.each(['COMBINA(-0.5,0)', 'COMBINA(4,-0.5)', 'COMBINA(0,1)'])(
		'preserves the domain error for %s',
		(formula) => expect(calc(formula)).toEqual({ error: '#NUM!' }),
	);

	it.each(['COMBINA(0,0)', 'COMBINA(0.75,0.75)', 'COMBINA(4,0.5)'])(
		'returns one for %s',
		(formula) => expect(calc(formula)).toBe(1),
	);
});
