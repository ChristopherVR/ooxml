import { expect, it } from 'vitest';
import { calc, E } from '../test-helpers';

// Compared with the same formulas evaluated in desktop Excel (COM Evaluate).
it.each([
	['COMBIN(1E15,3)', E.NUM],
	['COMBIN(2147483647,2)', E.NUM],
	['COMBIN(1E9,3)', 1.66666666166667e26],
	['COMBIN(1E9,1E9-2)', 4.999999995e17],
	['COMBIN(2147483646,2147483646)', 1],
	['COMBIN(1E9,5E8)', E.NUM],
	['COMBIN(1030,515)', E.NUM],
	['COMBIN(30,15)', 155117520],
	['COMBINA(5,3)', 35],
	['COMBINA(1000,500)', E.NUM],
	['COMBINA(1E9,5E8)', E.NUM],
	['FACT(170)', 7.257415615308e306],
	['FACT(171)', E.NUM],
	['FACT(1E9)', E.NUM],
	['FACTDOUBLE(300)', 8.1544140693806e307],
	['FACTDOUBLE(301)', E.NUM],
	['FACTDOUBLE(1E9)', E.NUM],
	['PERMUT(1E9,2)', 9.99999999e17],
	['PERMUT(171,171)', E.NUM],
	['PERMUT(1E9,5E8)', E.NUM],
	['MULTINOMIAL(171,1)', E.NUM],
	['MULTINOMIAL(1E9,1E9)', E.NUM],
])('%s is bounded and agrees with Excel', (formula, expected) => {
	const started = performance.now();
	const value = calc(formula);
	expect(performance.now() - started).toBeLessThan(250);
	if (typeof expected === 'number' && expected > 1e12)
		expect(value as number).toBeCloseTo(expected, -Math.floor(Math.log10(expected)) + 10);
	else expect(value).toEqual(expected);
});
