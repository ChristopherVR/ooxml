// Factorials, combinations, GCD and LCM.
import { finite, toNumber } from '../coerce';
import { ERR, fail, type Value } from '../values';
import { collectNumbers, numeric, scalar, spec } from './helpers';
import type { FunctionSpec } from './types';

const C = 'Math & Trig';

/** Excel's FACT is #NUM! above 170 and FACTDOUBLE above 300; a loop never outlives the overflow. */
export const fact = (n: number): number => {
	const top = Math.trunc(n);
	if (n < 0 || top > 170) fail(ERR.NUM);
	let out = 1;
	for (let i = 2; i <= top; i++) out *= i;
	return out;
};

/** Excel rejects an n of 2^31 - 1 or more in COMBIN, COMBINA and PERMUT. */
export const MAX_COMBINATORIC_N = 2147483646;

/** C(n, k) for any n: the terms only grow, so the loop ends at the first overflow. */
function choose(nn: number, kk: number): number {
	if (kk > nn) fail(ERR.NUM);
	const m = Math.min(kk, nn - kk);
	let out = 1;
	for (let i = 1; i <= m; i++) {
		out = (out * (nn - m + i)) / i;
		if (!Number.isFinite(out)) fail(ERR.NUM);
	}
	return Math.round(out);
}

export function combin(n: number, k: number): number {
	const nn = Math.trunc(n);
	const kk = Math.trunc(k);
	if (nn < 0 || kk < 0 || kk > nn || nn > MAX_COMBINATORIC_N) fail(ERR.NUM);
	return choose(nn, kk);
}

const gcd2 = (a: number, b: number): number => (b === 0 ? a : gcd2(b, a % b));

function integers(args: Value[], ctx: Parameters<NonNullable<FunctionSpec['fn']>>[1]): number[] {
	return collectNumbers(ctx, args).map((n) => {
		if (n < 0) fail(ERR.NUM);
		return Math.trunc(n);
	});
}

export const COMBINATORIC_FUNCTIONS: FunctionSpec[] = [
	numeric('FACT', C, 'FACT(number)', 'The factorial of a number.', 1, 1, fact),
	spec('FACTDOUBLE', C, 'FACTDOUBLE(number)', 'The double factorial of a number.', 1, 1, (args) => {
		const value = scalar(args[0]);
		if (typeof value === 'boolean') fail(ERR.VALUE);
		const n = toNumber(value);
		if (n < -1 || Math.trunc(n) > 300) fail(ERR.NUM);
		let out = 1;
		for (let i = Math.trunc(n); i > 1; i -= 2) out *= i;
		return finite(out);
	}),
	numeric(
		'COMBIN',
		C,
		'COMBIN(number, number_chosen)',
		'The number of combinations.',
		2,
		2,
		(n, k) => combin(n, k ?? 0),
	),
	numeric(
		'COMBINA',
		C,
		'COMBINA(number, number_chosen)',
		'Combinations with repetitions.',
		2,
		2,
		(n, k) => {
			if (n < 0 || (k ?? 0) < 0) fail(ERR.NUM);
			const number = Math.trunc(n);
			const chosen = Math.trunc(k ?? 0);
			if (number > MAX_COMBINATORIC_N || chosen > MAX_COMBINATORIC_N) fail(ERR.NUM);
			return number === 0 && chosen === 0 ? 1 : choose(number + chosen - 1, chosen);
		},
	),
	spec(
		'MULTINOMIAL',
		C,
		'MULTINOMIAL(number1, ...)',
		'The multinomial of a set of numbers.',
		1,
		255,
		(args, ctx) => {
			const values = integers(args, ctx);
			const total = values.reduce((a, b) => a + b, 0);
			return values.reduce((acc, v) => acc / fact(v), fact(total));
		},
		['any'],
	),
	spec(
		'GCD',
		C,
		'GCD(number1, ...)',
		'The greatest common divisor.',
		1,
		255,
		(args, ctx) =>
			integers(args, ctx).reduce((a, b) => {
				// Excel accepts 2^53 itself, but rejects the next representable integer above it.
				if (b > 2 ** 53) fail(ERR.NUM);
				return gcd2(a, b);
			}, 0),
		['any'],
	),
	spec(
		'LCM',
		C,
		'LCM(number1, ...)',
		'The least common multiple.',
		1,
		255,
		(args, ctx) => {
			const values = integers(args, ctx);
			if (values.includes(0)) return 0;
			let result = 1;
			for (const value of values) {
				result = (result / gcd2(result, value)) * value;
				if (result >= 2 ** 53) fail(ERR.NUM);
			}
			return result;
		},
		['any'],
	),
];
