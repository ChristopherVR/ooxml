import { describe, expect, it } from 'vitest';

import { matchEquations } from './match-equations';

describe('matchEquations', () => {
	it.each<[string, string[], string[], (number | undefined)[]]>([
		['as many as there were, in their order', ['', 'changed', ''], ['a', 'b', 'c'], [0, 1]],
		['the one that is left, by the text beside it', ['b ', ' c'], ['a ', ' b ', ' c'], [1]],
		['the first when nothing tells them apart', ['', ''], ['', '', ''], [0]],
		['one more, which is text', ['', ' and ', ''], ['', ''], [0, undefined]],
		['one more before it', ['like ', ' is ', '.'], ['x is ', '.'], [undefined, 0]],
		['none', ['a', 'b'], ['a b'], [undefined]],
	])('knows %s', (_name, now, old, expected) => {
		expect(matchEquations(now, old)).toEqual(expected);
	});

	it('takes very many in their order instead of comparing all', () => {
		const found = matchEquations(Array.from({ length: 3001 }, String), Array(301).fill(''));
		expect(found).toHaveLength(3000);
		expect(found[299]).toBe(299);
		expect(found[300]).toBeUndefined();
	});
});
