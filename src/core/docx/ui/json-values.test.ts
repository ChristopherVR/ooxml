import { describe, expect, it } from 'vitest';
import type { TextRun } from '../model';
import { checkedComments } from './comment-history';
import { isJson, jsonFields, jsonOf } from './json-values';
import { sameJson, sameRuns } from './run-compare';

describe('a value that JSON cannot hold', () => {
	const loop: Record<string, unknown> = {};
	loop.self = loop;

	it.each([
		['a BigInt', 5n],
		['a list with one', [1, [5n]]],
		['an object that holds itself', loop],
	])('is told without throwing: %s', (_name, value) => {
		expect(jsonOf(value)).toBeUndefined();
		expect(isJson(value)).toBe(false);
		expect(isJson(value)).toBe(false);
		expect(jsonFields({ value, kept: { a: [1] } })).toEqual({ kept: { a: [1] } });
	});

	it('is no other value', () => {
		for (const value of [null, 0, '', false, undefined, {}, [], { a: null }])
			expect(isJson(value)).toBe(true);
		expect(jsonOf({ a: 1 })).toBe('{"a":1}');
	});

	it('is compared in runs and left out of a comment', () => {
		const run = { text: 'a', revision: { id: 5n } } as unknown as TextRun;
		expect(sameJson({ id: 5n }, { id: 5 })).toBe(false);
		expect(sameRuns([run], [{ text: 'a' }])).toBe(true);
		expect(sameRuns([run, run], [{ text: 'aa' }])).toBe(true);
		expect(checkedComments({ id: '1', author: 'Ada', text: 'x', more: 5n, extra: 1 })).toEqual([
			{ id: '1', author: 'Ada', text: 'x', extra: 1 },
		]);
	});
});
