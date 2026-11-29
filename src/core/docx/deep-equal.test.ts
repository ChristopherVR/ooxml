import { describe, expect, it } from 'vitest';
import { deepEqual } from './deep-equal';

describe('deepEqual', () => {
	it('handles primitives and reference equality', () => {
		const obj = { a: 1, b: [2, 3] };
		expect(deepEqual(obj, obj)).toBe(true);
		expect(deepEqual(1, 1)).toBe(true);
		expect(deepEqual(1, 2)).toBe(false);
		expect(deepEqual('x', 'x')).toBe(true);
		expect(deepEqual(null, null)).toBe(true);
		expect(deepEqual(null, {})).toBe(false);
		expect(deepEqual(undefined, null)).toBe(false);
	});

	it('ignores undefined object properties like JSON.stringify', () => {
		expect(deepEqual({ a: 1, b: undefined }, { a: 1 })).toBe(true);
		expect(deepEqual({ a: 1 }, { a: 1, b: undefined })).toBe(true);
		expect(deepEqual({ a: 1, b: undefined }, { a: 1, c: 2 })).toBe(false);
		expect(deepEqual({ a: 1 }, { a: 1, b: 0 })).toBe(false);
	});

	it('compares nested arrays, objects, Dates, Uint8Arrays, Maps, and Sets', () => {
		expect(deepEqual([{ a: [1, 2] }], [{ a: [1, 2] }])).toBe(true);
		expect(deepEqual([{ a: [1, 2] }], [{ a: [1, 3] }])).toBe(false);
		expect(deepEqual([1, 2], { 0: 1, 1: 2 })).toBe(false);
		expect(deepEqual(new Date(1000), new Date(1000))).toBe(true);
		expect(deepEqual(new Date(1000), new Date(2000))).toBe(false);
		expect(deepEqual(new Uint8Array([1, 2, 3]), new Uint8Array([1, 2, 3]))).toBe(true);
		expect(deepEqual(new Uint8Array([1, 2, 3]), new Uint8Array([1, 2, 4]))).toBe(false);
		expect(deepEqual(new Map([['a', { x: 1 }]]), new Map([['a', { x: 1 }]]))).toBe(true);
		expect(deepEqual(new Map([['a', { x: 1 }]]), new Map([['a', { x: 2 }]]))).toBe(false);
		expect(deepEqual(new Set(['a', 'b']), new Set(['b', 'a']))).toBe(true);
		expect(deepEqual(new Set(['a', 'b']), new Set(['a', 'c']))).toBe(false);
	});
});
